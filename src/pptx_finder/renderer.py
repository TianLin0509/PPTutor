"""预览渲染：PowerPoint COM 导出指定页为 PNG，带磁盘缓存。

隔离：打包版用 renderer 子进程；主动预览用临时快照，避免直接打开用户正在
     编辑的原文件。DispatchEx 不是强沙箱，因此后台 COM 渲染需经安全门。
线程：COM 为单线程套间，调用线程需 CoInitialize（本模块惰性处理）。
     UI 侧应在一个专用渲染线程里串行调用，避免并发与界面卡顿。
失败策略：任何异常都返回 None，由 UI 显示「无法预览，可直接打开」兜底。
"""
from __future__ import annotations

import contextlib
import logging
import os
import re
import shutil
import threading
import time
from pathlib import Path

import xxhash

from .config import cache_dir

log = logging.getLogger(__name__)

_state = threading.local()
# 预览优先的 COM 单槽锁：预览(RenderWorker)与缩略图(ThumbWorker)共用一个 PowerPoint
# COM 渲染通道（不并发）。缩略图 FIFO 渲染一整屏（24 个）会把用户正盯着的预览挤到后面
# 排队（实测预览明显变慢的主因）。下面这把「优先锁」让预览插队：有预览在排队时，缩略图
# 一律先让路（且不预先堆到锁队列上），等预览渲完再继续。
_cv = threading.Condition()
_busy = False        # COM 通道当前是否被占用
_hi_waiting = 0      # 排队中的高优先(预览)请求数
_waiting_by_priority: dict[int, int] = {}
_FAILED_TTL_SEC = 90.0
# 渲染失败的短期熔断表。TTL 只在读取时判断，过期项此前永远留在字典里：
# key 含（路径, 页码, 缓存代, 清晰度），翻过的每一页失败都占一条，托盘常驻
# 数周只增不减。定期扫掉已过期项，成本 O(表长) 且只在有失败时才会有表。
_failed_until: dict[tuple[str, int, str, int], float] = {}
_FAILED_SWEEP_EVERY_SEC = 120.0
_failed_swept_at = 0.0


def _sweep_failed_until() -> None:
    global _failed_swept_at
    now = time.monotonic()
    if now - _failed_swept_at < _FAILED_SWEEP_EVERY_SEC:
        return
    _failed_swept_at = now
    for key in [k for k, until in _failed_until.items() if until <= now]:
        _failed_until.pop(key, None)
_FALSE = {"0", "false", "no", "off"}
_TRUE = {"1", "true", "yes", "on"}
_POWERPOINT_ACTIVE_TTL_SEC = 2.0
_powerpoint_active_cache_at = 0.0
_powerpoint_active_cache = False
_RENDER_CACHE_PATTERN = re.compile(
    r"^[0-9a-f]{16}_(?:\d+_\d+|safe_\d+_\d+)\.png$",
    re.IGNORECASE,
)
#: 预览缓存上限。原来是 2 GB —— 对一个定位「轻量」的工具太宽了。
#: 真机实测：1548 个缓存文件才 103 MB，其中 174 个 2560px 大图占了 72 MB；
#: 也就是说体积主要由大图数量决定，2 GB 这条线实际上等于「不限」。
#: 收到 512 MB：没命中就重渲一次，约 1 秒，而且只会落在很久没看过的文件上；
#: 常用文件的预览照样秒开。拿偶发的 1 秒换 1.5 GB 的上限空间，划算。
_RENDER_CACHE_MAX_BYTES = 512 * 1024 * 1024
_RENDER_CACHE_MAX_FILES = 2000
_RENDER_CACHE_TRIM_RATIO = 0.8
_RENDER_CACHE_GENERATION = "com-only-v1"


class PowerPointSessionBusy(RuntimeError):
    """PowerPoint cannot be used without crossing the preview safety boundary."""


class PowerPointServerUnavailable(PowerPointSessionBusy):
    """有 POWERPNT 进程，但系统里没有可连接的 PowerPoint 自动化服务（GetActiveObject 失败）。"""


class PowerPointHandoffBusy(RuntimeError):
    """A hidden preview PowerPoint process has not finished exiting yet."""


def _is_powerpoint_busy_error(error: Exception) -> bool:
    """Recognize COM call refusals, including IDispatch-wrapped HRESULTs."""
    import pywintypes

    if not isinstance(error, pywintypes.com_error):
        return False
    code = error.hresult & 0xFFFFFFFF
    if code == 0x80020009:  # DISP_E_EXCEPTION: Office puts its code in EXCEPINFO.
        info = error.excepinfo
        if not info or len(info) < 6 or not isinstance(info[5], int):
            return False
        code = info[5] & 0xFFFFFFFF
    return code in {
        0x80010001,  # RPC_E_CALL_REJECTED
        0x8001010A,  # RPC_E_SERVERCALL_RETRYLATER
    }


def _env_bool(name: str) -> bool | None:
    raw = os.environ.get(name)
    if raw is None:
        return None
    val = raw.strip().lower()
    if val in _TRUE:
        return True
    if val in _FALSE:
        return False
    return None


def _powerpoint_active(*, force: bool = False) -> bool:
    """Check for an actual Microsoft POWERPNT process, not a compatible ROT entry.

    WPS registers itself as ``PowerPoint.Application`` and even reports
    ``Name=Microsoft PowerPoint``.  Treating any ROT object as Microsoft Office
    made previews permanently unavailable whenever WPS had a presentation open.
    """
    global _powerpoint_active_cache_at, _powerpoint_active_cache
    if os.name != "nt":
        return False
    now = time.monotonic()
    if not force and now - _powerpoint_active_cache_at < _POWERPOINT_ACTIVE_TTL_SEC:
        return _powerpoint_active_cache

    pids = _powerpoint_process_ids()
    if pids is not None:
        active = bool(pids)
        _powerpoint_active_cache_at = now
        _powerpoint_active_cache = active
        return active

    # PID auditing itself failed.  Fail closed using the old ROT probe rather
    # than assuming it is safe to start/borrow an automation server.
    active = False
    pythoncom = None
    initialized = False
    try:
        import pythoncom as _pythoncom  # type: ignore
        import win32com.client  # type: ignore

        pythoncom = _pythoncom
        pythoncom.CoInitialize()
        initialized = True
        # The mere existence of a registered server is enough.  An empty or
        # hidden instance can still be the user's start screen or an orphaned
        # automation server; DispatchEx is not a reliable isolation boundary.
        win32com.client.GetActiveObject("PowerPoint.Application")
        active = True
    except Exception:  # noqa: BLE001
        active = False
    finally:
        if initialized and pythoncom is not None:
            try:
                pythoncom.CoUninitialize()
            except Exception:  # noqa: BLE001
                pass
    _powerpoint_active_cache_at = now
    _powerpoint_active_cache = active
    return active


def _invalidate_powerpoint_active_cache() -> None:
    global _powerpoint_active_cache_at
    _powerpoint_active_cache_at = 0.0


def _powerpoint_process_ids() -> set[int] | None:
    """Return running POWERPNT PIDs, or None when ownership cannot be audited."""
    if os.name != "nt":
        return set()
    rows = _process_snapshot()
    if rows is None:
        return None
    return {pid for pid, _parent, name in rows
            if pid > 0 and name.lower() == "powerpnt.exe"}


def _parent_pid_for_process(pid: int) -> int | None:
    """Return a process parent PID through the documented Toolhelp API."""
    if os.name != "nt" or int(pid or 0) <= 0:
        return None
    rows = _process_snapshot()
    if rows is not None:
        for process_pid, parent, _name in rows:
            if process_pid == int(pid):
                return parent if parent > 0 else None
    return None


def _process_snapshot() -> list[tuple[int, int, str]] | None:
    """Read PID/parent/executable names with one handle, without opening processes."""
    try:
        import ctypes
        from ctypes import wintypes

        class PROCESSENTRY32W(ctypes.Structure):
            _fields_ = [
                ("dwSize", wintypes.DWORD),
                ("cntUsage", wintypes.DWORD),
                ("th32ProcessID", wintypes.DWORD),
                ("th32DefaultHeapID", ctypes.c_size_t),
                ("th32ModuleID", wintypes.DWORD),
                ("cntThreads", wintypes.DWORD),
                ("th32ParentProcessID", wintypes.DWORD),
                ("pcPriClassBase", wintypes.LONG),
                ("dwFlags", wintypes.DWORD),
                ("szExeFile", wintypes.WCHAR * 260),
            ]

        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        create_snapshot = kernel32.CreateToolhelp32Snapshot
        create_snapshot.argtypes = [wintypes.DWORD, wintypes.DWORD]
        create_snapshot.restype = wintypes.HANDLE
        process_first = kernel32.Process32FirstW
        process_first.argtypes = [wintypes.HANDLE, ctypes.POINTER(PROCESSENTRY32W)]
        process_first.restype = wintypes.BOOL
        process_next = kernel32.Process32NextW
        process_next.argtypes = [wintypes.HANDLE, ctypes.POINTER(PROCESSENTRY32W)]
        process_next.restype = wintypes.BOOL
        close_handle = kernel32.CloseHandle
        close_handle.argtypes = [wintypes.HANDLE]
        close_handle.restype = wintypes.BOOL

        snapshot = create_snapshot(0x00000002, 0)  # TH32CS_SNAPPROCESS
        if snapshot in (None, ctypes.c_void_p(-1).value):
            return None
        try:
            entry = PROCESSENTRY32W()
            entry.dwSize = ctypes.sizeof(PROCESSENTRY32W)
            if not process_first(snapshot, ctypes.byref(entry)):
                return [] if ctypes.get_last_error() == 18 else None
            rows = []
            while True:
                # 0 个线程＝进程已经死了、只剩内核里的空壳（别的进程还攥着它的句柄）。
                # 2026-12-10 公司电脑：POWERPNT pid 2448 threads=0 handles=0 挂了 6 天。
                # 11-28 起改用本快照后它被当成「在跑的 PowerPoint」，借用会话从 1 个变 2 个、
                # 认不出该借哪个，预览一直失败；旧的逐进程枚举读不到它的模块，天然跳过。
                if int(entry.cntThreads or 0) > 0:
                    rows.append((int(entry.th32ProcessID),
                                 int(entry.th32ParentProcessID or 0), str(entry.szExeFile)))
                ctypes.set_last_error(0)
                if not process_next(snapshot, ctypes.byref(entry)):
                    # Do not turn a failed partial audit into "PowerPoint absent".
                    return rows if ctypes.get_last_error() == 18 else None
        finally:
            close_handle(snapshot)
    except Exception:  # noqa: BLE001 ownership proof must fail closed
        return None


def _dcom_launch_service_pid() -> int | None:
    """Return the Windows DcomLaunch service PID without WMI or subprocesses."""
    if os.name != "nt":
        return None
    try:
        import ctypes
        from ctypes import wintypes

        class SERVICE_STATUS_PROCESS(ctypes.Structure):
            _fields_ = [
                ("dwServiceType", wintypes.DWORD),
                ("dwCurrentState", wintypes.DWORD),
                ("dwControlsAccepted", wintypes.DWORD),
                ("dwWin32ExitCode", wintypes.DWORD),
                ("dwServiceSpecificExitCode", wintypes.DWORD),
                ("dwCheckPoint", wintypes.DWORD),
                ("dwWaitHint", wintypes.DWORD),
                ("dwProcessId", wintypes.DWORD),
                ("dwServiceFlags", wintypes.DWORD),
            ]

        advapi32 = ctypes.WinDLL("advapi32", use_last_error=True)
        open_manager = advapi32.OpenSCManagerW
        open_manager.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.DWORD]
        open_manager.restype = wintypes.HANDLE
        open_service = advapi32.OpenServiceW
        open_service.argtypes = [wintypes.HANDLE, wintypes.LPCWSTR, wintypes.DWORD]
        open_service.restype = wintypes.HANDLE
        query_status = advapi32.QueryServiceStatusEx
        query_status.argtypes = [
            wintypes.HANDLE,
            wintypes.INT,
            ctypes.POINTER(wintypes.BYTE),
            wintypes.DWORD,
            ctypes.POINTER(wintypes.DWORD),
        ]
        query_status.restype = wintypes.BOOL
        close_service = advapi32.CloseServiceHandle
        close_service.argtypes = [wintypes.HANDLE]
        close_service.restype = wintypes.BOOL

        manager = open_manager(None, None, 0x0001)  # SC_MANAGER_CONNECT
        if not manager:
            return None
        service = None
        try:
            service = open_service(manager, "DcomLaunch", 0x0004)  # SERVICE_QUERY_STATUS
            if not service:
                return None
            status = SERVICE_STATUS_PROCESS()
            needed = wintypes.DWORD()
            ok = query_status(
                service,
                0,  # SC_STATUS_PROCESS_INFO
                ctypes.cast(ctypes.byref(status), ctypes.POINTER(wintypes.BYTE)),
                ctypes.sizeof(status),
                ctypes.byref(needed),
            )
            if not ok:
                return None
            service_pid = int(status.dwProcessId or 0)
            return service_pid if service_pid > 0 else None
        finally:
            if service:
                close_service(service)
            close_service(manager)
    except Exception:  # noqa: BLE001 ownership proof must fail closed
        return None


def _powerpoint_process_has_renderer_activation_parent(pid: int) -> bool:
    """Prove the new PowerPoint came from this renderer or Windows COM SCM.

    A plain before/after PID diff is not enough: the user could manually launch
    PowerPoint in the same narrow window as DispatchEx.  COM activation on
    Windows is parented by the DcomLaunch service (or, on some Office builds,
    directly by this renderer process); a shell/user launch is not.
    """
    parent_pid = _parent_pid_for_process(int(pid))
    if parent_pid is None:
        return False
    if parent_pid == os.getpid():
        return True
    dcom_pid = _dcom_launch_service_pid()
    return dcom_pid is not None and parent_pid == dcom_pid


def _app_hwnd(app) -> int | None:
    """Return PowerPoint's HWND across early- and dynamic-dispatch wrappers."""
    try:
        value = getattr(app, "HWND")
        if callable(value):
            value = value()
        hwnd = int(value or 0)
        return hwnd if hwnd > 0 else None
    except Exception:  # noqa: BLE001 a missing HWND must never widen ownership
        return None


def _pid_for_app(app) -> int | None:
    if os.name != "nt":
        return None
    try:
        import win32process  # type: ignore

        hwnd = _app_hwnd(app)
        if hwnd is None:
            return None
        return int(win32process.GetWindowThreadProcessId(hwnd)[1])
    except Exception:  # noqa: BLE001
        return None


def _discover_owned_powerpoint_pid(
    app,
    *,
    existing_pids: set[int],
    timeout_sec: float = 1.0,
) -> int | None:
    """Prove ownership even when a hidden Application has no usable HWND yet."""
    direct = _pid_for_app(app)
    if direct is not None and direct not in existing_pids:
        return direct
    deadline = time.monotonic() + max(0.0, float(timeout_sec))
    while True:
        observed = _powerpoint_process_ids()
        if observed is None:
            return None
        created = set(observed) - set(existing_pids)
        if len(created) == 1:
            return next(iter(created))
        if len(created) > 1 or time.monotonic() >= deadline:
            return None
        time.sleep(min(0.05, max(0.0, deadline - time.monotonic())))


def _open_owned_powerpoint_handle(pid: int):
    """Pin the exact preview process so PID reuse can never widen cleanup."""
    if os.name != "nt" or int(pid or 0) <= 0:
        return None
    try:
        import win32api  # type: ignore
        import win32con  # type: ignore

        access = int(win32con.PROCESS_TERMINATE) | int(win32con.SYNCHRONIZE)
        return win32api.OpenProcess(access, False, int(pid))
    except Exception:  # noqa: BLE001 no process handle means no hard-exit authority
        return None


def _close_process_handle(handle) -> None:
    if handle is None:
        return
    try:
        handle.Close()
    except Exception:  # noqa: BLE001
        pass


def _pid_has_visible_window(pid: int) -> bool:
    """Conservative visible-window check; errors mean 'visible' (never quit)."""
    if os.name != "nt":
        return True
    try:
        import win32gui  # type: ignore
        import win32process  # type: ignore

        visible = False

        def _visit(hwnd, _extra):
            nonlocal visible
            if visible or not win32gui.IsWindowVisible(hwnd):
                return
            try:
                window_pid = int(win32process.GetWindowThreadProcessId(hwnd)[1])
            except Exception:  # noqa: BLE001
                return
            if window_pid == int(pid):
                visible = True

        win32gui.EnumWindows(_visit, None)
        return visible
    except Exception:  # noqa: BLE001
        return True


def _process_command_line(pid: int) -> str | None:
    """读进程命令行（NtQueryInformationProcess / ProcessCommandLineInformation）；读不到返回 None。"""
    if os.name != "nt" or int(pid or 0) <= 0:
        return None
    try:
        import ctypes
        from ctypes import wintypes

        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        ntdll = ctypes.WinDLL("ntdll")
        kernel32.OpenProcess.restype = wintypes.HANDLE
        handle = kernel32.OpenProcess(0x1000, False, int(pid))   # PROCESS_QUERY_LIMITED_INFORMATION
        if not handle:
            return None
        try:
            size = ctypes.c_ulong(0)
            ntdll.NtQueryInformationProcess(handle, 60, None, 0, ctypes.byref(size))
            if not size.value:
                return None
            buf = ctypes.create_string_buffer(size.value)
            status = ntdll.NtQueryInformationProcess(handle, 60, buf, size, ctypes.byref(size))
            if status != 0:
                return None

            class _UnicodeString(ctypes.Structure):
                _fields_ = [("Length", ctypes.c_ushort), ("MaximumLength", ctypes.c_ushort),
                            ("Buffer", ctypes.c_void_p)]

            us = _UnicodeString.from_buffer(buf)
            if not us.Buffer or not us.Length:
                return ""
            return ctypes.wstring_at(us.Buffer, us.Length // 2)
        finally:
            kernel32.CloseHandle(handle)
    except Exception:  # noqa: BLE001
        return None


def _looks_com_activated(pid: int) -> bool:
    """COM 拉起的 PowerPoint 命令行一定带 -Embedding 或 /automation；读不到命令行按「是」处理（保守）。"""
    cmd = _process_command_line(pid)
    if cmd is None:
        return True
    low = cmd.lower()
    return "-embedding" in low or "/embedding" in low or "/automation" in low


def _headless_powerpoint_pids_that_block_open(rows) -> set[int]:
    """会让「用户打开文件」误落进无窗口会话的 POWERPNT 进程。

    有可见窗口的是用户自己的 PowerPoint，放心交给系统打开。无窗口的分两种：
    - 父进程还在（预览自启的实例由 COM 激活服务拉起，父进程常驻）：可能被系统复用，必须等它退出；
    - 父进程已经不在：PowerPoint 主进程退出后留下的残留（2026-12-10 公司电脑：pid 2448，
      父进程 26172 早已退出，无窗口、0 MB、杀不掉）。它不接受新的打开请求，等它退出只会永远等下去。
    """
    alive = {pid for pid, _parent, _name in rows}
    ppt_pids = {pid for pid, _parent, name in rows if name.lower() == "powerpnt.exe"}
    blocking: set[int] = set()
    for pid, parent, name in rows:
        if pid <= 0 or name.lower() != "powerpnt.exe":
            continue
        if _pid_has_visible_window(pid):
            continue
        if parent > 0 and parent not in alive and not _looks_com_activated(pid):
            # 父进程已不在、而且不是 COM 拉起的（命令行没有 -Embedding / /automation）：
            # 是用户打开文件后留下的残留。COM 拉起的无窗口实例（包括渲染子进程崩溃后
            # 留下的预览实例）即使父进程没了也照样等，防止用户文件落进看不见的会话（评审 r1 P2-1）。
            continue
        if parent in ppt_pids and _pid_has_visible_window(parent):
            # 父进程是用户那个有窗口的 PowerPoint：受保护视图的辅助进程
            # （PPT16PVProcessClass，/Embedding），它跟着用户会话走，不接新的打开请求（评审 r3）
            continue
        blocking.add(pid)
    return blocking


def wait_for_external_open_ready(timeout_sec: float = 3.0) -> bool:
    """Wait until Windows cannot reuse a headless PowerPoint preview process.

    A visible PowerPoint session belongs to the user and is safe for shell-open.
    A headless process is not: Windows may reuse it and expose preview DPI/state.
    """
    deadline = time.monotonic() + max(0.0, float(timeout_sec))
    while True:
        rows = _process_snapshot()
        if rows is not None and not _headless_powerpoint_pids_that_block_open(rows):
            return True
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            return False
        time.sleep(min(0.05, remaining))
def background_powerpoint_allowed() -> bool:
    """Return whether non-user-triggered PowerPoint rendering may run."""
    flag = _env_bool("PPTUTOR_BACKGROUND_POWERPOINT_RENDER")
    if flag is not None:
        return flag
    return not _powerpoint_active()


@contextlib.contextmanager
def _com_slot(hi_priority: bool, priority: int | None = None):
    """Acquire the single COM render slot.

    Lower numeric priority wins. ``hi_priority`` remains compatible with older
    callers and maps to priority 0.
    """
    global _busy, _hi_waiting
    if priority is None:
        priority = 0 if hi_priority else 100
    priority = int(priority)
    with _cv:
        if hi_priority:
            _hi_waiting += 1
        _waiting_by_priority[priority] = _waiting_by_priority.get(priority, 0) + 1
        while _busy or any(p < priority and n > 0 for p, n in _waiting_by_priority.items()):
            _cv.wait()
        n = _waiting_by_priority.get(priority, 0) - 1
        if n > 0:
            _waiting_by_priority[priority] = n
        else:
            _waiting_by_priority.pop(priority, None)
        if hi_priority:
            _hi_waiting -= 1
        _busy = True
    try:
        yield
    finally:
        with _cv:
            _busy = False
            _cv.notify_all()


def _initialize_renderer_com() -> None:
    """Initialize COM once for the renderer thread/apartment."""
    if bool(getattr(_state, "com_initialized_by_renderer", False)):
        return
    import pythoncom

    pythoncom.CoInitialize()
    _state.com_initialized_by_renderer = True


def _attach_borrowed_powerpoint():
    """Attach to an existing user PowerPoint for one explicit preview session.

    PowerPoint is a single-instance COM server.  There is no supported way to
    create a second, process-isolated automation server beside the user's app.
    This path therefore borrows only the Application reference; the renderer
    still opens an exact, read-only, windowless snapshot and owns only that
    Presentation.  Cleanup never calls Quit or terminates this process.
    """
    app = getattr(_state, "app", None)
    if app is not None:
        return app
    existing_pids = _powerpoint_process_ids()
    if not existing_pids:
        raise PowerPointSessionBusy("no existing PowerPoint process is available to borrow")

    import win32com.client

    _initialize_renderer_com()
    _state.app_window_pid = None
    try:
        app = win32com.client.GetActiveObject("PowerPoint.Application")
    except Exception:
        app = _visible_powerpoint_app_via_window(existing_pids)
        if app is None:
            _release_local_app_reference()
            raise PowerPointServerUnavailable("the active PowerPoint COM server is unavailable") from None

    borrowed_pid = _pid_for_app(app) or getattr(_state, "app_window_pid", None)
    _state.app_window_pid = None
    if borrowed_pid is None and len(existing_pids) == 1:
        borrowed_pid = next(iter(existing_pids))
    if borrowed_pid is None:
        # 拿不到 HWND 时：用户自己的 PowerPoint 一定有可见窗口；恰好一个有窗口的就是它
        visible = [pid for pid in existing_pids if _pid_has_visible_window(pid)]
        if len(visible) == 1:
            borrowed_pid = visible[0]
    if borrowed_pid is None or borrowed_pid not in existing_pids:
        _state.app = app
        _state.app_mode = "borrowed"
        _release_local_app_reference()
        raise PowerPointSessionBusy("cannot audit the active PowerPoint process")

    _state.app = app
    _state.app_mode = "borrowed"
    _state.app_borrowed_pid = int(borrowed_pid)
    _state.app_owned_pid = None
    _state.app_owned_handle = None
    log.info("borrowing active PowerPoint for a hidden read-only snapshot: pid=%s", borrowed_pid)
    return app


def _visible_powerpoint_app_via_window(existing_pids) -> object | None:
    """GetActiveObject 拿不到时（PowerPoint 冷启动后还没失去过焦点、没登记 ROT，KB238610），
    从用户可见的文档窗口取 Application（与「打开到当前页」同一条路）。只认进程表里有的 PID。
    2026-12-11 绿区压测：上一份稿刚由 PowerPoint 打开、窗口仍在，点预览报 COM server unavailable。"""
    _state.app_window_pid = None
    try:
        import win32process  # type: ignore

        from .actions import _document_windows_with_frame

        for frame, window in _document_windows_with_frame(None):
            # Application.HWND 常取不到：PID 直接按主窗口（PPTFrameClass）句柄读
            try:
                pid = int(win32process.GetWindowThreadProcessId(frame)[1])
                if pid not in existing_pids or not _pid_has_visible_window(pid):
                    continue
                app = window.Application
            except Exception as exc:  # A document can close while the windows are enumerated.
                log.debug("PowerPoint document window disappeared: %s", exc)
                continue
            if app is not None:
                _state.app_window_pid = pid
                return app
    except Exception as exc:  # noqa: BLE001
        log.debug("window-based PowerPoint attach unavailable: %s", exc)
    return None


def _demote_owned_session_if_shared(app) -> bool:
    """Relinquish all process-exit authority if the owned server became user-visible."""
    owned_pid = getattr(_state, "app_owned_pid", None)
    if owned_pid is None:
        return False
    try:
        visible = _pid_has_visible_window(int(owned_pid))
        total_presentations = int(app.Presentations.Count)
        renderer_presentations = len(list(getattr(_state, "owned_presentations", [])))
        has_foreign_document = total_presentations > renderer_presentations
    except Exception:  # noqa: BLE001 an uncertain ownership audit must fail closed
        visible = True
        has_foreign_document = True
    if not visible and not has_foreign_document:
        return False

    handle = getattr(_state, "app_owned_handle", None)
    _close_process_handle(handle)
    _state.app_owned_pid = None
    _state.app_owned_handle = None
    _state.app_borrowed_pid = int(owned_pid)
    _state.app_mode = "borrowed"
    log.info(
        "preview PowerPoint became user-owned; process-exit authority relinquished: pid=%s",
        owned_pid,
    )
    return True


def _app_for_render(*, allow_borrowed_session: bool):
    """Return an owned app, or explicitly borrow the already-running user app."""
    app = getattr(_state, "app", None)
    if app is not None:
        _demote_owned_session_if_shared(app)
        if getattr(_state, "app_mode", None) == "borrowed" and not allow_borrowed_session:
            raise PowerPointSessionBusy("background work may not borrow the user PowerPoint session")
        return app

    existing_pids = _powerpoint_process_ids()
    if existing_pids is None:
        raise PowerPointSessionBusy(
            "cannot audit PowerPoint process ownership; preview renderer disabled"
        )
    if existing_pids:
        if allow_borrowed_session:
            try:
                return _attach_borrowed_powerpoint()
            except PowerPointServerUnavailable:
                # 2026-12-09 公司电脑实测：PowerPoint 主进程退出后留下一个无窗口、只占 2 MB 的
                # POWERPNT 残留进程（命令行带 /ou 打开文件，挂了 5 天）。它不是自动化服务，借不到；
                # 原逻辑又因为「有 POWERPNT 在跑」拒绝自启，于是每次点预览都失败。
                # 这些进程都没有可见窗口时，就自启一个本程序专属的 PowerPoint：残留进程原样不碰，
                # 新实例的归属照旧用「不在原有进程集合里 + 激活父进程」双重证明，证明不了就安全放弃。
                if any(_pid_has_visible_window(pid) for pid in existing_pids):
                    raise
                log.info("only window-less PowerPoint processes without a COM server %s; "
                         "starting an owned preview instance", sorted(existing_pids))
                return _get_app(foreign_pids=existing_pids)
        raise PowerPointSessionBusy(
            "PowerPoint is already running; background renderer will not attach"
        )
    try:
        return _get_app()
    except PowerPointSessionBusy:
        # Close the race where the user starts PowerPoint between the process
        # audit above and DispatchEx.  Only the explicit clicked-preview path may
        # recover by borrowing the now-active server.
        now_running = _powerpoint_process_ids()
        if allow_borrowed_session and now_running:
            return _attach_borrowed_powerpoint()
        raise


def _get_app(*, foreign_pids: set[int] | None = None):
    """自启本程序专属的 PowerPoint。foreign_pids：已确认是无窗口、无自动化服务的残留进程，
    允许它们存在（绝不连接、关闭或结束它们）；除此之外有任何 POWERPNT 在跑都拒绝。"""
    app = getattr(_state, "app", None)
    if app is not None:
        return app
    existing_pids = _powerpoint_process_ids()
    if existing_pids is None:
        raise PowerPointSessionBusy(
            "cannot audit PowerPoint process ownership; preview renderer disabled"
        )
    if existing_pids and not (foreign_pids and existing_pids <= set(foreign_pids)):
        raise PowerPointSessionBusy(
            "PowerPoint is already running; refusing to attach the preview renderer"
        )
    import win32com.client

    _initialize_renderer_com()
    try:
        app = win32com.client.DispatchEx("PowerPoint.Application")
    except Exception:
        _release_local_app_reference()
        raise
    _state.app = app
    _state.app_mode = "owned"
    _state.app_borrowed_pid = None
    if foreign_pids:
        # 残留进程旁自启：DispatchEx 若实际连到了某个已有进程（HWND 指回旧 PID），绝不靠
        # 「轮询新出现的 POWERPNT」兜底认领——那一刻别的程序也可能刚拉起一个（评审 r1 P2-2）
        direct = _pid_for_app(app)
        if direct is not None and direct in existing_pids:
            _state.app_owned_pid = None
            _release_local_app_reference()
            raise PowerPointSessionBusy(
                "DispatchEx attached to an existing PowerPoint; refusing ownership")
    owned_pid = _discover_owned_powerpoint_pid(app, existing_pids=existing_pids)
    if owned_pid is None or owned_pid in existing_pids:
        _state.app_owned_pid = None
        _release_local_app_reference()
        raise PowerPointSessionBusy(
            "could not prove exclusive ownership of the preview PowerPoint process"
        )
    if not _powerpoint_process_has_renderer_activation_parent(owned_pid):
        _state.app_owned_pid = None
        _release_local_app_reference()
        raise PowerPointSessionBusy(
            "could not prove the PowerPoint COM activation parent"
        )
    _state.app_owned_pid = owned_pid
    _state.app_owned_handle = _open_owned_powerpoint_handle(owned_pid)
    # Force every future first-session decision to observe current ROT state,
    # not the cached pre-creation "no PowerPoint" result.
    _invalidate_powerpoint_active_cache()
    return app


def _release_local_app_reference() -> None:
    """Release this COM apartment; quit only a proven-owned, empty, headless app."""
    app = getattr(_state, "app", None)
    owned_pid = getattr(_state, "app_owned_pid", None)
    owned_handle = getattr(_state, "app_owned_handle", None)
    # A transient RPC rejection can make Presentation.Close fail.  Dropping the
    # COM apartment here would orphan the hash-named snapshot in PowerPoint and
    # let Windows later reuse that hidden session for a user's real document.
    # Keep the proven-owned reference so a later close/shutdown can retry.
    if app is not None and list(getattr(_state, "owned_presentations", [])):
        return
    if app is not None and owned_pid is not None:
        try:
            # Headless PowerPoint commonly exposes no usable HWND.  The process
            # handle captured at creation is stronger proof than a late HWND
            # lookup and remains bound to the same process even after PID reuse.
            same_process = owned_handle is not None or _pid_for_app(app) == int(owned_pid)
            empty = int(app.Presentations.Count) == 0
            headless = not _pid_has_visible_window(int(owned_pid))
            if same_process and empty and headless:
                if not _request_owned_powerpoint_exit(
                    app,
                    int(owned_pid),
                    owned_handle=owned_handle,
                ):
                    log.warning(
                        "owned preview PowerPoint did not accept bounded exit: pid=%s",
                        owned_pid,
                    )
                    # Keep the exact process handle and COM reference for a later
                    # idle-cleanup retry.  Forgetting them here can leave a
                    # headless POWERPNT.EXE alive for Explorer to reuse, carrying
                    # the preview snapshot name and rendering state into the
                    # user's next normal presentation.
                    return
        except Exception as exc:  # noqa: BLE001 release below remains mandatory
            log.debug("owned preview PowerPoint did not quit cleanly: %s", exc)
    _close_process_handle(owned_handle)
    _state.app = None
    _state.app_mode = None
    _state.app_borrowed_pid = None
    _state.app_owned_pid = None
    _state.app_owned_handle = None
    _invalidate_powerpoint_active_cache()
    if bool(getattr(_state, "com_initialized_by_renderer", False)):
        try:
            import pythoncom

            pythoncom.CoUninitialize()
        except Exception:  # noqa: BLE001
            pass
    _state.com_initialized_by_renderer = False


def _request_owned_powerpoint_exit(
    app,
    owned_pid: int,
    *,
    owned_handle=None,
    graceful_wait_sec: float = 0.35,
) -> bool:
    """Bounded exit for this renderer's proven-empty, headless POWERPNT.EXE.

    ``PowerPoint.Application.Quit`` can block the COM apartment for roughly a
    minute even after the last presentation is closed.  That leaves every next
    page preview queued behind cleanup.  We instead post the normal window-close
    message, wait briefly, and only if the *same exact process* is still both
    empty and headless terminate that process handle.  Any visible window,
    foreign PID, user document, audit failure, or non-Windows platform makes the
    operation fail closed without touching PowerPoint.
    """
    if os.name != "nt":
        return False
    pid = int(owned_pid or 0)
    if pid <= 0:
        return False
    opened_here = False
    try:
        if owned_handle is None and _pid_for_app(app) != pid:
            return False
        if int(app.Presentations.Count) != 0:
            return False
        if _pid_has_visible_window(pid):
            return False

        import win32api  # type: ignore
        import win32con  # type: ignore
        import win32event  # type: ignore
        import win32gui  # type: ignore

        handle = owned_handle
        if handle is None:
            access = int(win32con.PROCESS_TERMINATE) | int(win32con.SYNCHRONIZE)
            handle = win32api.OpenProcess(access, False, pid)
            opened_here = True
    except Exception:  # noqa: BLE001 ownership/handle uncertainty means no action
        return False

    try:
        status = win32event.WaitForSingleObject(handle, 0)
        if status == win32event.WAIT_OBJECT_0:
            return True
        if status != win32event.WAIT_TIMEOUT:
            return False
        try:
            hwnd = _app_hwnd(app)
            if hwnd is not None:
                win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
        except Exception:  # noqa: BLE001 bounded hard exit remains available
            pass

        wait_ms = max(0, int(float(graceful_wait_sec) * 1000))
        if win32event.WaitForSingleObject(handle, wait_ms) == win32event.WAIT_OBJECT_0:
            return True

        # Re-check the only property available without another potentially
        # blocking COM round-trip.  A user-visible session is never terminated.
        if _pid_has_visible_window(pid):
            return False
        # Close the race where a user's document is routed into the preview
        # server between the first audit and the bounded exit request.
        if int(app.Presentations.Count) != 0:
            return False
        win32api.TerminateProcess(handle, 0)
        return (
            win32event.WaitForSingleObject(handle, 2000)
            == win32event.WAIT_OBJECT_0
        )
    except Exception:  # noqa: BLE001 never widen the kill boundary on failure
        return False
    finally:
        if opened_here:
            _close_process_handle(handle)


def _cleanup_snapshot() -> None:
    snapshot = getattr(_state, "snapshot_path", None)
    _state.snapshot_path = None
    _state.snapshot_src = None
    _state.snapshot_key = None
    if snapshot:
        try:
            os.remove(snapshot)
        except OSError:
            pass


def _cleanup_stale_snapshots(max_age_sec: float = 24 * 60 * 60) -> int:
    if bool(getattr(_state, "stale_snapshots_checked", False)):
        return 0
    _state.stale_snapshots_checked = True
    removed = 0
    cutoff = time.time() - max(0.0, float(max_age_sec))
    directory = cache_dir() / "render_snapshots"
    try:
        candidates = list(directory.iterdir())
    except OSError:
        return 0
    current = os.path.normcase(str(getattr(_state, "snapshot_path", "") or ""))
    for candidate in candidates:
        try:
            if (
                not candidate.is_file()
                or os.path.normcase(str(candidate)) == current
                or candidate.stat().st_mtime >= cutoff
            ):
                continue
            candidate.unlink()
            removed += 1
        except OSError:
            continue
    return removed


def maintain_render_cache(
    *,
    max_bytes: int = _RENDER_CACHE_MAX_BYTES,
    max_files: int = _RENDER_CACHE_MAX_FILES,
) -> dict[str, int]:
    """Bound COM PNGs and purge every legacy non-COM preview artifact."""
    maximum_bytes = max(1, int(max_bytes))
    maximum_files = max(1, int(max_files))
    fallback_dirs_deleted = 0
    for name in ("compat_pdf", "compat_work", "compat_profile"):
        directory = cache_dir() / name
        try:
            if not directory.exists():
                continue
            shutil.rmtree(directory)
            fallback_dirs_deleted += 1
        except OSError:
            continue

    candidates: list[tuple[float, int, Path]] = []
    fallback_files_deleted = 0
    try:
        entries = list(cache_dir().iterdir())
    except OSError:
        return {
            "files": 0,
            "bytes": 0,
            "deleted": 0,
            "fallback_dirs_deleted": fallback_dirs_deleted,
            "fallback_files_deleted": fallback_files_deleted,
        }
    for candidate in entries:
        if not _RENDER_CACHE_PATTERN.fullmatch(candidate.name):
            continue
        if "_safe_" in candidate.name.casefold():
            try:
                candidate.unlink()
                fallback_files_deleted += 1
            except OSError:
                pass
            continue
        try:
            stat = candidate.stat()
            if not candidate.is_file():
                continue
        except OSError:
            continue
        candidates.append((float(stat.st_mtime), int(stat.st_size), candidate))
    total_bytes = sum(size for _mtime, size, _path in candidates)
    if len(candidates) <= maximum_files and total_bytes <= maximum_bytes:
        return {
            "files": len(candidates),
            "bytes": total_bytes,
            "deleted": 0,
            "fallback_dirs_deleted": fallback_dirs_deleted,
            "fallback_files_deleted": fallback_files_deleted,
        }

    target_bytes = max(1, int(maximum_bytes * _RENDER_CACHE_TRIM_RATIO))
    target_files = max(1, int(maximum_files * _RENDER_CACHE_TRIM_RATIO))
    deleted = 0
    remaining = len(candidates)
    for _mtime, size, candidate in sorted(candidates, key=lambda item: item[0]):
        if remaining <= target_files and total_bytes <= target_bytes:
            break
        try:
            candidate.unlink()
        except OSError:
            continue
        deleted += 1
        remaining -= 1
        total_bytes = max(0, total_bytes - size)
    return {
        "files": remaining,
        "bytes": total_bytes,
        "deleted": deleted,
        "fallback_dirs_deleted": fallback_dirs_deleted,
        "fallback_files_deleted": fallback_files_deleted,
    }


def _snapshot_for_render(path: str, cache_key: str) -> str | None:
    """Copy the source file once per render key so COM never opens the live file."""
    snapshot = getattr(_state, "snapshot_path", None)
    if (
        snapshot
        and getattr(_state, "snapshot_src", None) == path
        and getattr(_state, "snapshot_key", None) == cache_key
        and os.path.exists(snapshot)
    ):
        return snapshot

    _cleanup_snapshot()
    _cleanup_stale_snapshots()
    try:
        snap_dir = cache_dir() / "render_snapshots"
        snap_dir.mkdir(parents=True, exist_ok=True)
        suffix = Path(path).suffix or ".pptx"
        out = snap_dir / f"{cache_key}{suffix}"
        tmp = out.with_suffix(out.suffix + ".tmp")
        shutil.copy2(path, tmp)
        os.replace(tmp, out)
        _state.snapshot_path = str(out)
        _state.snapshot_src = path
        _state.snapshot_key = cache_key
        return str(out)
    except Exception as exc:  # noqa: BLE001
        log.warning("snapshot copy failed path=%s: %s", path, exc)
        _cleanup_snapshot()
        return None


def prewarm() -> bool:
    """Warm PowerPoint only when background COM work is safe."""
    if not background_powerpoint_allowed():
        return False
    if _ipc_enabled():
        try:
            from . import render_client

            render_client.prewarm()
            return True
        except Exception:  # noqa: BLE001
            return False
    try:
        _get_app()
        return True
    except Exception:  # noqa: BLE001
        return False


def _normalized_com_path(value: object) -> str:
    try:
        return os.path.normcase(os.path.abspath(str(value or "")))
    except Exception:  # noqa: BLE001
        return ""


def _active_presentation_path(app) -> str | None:
    try:
        value = str(app.ActivePresentation.FullName or "")
        return _normalized_com_path(value) if value else None
    except Exception:  # noqa: BLE001 no active presentation is a valid state
        return None


def _audit_borrowed_hidden_presentation(
    app,
    pres,
    expected_path: str,
    *,
    windows_before: int,
    presentations_before: int,
    active_before: str | None,
) -> None:
    """Prove that borrowing did not create/activate a user-visible document window."""
    problems: list[str] = []
    try:
        if int(pres.ReadOnly) == 0:
            problems.append("snapshot is writable")
    except Exception:  # noqa: BLE001 missing proof is unsafe in a user session
        problems.append("read-only state unavailable")
    try:
        if int(pres.Windows.Count) != 0:
            problems.append("snapshot created a document window")
    except Exception:  # noqa: BLE001
        problems.append("snapshot window state unavailable")
    try:
        if _normalized_com_path(pres.FullName) != _normalized_com_path(expected_path):
            problems.append("PowerPoint opened a different document")
    except Exception:  # noqa: BLE001
        problems.append("snapshot identity unavailable")
    try:
        if int(app.Windows.Count) != int(windows_before):
            problems.append("user window count changed")
    except Exception:  # noqa: BLE001
        problems.append("application window state unavailable")
    try:
        if int(app.Presentations.Count) != int(presentations_before) + 1:
            problems.append("presentation collection changed unexpectedly")
    except Exception:  # noqa: BLE001
        problems.append("presentation collection state unavailable")
    active_after = _active_presentation_path(app)
    if active_before is not None and active_after != active_before:
        problems.append("active user presentation changed")
    if problems:
        raise PowerPointSessionBusy(
            "borrowed PowerPoint hidden snapshot audit failed: " + "; ".join(problems)
        )


def _close_unaccepted_presentation(pres) -> bool:
    """Close an opened snapshot that failed the borrowed-session audit."""
    for attempt in range(3):
        try:
            pres.Close()
            return True
        except Exception:  # noqa: BLE001 PowerPoint may transiently reject RPC calls
            if attempt < 2:
                time.sleep(0.05)
    owned = list(getattr(_state, "owned_presentations", []))
    if not any(item is pres for item in owned):
        owned.append(pres)
    _state.owned_presentations = owned
    return False


def _open_pres(app, path: str, cache_key: str):
    """复用上次打开的 Presentation：同文件同内容直接返回，免重复 Open（翻页 / 多次预览
    同一稿，最耗时的就是 Open，大稿尤甚）；换文件或文件已变（cache_key 含 mtime+size）
    则关旧开新。ReadOnly 打开不锁文件写入（实测），不影响恢复/导出覆盖该文件。"""
    if (getattr(_state, "pres", None) is not None
            and getattr(_state, "pres_path", None) == path
            and getattr(_state, "pres_key", None) == cache_key):
        if getattr(_state, "app_mode", None) == "borrowed":
            try:
                if int(_state.pres.Windows.Count) != 0:
                    raise PowerPointSessionBusy(
                        "borrowed PowerPoint snapshot unexpectedly became visible"
                    )
            except PowerPointSessionBusy:
                raise
            except Exception:
                raise PowerPointSessionBusy(
                    "borrowed PowerPoint snapshot visibility cannot be audited"
                ) from None
        return _state.pres
    if not _close_pres(clean_snapshot=False):
        raise RuntimeError("previous preview presentation is still closing")
    borrowed = getattr(_state, "app_mode", None) == "borrowed"
    windows_before = 0
    presentations_before = 0
    active_before = None
    if borrowed:
        try:
            windows_before = int(app.Windows.Count)
        except Exception:
            raise PowerPointSessionBusy(
                "borrowed PowerPoint application windows cannot be audited"
            ) from None
        try:
            presentations_before = int(app.Presentations.Count)
        except Exception:
            raise PowerPointSessionBusy(
                "borrowed PowerPoint presentation collection cannot be audited"
            ) from None
        active_before = _active_presentation_path(app)
        if presentations_before > 0 and active_before is None:
            # Failing to read ActivePresentation used to be treated exactly
            # like an empty user session.  We would then open into a process
            # that was visibly editing a document but had no before-state to
            # compare, so the most important non-interference audit failed
            # open.  Missing proof in a user's PowerPoint must fail closed.
            raise PowerPointSessionBusy(
                "borrowed PowerPoint active presentation cannot be audited"
            )
    pres = app.Presentations.Open(path, ReadOnly=1, WithWindow=0)
    if borrowed:
        try:
            _audit_borrowed_hidden_presentation(
                app,
                pres,
                path,
                windows_before=windows_before,
                presentations_before=presentations_before,
                active_before=active_before,
            )
        except Exception:
            _close_unaccepted_presentation(pres)
            raise
    _state.pres = pres
    owned = list(getattr(_state, "owned_presentations", []))
    if not any(item is pres for item in owned):
        owned.append(pres)
    _state.owned_presentations = owned
    _state.pres_path = path
    _state.pres_key = cache_key
    try:
        sw = float(pres.PageSetup.SlideWidth)
        sh = float(pres.PageSetup.SlideHeight)
        _state.pres_ratio = sh / sw if sw else 9 / 16
    except Exception:  # noqa: BLE001
        _state.pres_ratio = 9 / 16
    return pres


def _close_pres(*, clean_snapshot: bool = True) -> bool:
    pres = getattr(_state, "pres", None)
    owned = list(getattr(_state, "owned_presentations", []))
    if pres is not None and not any(item is pres for item in owned):
        owned.append(pres)
    # Close only presentations explicitly opened by this renderer.  Keeping all
    # references (not just the latest) lets shutdown recover from a prior Close
    # failure instead of leaking hash-named snapshot decks into the taskbar.
    failed = []
    for item in owned:
        closed = False
        for attempt in range(3):
            try:
                item.Close()
                closed = True
                break
            except Exception:  # noqa: BLE001 PowerPoint may temporarily reject RPC calls
                if attempt < 2:
                    time.sleep(0.05)
        if not closed:
            failed.append(item)
    _state.owned_presentations = failed
    _state.pres = None
    _state.pres_path = None
    _state.pres_key = None
    if clean_snapshot and not failed:
        _cleanup_snapshot()
    return not failed


def cache_key_for_metadata(path: str, mtime: float, size: int) -> str:
    """Pure cache-key calculation safe for the GUI thread."""
    # v1.0.14 deliberately invalidates v1.0.13 cache entries because those
    # PNGs may have come from non-COM fallbacks.  Every readable cache
    # key from this generation therefore certifies a PowerPoint COM export.
    raw = (
        f"{_RENDER_CACHE_GENERATION}|{os.path.abspath(path)}|"
        f"{float(mtime)}|{int(size)}"
    )
    return xxhash.xxh64(raw.encode("utf-8")).hexdigest()


def default_cache_key(path: str) -> str | None:
    """以 路径+mtime+size 派生缓存键；文件变了就换新键、自动失效旧图。"""
    try:
        st = os.stat(path)
    except OSError:
        return None
    return cache_key_for_metadata(path, st.st_mtime, st.st_size)


def _ipc_enabled() -> bool:
    try:
        from .render_client import should_use_ipc

        return should_use_ipc()
    except Exception:  # noqa: BLE001
        return False


def close_current_presentation() -> None:
    """Release the presentation currently held by this renderer without quitting PowerPoint."""
    if _ipc_enabled():
        try:
            from . import render_client

            render_client.close_current_presentation()
            return
        except Exception:  # noqa: BLE001
            pass
    _close_pres()


def release_session() -> bool:
    """Release all PowerPoint state but keep the isolated renderer service alive.

    The packaged GUI pays Python/PyInstaller child startup only once.  After an
    idle preview we close the exact snapshot and either exit our proven-owned
    headless PowerPoint or drop the borrowed user Application reference.  The
    child then blocks on its local socket with no polling and no COM server.
    """
    if _ipc_enabled():
        try:
            from . import render_client

            return bool(render_client.release_session())
        except Exception:  # noqa: BLE001
            return False
    closed = _close_pres()
    _release_local_app_reference()
    return bool(closed and getattr(_state, "app", None) is None)


def find_cached_render(
    path: str,
    page_no: int,
    cache_key: str | None = None,
    min_long_edge: int = 1,
) -> Path | None:
    """Return an existing cached render that is sharp enough for this request."""
    path = os.path.abspath(path)
    if cache_key is None:
        cache_key = default_cache_key(path)
        if cache_key is None:
            return None
    min_long_edge = int(min_long_edge)
    prefix = f"{cache_key}_{page_no}_"
    best: tuple[int, Path] | None = None
    for candidate in cache_dir().glob(f"{prefix}*.png"):
        if not candidate.is_file():
            continue
        try:
            if candidate.stat().st_size <= 0:
                continue
        except OSError:
            continue
        stem = candidate.stem
        if not stem.startswith(prefix):
            continue
        try:
            edge = int(stem[len(prefix):])
        except ValueError:
            continue
        if edge < min_long_edge:
            continue
        if best is None or edge > best[0]:
            best = (edge, candidate)
    return best[1] if best is not None else None


def _render_page_direct(
    path: str,
    page_no: int,
    cache_key: str | None = None,
    long_edge: int = 2560,
    hi_priority: bool = False,
    priority: int | None = None,
    use_snapshot: bool = False,
    existing_session_only: bool = False,
    allow_borrowed_session: bool = False,
    retry: bool = False,
) -> Path | None:
    """导出 path 第 page_no 页（1-based）为高清 PNG，返回缓存路径；失败返回 None。

    long_edge 为长边像素，高度按 slide 实际宽高比自适应（兼容 16:9 / 4:3）。
    缓存文件名含 long_edge，提分辨率后旧低清缓存自动失效。
    hi_priority=True（预览）抢占共享 COM 锁，缩略图等低优先渲染让路（见 _priority）。
    """
    _state.last_error = ""
    _state.last_error_category = "other"
    path = os.path.abspath(path)
    if not os.path.exists(path):
        _state.last_error = "source file does not exist"
        _state.last_error_category = "missing_file"
        return None
    if cache_key is None:
        cache_key = default_cache_key(path)
        if cache_key is None:
            return None
    out = cache_dir() / f"{cache_key}_{page_no}_{long_edge}.png"
    if out.exists() and out.stat().st_size > 0:
        return out
    cached = find_cached_render(path, page_no, cache_key=cache_key, min_long_edge=long_edge)
    if cached is not None:
        return cached
    if not os.path.exists(path):
        _state.last_error = "source file does not exist"
        return None

    fail_key = (path, int(page_no), cache_key, int(long_edge))
    if retry:
        _failed_until.pop(fail_key, None)
    if time.monotonic() < _failed_until.get(fail_key, 0.0):
        _state.last_error = "preview is temporarily throttled after a recent failure"
        return None
    _sweep_failed_until()

    with _com_slot(hi_priority, priority):  # COM 串行单槽（预览优先抢占缩略图）
        if (
            not existing_session_only
            and getattr(_state, "app", None) is None
            and _powerpoint_active(force=True)
            and not allow_borrowed_session
        ):
            # Background work must never attach to the user's PowerPoint.  An
            # explicit clicked preview may use the audited borrowed path below.
            log.info("PowerPoint is active; background COM render declined safely")
            _state.last_error = "PowerPoint is active; background preview declined safely"
            _state.last_error_category = "busy_timeout"
            return None
        try:
            if existing_session_only:
                # Low-CPU prefetch may reuse the exact safe-snapshot session opened
                # by a preceding user preview, but must never start/attach to
                # PowerPoint or open another presentation in the background.
                open_path = getattr(_state, "snapshot_path", None)
                pres = getattr(_state, "pres", None)
                if not (
                    use_snapshot
                    and pres is not None
                    and open_path
                    and os.path.exists(open_path)
                    and getattr(_state, "snapshot_src", None) == path
                    and getattr(_state, "snapshot_key", None) == cache_key
                    and getattr(_state, "pres_path", None) == open_path
                    and getattr(_state, "pres_key", None) == cache_key
                ):
                    _state.last_error = "no reusable preview session"
                    return None
            else:
                app = _app_for_render(
                    allow_borrowed_session=bool(allow_borrowed_session)
                )
                open_path = path
                if use_snapshot:
                    open_path = _snapshot_for_render(path, cache_key)
                    if open_path is None:
                        _state.last_error = "snapshot copy failed"
                        return None
                pres = _open_pres(app, open_path, cache_key)  # 复用已打开的同文件，免重复 Open
            if page_no < 1 or page_no > int(pres.Slides.Count):
                _state.last_error = "page number is out of range"
                return None
            # 按 slide 实际宽高比算输出像素（宽高比随 pres 缓存，避免每页重取）
            width = long_edge
            height = max(1, int(round(width * getattr(_state, "pres_ratio", 9 / 16))))
            pres.Slides(page_no).Export(str(out), "PNG", width, height)
            if out.exists() and out.stat().st_size > 0:
                _failed_until.pop(fail_key, None)
                _state.last_error = ""
                return out
            _state.last_error = "PowerPoint exported an empty preview"
            return None
        except PowerPointSessionBusy as e:
            # This is an expected safety decision, not a broken-file failure;
            # do not poison the page's 90-second retry cache.
            log.info("COM-only preview skipped: %s", e)
            _state.last_error = str(e)
            _state.last_error_category = "busy_timeout"
            return None
        except Exception as e:  # noqa: BLE001
            from .render_errors import classify_error
            _state.last_error = f"{type(e).__name__}: {e}"
            _state.last_error_category = classify_error(e)
            if _is_powerpoint_busy_error(e):
                # A rejected call says nothing about the document's health.
                # Keep our exact snapshot for a later request/idle cleanup and
                # let the user retry as soon as PowerPoint is available again.
                # Do not loop while the user is editing or handling a dialog.
                log.info("PowerPoint busy; preview can be retried path=%s page=%s: %s", path, page_no, e)
                return None
            log.warning("render_page failed path=%s page=%s: %s", path, page_no, e)
            if _state.last_error_category == "other":
                _failed_until[fail_key] = time.monotonic() + _FAILED_TTL_SEC
            _close_pres()       # 关掉可能损坏的 pres
            _release_local_app_reference()  # 丢弃损坏的 COM apartment，下次重建
            return None
        # 不再每次 Close——保持打开供同文件翻页复用（shutdown 统一关）


def render_page(
    path: str,
    page_no: int,
    cache_key: str | None = None,
    long_edge: int = 2560,
    hi_priority: bool = False,
    priority: int | None = None,
    use_snapshot: bool = False,
    existing_session_only: bool = False,
    allow_borrowed_session: bool = False,
    one_shot: bool = False,
    retry: bool = False,
) -> Path | None:
    """Render a page, using a child process in packaged GUI builds."""
    _state.last_error = ""
    _state.last_error_category = "other"
    if not _ipc_enabled():
        direct_kwargs = {
            "cache_key": cache_key,
            "long_edge": long_edge,
            "hi_priority": hi_priority,
            "priority": priority,
            "use_snapshot": use_snapshot,
            "allow_borrowed_session": bool(allow_borrowed_session),
        }
        if existing_session_only:
            direct_kwargs["existing_session_only"] = True
        if retry:
            direct_kwargs["retry"] = True
        if one_shot:
            try:
                return _render_page_direct(path, page_no, **direct_kwargs)
            finally:
                shutdown()
        return _render_page_direct(path, page_no, **direct_kwargs)

    path = os.path.abspath(path)
    if not os.path.exists(path):
        _state.last_error = "source file does not exist"
        _state.last_error_category = "missing_file"
        return None
    if cache_key is None:
        cache_key = default_cache_key(path)
        if cache_key is None:
            return None
    out = cache_dir() / f"{cache_key}_{page_no}_{long_edge}.png"
    try:
        if out.exists() and out.stat().st_size > 0:
            return out
    except OSError:
        pass
    cached = find_cached_render(path, page_no, cache_key=cache_key, min_long_edge=long_edge)
    if cached is not None:
        return cached
    if not os.path.exists(path):
        return None
    try:
        from . import render_client

        client_kwargs = {
            "cache_key": cache_key,
            "long_edge": long_edge,
            "hi_priority": hi_priority,
            "priority": priority,
            "use_snapshot": use_snapshot,
            "allow_borrowed_session": bool(allow_borrowed_session),
        }
        if existing_session_only:
            client_kwargs["existing_session_only"] = True
        if retry:
            client_kwargs["retry"] = True
        if one_shot:
            png = render_client.render_page_once(path, page_no, **client_kwargs)
        else:
            png = render_client.render_page(path, page_no, **client_kwargs)
        if not png:
            _state.last_error = render_client.last_error()
            _state.last_error_category = render_client.last_error_category()
        return png
    except Exception as e:  # noqa: BLE001
        from .render_errors import classify_error
        _state.last_error = str(e)
        _state.last_error_category = classify_error(e)
        log.warning("renderer ipc failed path=%s page=%s: %s", path, page_no, e)
        return None


def render_page_once(
    path: str,
    page_no: int,
    cache_key: str | None = None,
    long_edge: int = 2560,
    hi_priority: bool = False,
    priority: int | None = None,
    use_snapshot: bool = False,
    allow_borrowed_session: bool = False,
) -> Path | None:
    """Render one historical preview and close that presentation atomically."""
    return render_page(
        path,
        page_no,
        cache_key=cache_key,
        long_edge=long_edge,
        hi_priority=hi_priority,
        priority=priority,
        use_snapshot=use_snapshot,
        allow_borrowed_session=allow_borrowed_session,
        one_shot=True,
    )


def abort_inflight() -> bool:
    """Abort only the isolated packaged renderer child; never user PowerPoint."""
    if not _ipc_enabled():
        return False
    try:
        from . import render_client

        return bool(render_client.abort_inflight())
    except Exception:  # noqa: BLE001 emergency cleanup must be best-effort
        return False


def shutdown() -> None:
    """退出 PowerPoint 实例并释放 COM。应用退出 / 渲染线程结束时调用。"""
    if _ipc_enabled():
        try:
            from . import render_client

            render_client.shutdown()
        except Exception:  # noqa: BLE001
            pass
    _close_pres()  # 关掉保持打开的 Presentation
    app = getattr(_state, "app", None)
    if app is None:
        _close_process_handle(getattr(_state, "app_owned_handle", None))
        _state.app_owned_pid = None
        _state.app_owned_handle = None
        _invalidate_powerpoint_active_cache()
        return
    # DispatchEx may still reuse a single-instance server, so Application.Quit is
    # delegated to the strict PID + empty + headless proof in
    # _release_local_app_reference.  Any user-visible or document-bearing session is
    # reference-released only and is never closed.
    _release_local_app_reference()


def diagnostic_lines() -> list[str]:
    if not _ipc_enabled():
        return ["renderer_ipc: enabled=False mode=com-only"]
    try:
        from . import render_client

        return [*render_client.diagnostic_lines(), "renderer_mode: com-only"]
    except Exception as e:  # noqa: BLE001
        return [f"renderer_ipc: enabled=True unavailable ({type(e).__name__}: {e})"]


def last_error() -> str:
    return str(getattr(_state, "last_error", "") or "")


def last_error_category() -> str:
    from .render_errors import normalize_category
    return normalize_category(getattr(_state, "last_error_category", "other"))
