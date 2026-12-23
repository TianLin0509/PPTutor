"""打开文件 / 打开所在文件夹（并选中）/ 打开并跳到指定页。"""
from __future__ import annotations

import logging
import os
import re
import subprocess
import time

from .config import PPT_EXTS

log = logging.getLogger(__name__)

_OPEN_ATTACH_TIMEOUT_SEC = 20.0   # 冷启动 PowerPoint 打开大稿可能要十几秒
_OPEN_ATTACH_POLL_SEC = 0.08
_OPEN_NO_POWERPOINT_GIVEUP_SEC = 6.0   # 这么久还没有 POWERPNT 进程：文件被 WPS 等别的程序打开了

# 盘符根：`C:\`。形状固定为三个字符，永远不含空格——下面正是靠这一点才敢不加引号。
_DRIVE_ROOT_RE = re.compile(r"^[A-Za-z]:\\$")


def open_file(path: str) -> bool:
    if not os.path.exists(path):
        return False
    target = os.path.normpath(os.path.abspath(path))
    if _DRIVE_ROOT_RE.match(target):
        # 双击一个「D:\」这样的文件夹结果时也得真能打开——os.startfile 对盘符根
        # 是彻底没反应的（实测），详见 open_drive_root。
        return open_drive_root(target)
    try:
        os.startfile(path)  # type: ignore[attr-defined]  # Windows only
        return True
    except OSError:
        return False


def _explorer_exe() -> str:
    """走绝对路径，别让 PATH 上的同名程序有机会顶上来。"""
    root = os.environ.get("SystemRoot") or os.environ.get("WINDIR") or r"C:\Windows"
    return os.path.join(root, "explorer.exe")


def _select_via_shell_api(target: str) -> bool:
    r"""SHOpenFolderAndSelectItems 定位并选中，完全不经过命令行。

    explorer 的命令行解析器是非标准的：`/select,` 后面的路径必须**自己**带引号，
    整体加引号（`"/select,C:\a b\c.pptx"`）它认不出来，会默默打开「文档」——
    这正是「打开成错误的文件夹」的来源。而 subprocess 传列表时，Windows 的
    list2cmdline 见参数里有空格就会整体加引号，于是**每个带空格的路径都中招**。
    路径里有逗号则相反：不加引号时 explorer 会在逗号处截断。

    所以首选根本不拼命令行的 shell API：空格、逗号、`&`、中文一律无所谓。
    """
    if os.name != "nt":
        return False
    try:
        import ctypes
        from ctypes import wintypes
    except ImportError:
        return False
    try:
        ole32 = ctypes.windll.ole32
        shell32 = ctypes.windll.shell32
    except (AttributeError, OSError):
        return False

    # 这个函数跑在后台线程（UI 走 _run_bg），COM 必须在本线程初始化。
    COINIT_APARTMENTTHREADED = 0x2
    RPC_E_CHANGED_MODE = -2147417850  # 0x80010106：本线程已按别的模型初始化过
    hr_init = ole32.CoInitializeEx(None, COINIT_APARTMENTTHREADED)
    need_uninit = hr_init in (0, 1)  # S_OK / S_FALSE 都要配对 CoUninitialize
    if hr_init < 0 and hr_init != RPC_E_CHANGED_MODE:
        return False

    def _parse(name: str):
        pidl = ctypes.c_void_p()
        hr = shell32.SHParseDisplayName(
            wintypes.LPCWSTR(name), None, ctypes.byref(pidl), 0, None)
        return pidl if hr >= 0 and pidl else None

    folder_pidl = item_pidl = None
    try:
        parent = os.path.dirname(target) or target
        folder_pidl = _parse(parent)
        item_pidl = _parse(target)
        if folder_pidl is None:
            return False
        if item_pidl is None:
            # 目录本身可定位不到子项时，退而打开该目录
            hr = shell32.SHOpenFolderAndSelectItems(folder_pidl, 0, None, 0)
            return hr >= 0
        arr = (ctypes.c_void_p * 1)(item_pidl)
        hr = shell32.SHOpenFolderAndSelectItems(folder_pidl, 1, arr, 0)
        return hr >= 0
    except (OSError, ValueError, AttributeError):
        return False
    finally:
        for pidl in (item_pidl, folder_pidl):
            if pidl:
                try:
                    ole32.CoTaskMemFree(pidl)
                except OSError:
                    pass
        if need_uninit:
            try:
                ole32.CoUninitialize()
            except OSError:
                pass


def is_path_root(target: str) -> bool:
    r"""盘符根 `C:\` 或 UNC 共享根 `\\server\share`：没有可供「在其中选中」的父目录。"""
    return os.path.dirname(target) == target


def open_drive_root(target: str) -> bool:
    r"""打开一个盘符根（`C:\`）。这条路径上每一步都是量出来的，别照直觉改。

    实测（Windows 11，用 Shell.Application 读回资源管理器实际停留位置）：

        os.startfile('C:\')                窗口集合完全没变化——什么都没发生
        ShellExecuteW(open/explore/None)   同上，三种动词都没反应
        explorer.exe "C:\\"                落到「文档」
        explorer.exe /select,C:\           落到「此电脑」
        explorer.exe C:\                   ✅ 正确停在 C:\

    两个反直觉点：
    1. `os.startfile` 对**普通目录**是好使的（对照组 `C:\Windows` 命中），偏偏对
       盘符根毫无反应。所以不能想当然地用它兜底。
    2. explorer **不按 `CommandLineToArgvW` 那套反转义**——`"C:\\"` 里的 `\\` 不会
       被还原成一个反斜杠，而是原样当成路径的一部分，于是路径非法、回落到默认
       文件夹。所以这里**绝不能加引号**；盘符根固定是 `X:\` 三个字符、不含空格，
       不加引号是安全的（`_DRIVE_ROOT_RE` 保证了这个形状）。
    """
    if not _DRIVE_ROOT_RE.match(target):
        # 不是盘符根就别走这条特例（UNC 共享根用 os.startfile 实测是好的）
        try:
            os.startfile(target)  # type: ignore[attr-defined]
            return True
        except OSError:
            return False
    try:
        subprocess.Popen(f'"{_explorer_exe()}" {target}',
                         creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        return True
    except OSError:
        return False


def explorer_select_command(target: str) -> str:
    r"""`explorer.exe /select,"路径"`：引号只包路径，绝不包住 `/select,`。

    这一条就是修复本身。原来传的是列表，`list2cmdline` 见参数含空格便整体加引号，
    explorer 的非标准解析器认不出来 → 默默打开默认文件夹（实测是「文档」/「桌面」）。

    **前置条件：target 不能以反斜杠结尾**，也就是不能是根路径。explorer 拿到的就是
    两个引号之间的原文（它不做任何反转义），而 `"C:\"` 这种形状在别的解析器眼里
    是「转义引号 + 引号不闭合」。`open_folder` 已经在调用之前把根路径分流走了；
    Windows 路径不可能含 `"`，所以除此之外没有别的转义问题。
    """
    return f'"{_explorer_exe()}" /select,"{target}"'


def open_folder(path: str) -> bool:
    """在资源管理器中定位文件；文件已不在则退而打开其父目录。

    先起 explorer 而不是先调 shell API，是量出来的：`SHOpenFolderAndSelectItems`
    是同步的，需要新开窗口时实测阻塞 **1,465～1,742 ms**（复用已有窗口 42 ms）；
    而 explorer 在自己进程里干活，`Popen` **30～55 ms** 就返回。health / report
    那几个调用点是直接在 UI 线程上调的，同步版本会变成一次可见卡顿——旧实现用
    Popen，天然异步，所以从没暴露过这个问题，修 bug 不该顺手把它引进来。

    两条路都实测过带空格 / 逗号 / `&` / 中文的路径，结果一致；shell API 留作
    explorer 起不来时的兜底（它不经过任何命令行解析，最不挑路径）。
    """
    if os.path.exists(path):
        target = os.path.normpath(os.path.abspath(path))
        if is_path_root(target):
            # 盘符根 / 共享根没有父目录，`/select` 无从谈起——直接打开它自己。
            # 也顺带保证了传给 explorer_select_command 的路径永不以反斜杠结尾。
            return open_drive_root(target)
        try:
            # 传字符串而不是列表：list2cmdline 的加引号规则正是 bug 本身。
            subprocess.Popen(explorer_select_command(target),
                             creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            return True
        except OSError:
            log.warning("explorer /select failed, falling back to shell API",
                        exc_info=True)
        return _select_via_shell_api(target)
    parent = os.path.dirname(path)
    if os.path.isdir(parent):
        try:
            os.startfile(parent)  # type: ignore[attr-defined]
            return True
        except OSError:
            return False
    return False


def _long_path(path: str) -> str:
    """把 8.3 短名（如 L00807~1 这种用户目录）展开成长路径；PowerPoint 报的 FullName 永远是长路径。

    2026-12-10 绿区实测：用户名 9 个字符时系统 TEMP 是短名形式，同一份文件两边写法不同，
    「打开到当前页」找不到已打开的文档、跳页失败。文件不存在或展开失败时原样返回。"""
    if os.name != "nt" or "~" not in path:
        return path
    try:
        import ctypes

        buf = ctypes.create_unicode_buffer(32768)
        n = ctypes.windll.kernel32.GetLongPathNameW(str(path), buf, len(buf))
        return buf.value if 0 < n < len(buf) else path
    except Exception:  # noqa: BLE001
        return path


def _normalized_path(path: object) -> str:
    try:
        return os.path.normcase(os.path.abspath(os.path.normpath(_long_path(str(path)))))
    except (OSError, TypeError, ValueError):
        return ""


def _com_item(collection, index: int):
    """Read a one-based Office COM collection without depending on one wrapper style."""
    try:
        return collection(index)
    except (TypeError, AttributeError):
        return collection.Item(index)


def _powerpoint_process_running() -> bool | None:
    """Read-only fallback for distinguishing 'not running' from COM audit failure."""
    if os.name != "nt":
        return False
    try:
        # Use the same live-process snapshot as preview. Starting tasklist can
        # itself time out under load and incorrectly block an in-place restore.
        from .renderer import _powerpoint_process_ids

        pids = _powerpoint_process_ids()
        return None if pids is None else bool(pids)
    except Exception:  # noqa: BLE001 missing proof must never authorize overwrite
        log.warning("cannot inspect running PowerPoint processes", exc_info=True)
        return None


def presentation_open_state(path: str) -> bool | None:
    """Return whether ``path`` is open in the existing PowerPoint session.

    ``None`` means PowerPoint appears to be running but its document collection
    cannot be audited.  Destructive callers must treat that state as busy.  The
    helper uses ``GetActiveObject`` only: it never starts PowerPoint, opens a
    presentation, activates a window, or changes the user's selection.
    """
    if os.name != "nt":
        return False
    pythoncom = None
    initialized = False
    target = _normalized_path(path)
    try:
        import pythoncom as _pythoncom  # type: ignore
        import win32com.client  # type: ignore

        pythoncom = _pythoncom
        pythoncom.CoInitialize()
        initialized = True
        try:
            app = win32com.client.GetActiveObject("PowerPoint.Application")
        except Exception:  # noqa: BLE001 no ROT entry is safe only if no process exists
            running = _powerpoint_process_running()
            return False if running is False else None
        try:
            presentations = app.Presentations
            for index in range(1, int(presentations.Count) + 1):
                pres = _com_item(presentations, index)
                if _normalized_path(getattr(pres, "FullName", "")) == target:
                    return True
            return False
        except Exception as exc:  # noqa: BLE001 missing proof must fail closed
            log.warning("cannot audit open PowerPoint presentations: %s", exc)
            return None
    except Exception as exc:  # noqa: BLE001 pywin32/COM unavailable
        running = _powerpoint_process_running()
        if running is not False:
            log.warning("cannot initialize PowerPoint open-file audit: %s", exc)
            return None
        return False
    finally:
        if initialized and pythoncom is not None:
            try:
                pythoncom.CoUninitialize()
            except Exception:  # noqa: BLE001
                pass


#: 本程序刚换完版本会立刻重读一遍（算指纹、更新索引），杀毒软件也会来扫：这种占用几百毫秒
#: 就过去，等一下再问，别急着告诉用户「文件正被占用」。
_BRIEF_LOCK_SEC = 3.0


def free_to_replace(path: str, *, wait_sec: float = 0.0) -> bool:
    """没有任何程序占着这个文件：Office / WPS 打开稿子期间都不放开句柄。

    PowerPoint 冷启动后没登记到 ROT、或只有我们自己的预览实例在跑时，
    ``presentation_open_state`` 只能回答「说不清」；这里直接问系统，不再把用户挡在门外。
    """
    if not os.path.exists(path):
        return True
    if os.name != "nt":
        return True
    deadline = time.monotonic() + wait_sec
    while True:
        try:
            import win32con  # type: ignore
            import win32file  # type: ignore

            handle = win32file.CreateFile(
                path, win32con.GENERIC_READ | win32con.GENERIC_WRITE, 0, None,
                win32con.OPEN_EXISTING, 0, None)
            handle.Close()
            return True
        except Exception:  # noqa: BLE001 打不开就当被占用
            if time.monotonic() >= deadline:
                return False
            time.sleep(0.05)


def document_in_use(path: str) -> bool:
    """覆盖前的最后一问：PowerPoint 开着它，或 WPS 等别的程序占着它。"""
    return bool(presentation_open_state(path)) or not free_to_replace(path, wait_sec=_BRIEF_LOCK_SEC)


def open_document_paths() -> list[str]:
    """用户此刻在 PowerPoint 里开着的稿子（只读查询，没开 PowerPoint 就是空）。"""
    if os.name != "nt":
        return []
    pythoncom = None
    initialized = False
    paths: list[str] = []
    try:
        import pythoncom as _pythoncom  # type: ignore

        pythoncom = _pythoncom
        pythoncom.CoInitialize()
        initialized = True
        for window in _document_windows_via_accessibility(None):
            full = str(window.Presentation.FullName)
            if os.path.isfile(full) and full not in paths:
                paths.append(full)
    except Exception:  # noqa: BLE001 问不到就算了，保存时仍会照常留版
        log.debug("open documents unavailable", exc_info=True)
    finally:
        window = None
        if initialized and pythoncom is not None:
            try:
                pythoncom.CoUninitialize()
            except Exception:  # noqa: BLE001
                pass
    return paths


def release_document(path: str, *, save: bool = False, timeout_sec: float = 8.0) -> dict:
    """为「换成历史版本」关掉用户正开着的这一份，记下正看到第几页。

    返回 ``state``：not_open 没开着 / closed 已关掉 / unsaved 有没保存的改动（什么都没动）/
    busy 关不掉（WPS、放映中、有对话框、只读且改过）。只碰这一份稿子，绝不退出 PowerPoint。
    """
    result = {"state": "not_open", "page": 1}
    if os.name != "nt" or not os.path.exists(path):
        return result
    target = _normalized_path(path)
    pythoncom = None
    initialized = False
    pres = window = app = None
    try:
        import pythoncom as _pythoncom  # type: ignore
        import win32com.client  # type: ignore

        pythoncom = _pythoncom
        pythoncom.CoInitialize()
        initialized = True
        for window in _document_windows_via_accessibility(target):
            pres = window.Presentation
            break
        if pres is None:
            try:
                app = win32com.client.GetActiveObject("PowerPoint.Application")
                presentations = app.Presentations
                for index in range(1, int(presentations.Count) + 1):
                    candidate = _com_item(presentations, index)
                    if _normalized_path(getattr(candidate, "FullName", "")) == target:
                        pres = candidate
                        window = _com_item(pres.Windows, 1) if int(pres.Windows.Count) else None
                        break
            except Exception:  # noqa: BLE001 没有登记的 PowerPoint
                log.debug("no registered PowerPoint to release", exc_info=True)
        if pres is None:
            result["state"] = (
                "not_open" if free_to_replace(path, wait_sec=_BRIEF_LOCK_SEC) else "busy")
            return result
        try:
            result["page"] = int(window.View.Slide.SlideIndex)
        except Exception:  # noqa: BLE001 母版 / 浏览视图没有当前页
            pass
        if not bool(pres.Saved):
            if bool(pres.ReadOnly):
                result["state"] = "busy"
                return result
            if not save:
                result["state"] = "unsaved"
                return result
            pres.Save()
            if not bool(pres.Saved) or _normalized_path(pres.FullName) != target:
                result["state"] = "busy"      # 插件或对话框把保存拦下了：不关，改动还在窗口里
                return result
        pres.Close()
        pres = window = app = None
        deadline = time.monotonic() + max(0.0, timeout_sec)
        while not free_to_replace(path):
            if time.monotonic() >= deadline:
                result["state"] = "busy"
                return result
            time.sleep(0.1)
        result["state"] = "closed"
        return result
    except Exception as exc:  # noqa: BLE001 有对话框 / 正在放映时 COM 会拒绝
        log.warning("cannot release open presentation: %s", exc)
        result["state"] = "busy"
        return result
    finally:
        pres = window = app = None
        if initialized and pythoncom is not None:
            try:
                pythoncom.CoUninitialize()
            except Exception:  # noqa: BLE001
                pass


def _document_windows_via_accessibility(target: str | None):
    """逐个给出匹配 target 的 DocumentWindow（target=None 时给出全部）。"""
    for _frame, window in _document_windows_with_frame(target):
        yield window


def _document_windows_with_frame(target: str | None):
    """不经 ROT，从「可见的」PowerPoint 文档窗口直接取 DocumentWindow 对象。

    Office 冷启动后要等主窗口失去一次焦点才登记到 ROT（微软 KB238610），所以由我们
    刚用系统方式打开的 PowerPoint，GetActiveObject 一直取不到，跳页永远失败（2026-12-10
    田哥实测：没开任何 PPT 时点「打开到当前页」只打开不跳页）。这里按窗口类名找
    PPTFrameClass → mdiClass，用 AccessibleObjectFromWindow(OBJID_NATIVEOM) 拿对象模型。
    只看可见窗口：预览用的无窗口自动化实例不会被碰到。
    """
    import ctypes
    import uuid
    from ctypes import wintypes

    import pythoncom  # type: ignore
    import win32com.client  # type: ignore
    import win32gui  # type: ignore

    class _GUID(ctypes.Structure):
        _fields_ = [("Data1", ctypes.c_ulong), ("Data2", ctypes.c_ushort),
                    ("Data3", ctypes.c_ushort), ("Data4", ctypes.c_ubyte * 8)]

    u = uuid.UUID("{00020400-0000-0000-C000-000000000046}")   # IID_IDispatch
    iid = _GUID(u.time_low, u.time_mid, u.time_hi_version)
    for i, b in enumerate(u.bytes[8:]):
        iid.Data4[i] = b
    oleacc = ctypes.WinDLL("oleacc")
    frames: list[int] = []

    def _top(hwnd, _extra):
        try:
            if win32gui.IsWindowVisible(hwnd) and win32gui.GetClassName(hwnd) == "PPTFrameClass":
                frames.append(hwnd)
        except Exception:  # noqa: BLE001
            pass

    win32gui.EnumWindows(_top, None)
    for frame in frames:
        children: list[int] = []

        def _child(hwnd, _extra):
            try:
                if win32gui.GetClassName(hwnd) == "mdiClass":
                    children.append(hwnd)
            except Exception:  # noqa: BLE001
                pass

        try:
            win32gui.EnumChildWindows(frame, _child, None)
        except Exception:  # noqa: BLE001
            continue
        for hwnd in children:
            ptr = ctypes.c_void_p()
            hr = oleacc.AccessibleObjectFromWindow(wintypes.HWND(hwnd), ctypes.c_long(-16),
                                                   ctypes.byref(iid), ctypes.byref(ptr))
            if hr != 0 or not ptr.value:
                continue
            try:
                # ObjectFromAddress 会自己 AddRef；AccessibleObjectFromWindow 交来的那一份引用
                # 必须立刻还掉，否则用户关掉 PowerPoint 后进程因外部引用不退（评审 r2）
                obj = pythoncom.ObjectFromAddress(ptr.value, pythoncom.IID_IDispatch)
            except Exception:  # noqa: BLE001
                obj = None
            finally:
                _release_raw_com_pointer(ptr.value)
            if obj is None:
                continue
            try:
                window = win32com.client.Dispatch(obj)
                if target is None or _normalized_path(window.Presentation.FullName) == target:
                    yield frame, window
            except Exception:  # noqa: BLE001 窗口还没就绪或不是文档窗口
                continue
            finally:
                obj = window = None


def _release_raw_com_pointer(address: int) -> None:
    """对裸 COM 接口指针调一次 IUnknown::Release（vtable 第 3 项）。"""
    import ctypes

    try:
        vtbl = ctypes.cast(address, ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p))).contents
        release = ctypes.WINFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p)(vtbl[2])
        release(address)
    except Exception:  # noqa: BLE001
        pass


def _any_powerpoint_process() -> bool:
    """本机是否有 POWERPNT 进程（含无窗口的）；查不到进程表时按「有」处理，宁可多等。"""
    try:
        from .renderer import _process_snapshot

        rows = _process_snapshot()
    except Exception:  # noqa: BLE001
        return True
    if rows is None:
        return True
    return any(name.lower() == "powerpnt.exe" for _pid, _parent, name in rows)


def _goto_already_open_presentation(
    path: str,
    page_no: int,
    *,
    timeout_sec: float = _OPEN_ATTACH_TIMEOUT_SEC,
) -> bool:
    """Best-effort navigation in a document already opened by Windows.

    Attaches via the visible document window (AccessibleObjectFromWindow) or
    ``GetActiveObject`` only.  It must never call
    ``Dispatch*`` or ``Presentations.Open``: doing so can expose the hidden,
    low-DPI preview automation session as the user's normal PowerPoint window.
    """
    pythoncom = None
    initialized = False
    target = _normalized_path(path)
    started = time.monotonic()
    deadline = started + max(0.0, float(timeout_sec))
    try:
        import pythoncom as _pythoncom  # type: ignore
        import win32com.client  # type: ignore

        pythoncom = _pythoncom
        pythoncom.CoInitialize()
        initialized = True
        while True:
            try:
                for window in _document_windows_via_accessibility(target):
                    if not 1 <= int(page_no) <= int(window.Presentation.Slides.Count):
                        return False
                    window.Activate()
                    window.View.GotoSlide(int(page_no))
                    return True
            except Exception as exc:  # noqa: BLE001 窗口可能还在加载
                log.debug("window-based PowerPoint navigation not ready: %s", exc)
            try:
                app = win32com.client.GetActiveObject("PowerPoint.Application")
                presentations = app.Presentations
                count = int(presentations.Count)
                for index in range(1, count + 1):
                    pres = _com_item(presentations, index)
                    if _normalized_path(getattr(pres, "FullName", "")) != target:
                        continue
                    if not 1 <= int(page_no) <= int(pres.Slides.Count):
                        return False
                    windows = pres.Windows
                    if int(windows.Count) < 1:
                        return False
                    window = _com_item(windows, 1)
                    window.Activate()
                    window.View.GotoSlide(int(page_no))
                    return True
            except Exception as exc:  # noqa: BLE001 document may still be loading
                log.debug("attach-only PowerPoint navigation not ready: %s", exc)
            if time.monotonic() >= deadline:
                return False
            if time.monotonic() >= started + _OPEN_NO_POWERPOINT_GIVEUP_SEC and not _any_powerpoint_process():
                # 系统把 .pptx 交给了 WPS 等别的程序：没有 POWERPNT 就别空等满 20 秒（评审 r2 P2-2）
                return False
            time.sleep(_OPEN_ATTACH_POLL_SEC)
    except Exception as exc:  # noqa: BLE001 COM is optional; shell open already succeeded
        log.debug("attach-only PowerPoint navigation unavailable: %s", exc)
        return False
    finally:
        if initialized and pythoncom is not None:
            try:
                pythoncom.CoUninitialize()
            except Exception:  # noqa: BLE001
                pass


def open_at_page(path: str, page_no: int) -> tuple[bool, bool]:
    """由 Windows 正常打开文件，再只读附着并尝试跳到 ``page_no``。

    返回 (是否已打开, 是否成功跳页)。COM 只负责导航已打开的文档，绝不
    负责启动 PowerPoint 或打开原文件，避免复用预览自动化会话污染显示质量。
    """
    if not os.path.exists(path):
        return (False, False)
    if os.path.splitext(path)[1].lower() not in PPT_EXTS:
        return (open_file(path), False)
    opened = open_file(path)
    if not opened:
        return (False, False)
    return (True, _goto_already_open_presentation(path, page_no))
