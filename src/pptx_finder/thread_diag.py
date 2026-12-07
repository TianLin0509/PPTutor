"""线程命名与按需内存诊断。

- ``set_current_thread_name``：给当前线程打上 OS 原生名字（Windows 用
  ``SetThreadDescription``），任务管理器 / Process Explorer / 调试器里能直接看到
  是哪条后台线程在吃 CPU。失败静默忽略。
- ``collect_memory_diagnostics`` / ``format_memory_diagnostics``：只在被调用的那一刻
  读取进程内存计数与对象统计，平时零常驻开销。内存分配栈只有在启动早期按环境变量
  ``PPTX_FINDER_TRACEMALLOC=1`` 开了 tracemalloc 时才输出（默认绝不开启，
  它会让分配开销与内存占用明显上升）。
"""
from __future__ import annotations

import gc
import os
import sys
import threading
from collections import Counter

TRACEMALLOC_ENV = "PPTX_FINDER_TRACEMALLOC"
_MB = 1024.0 * 1024.0
_TEXT_LIMIT = 12 * 1024 - 1


def set_current_thread_name(name: str) -> None:
    """给当前线程设置 Python 名与 Windows 原生线程描述（异常一律忽略）。"""
    name = str(name or "")[:96]
    if not name:
        return
    try:
        threading.current_thread().name = name
    except Exception:  # noqa: BLE001
        pass
    if sys.platform != "win32":
        return
    try:
        import ctypes
        from ctypes import wintypes

        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        setter = getattr(kernel32, "SetThreadDescription", None)
        if setter is None:  # Windows 10 1607 以前没有这个 API
            return
        setter.argtypes = (wintypes.HANDLE, wintypes.LPCWSTR)
        setter.restype = ctypes.c_long
        getter = kernel32.GetCurrentThread
        getter.restype = wintypes.HANDLE
        setter(getter(), name)
    except Exception:  # noqa: BLE001
        pass


def get_native_thread_name() -> str | None:
    """读回当前线程的 Windows 原生描述（测试与诊断用；非 Windows 返回 None）。"""
    if sys.platform != "win32":
        return None
    try:
        import ctypes
        from ctypes import wintypes

        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        getter_desc = getattr(kernel32, "GetThreadDescription", None)
        if getter_desc is None:
            return None
        getter_desc.argtypes = (wintypes.HANDLE, ctypes.POINTER(wintypes.LPWSTR))
        getter_desc.restype = ctypes.c_long
        cur = kernel32.GetCurrentThread
        cur.restype = wintypes.HANDLE
        buf = wintypes.LPWSTR()
        if getter_desc(cur(), ctypes.byref(buf)) < 0:
            return None
        try:
            return buf.value
        finally:
            kernel32.LocalFree.argtypes = (ctypes.c_void_p,)
            kernel32.LocalFree(ctypes.cast(buf, ctypes.c_void_p))
    except Exception:  # noqa: BLE001
        return None


def maybe_start_tracemalloc() -> bool:
    """启动早期调用：环境变量显式开启时才启动 tracemalloc（保留 10 层栈）。"""
    if os.environ.get(TRACEMALLOC_ENV, "").strip() != "1":
        return False
    try:
        import tracemalloc

        if not tracemalloc.is_tracing():
            tracemalloc.start(10)
        return True
    except Exception:  # noqa: BLE001
        return False


def _process_memory() -> dict:
    if sys.platform != "win32":
        return {}
    try:
        import ctypes
        from ctypes import wintypes

        class PROCESS_MEMORY_COUNTERS_EX(ctypes.Structure):  # noqa: N801
            _fields_ = [
                ("cb", wintypes.DWORD),
                ("PageFaultCount", wintypes.DWORD),
                ("PeakWorkingSetSize", ctypes.c_size_t),
                ("WorkingSetSize", ctypes.c_size_t),
                ("QuotaPeakPagedPoolUsage", ctypes.c_size_t),
                ("QuotaPagedPoolUsage", ctypes.c_size_t),
                ("QuotaPeakNonPagedPoolUsage", ctypes.c_size_t),
                ("QuotaNonPagedPoolUsage", ctypes.c_size_t),
                ("PagefileUsage", ctypes.c_size_t),
                ("PeakPagefileUsage", ctypes.c_size_t),
                ("PrivateUsage", ctypes.c_size_t),
            ]

        counters = PROCESS_MEMORY_COUNTERS_EX()
        counters.cb = ctypes.sizeof(counters)
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        kernel32.GetCurrentProcess.restype = wintypes.HANDLE
        fn = getattr(kernel32, "K32GetProcessMemoryInfo", None)
        if fn is None:
            fn = ctypes.WinDLL("psapi", use_last_error=True).GetProcessMemoryInfo
        fn.argtypes = (wintypes.HANDLE, ctypes.c_void_p, wintypes.DWORD)
        fn.restype = wintypes.BOOL
        if not fn(kernel32.GetCurrentProcess(), ctypes.byref(counters), counters.cb):
            return {}
        return {
            "working_set_mb": round(counters.WorkingSetSize / _MB, 1),
            "peak_working_set_mb": round(counters.PeakWorkingSetSize / _MB, 1),
            "private_bytes_mb": round(counters.PrivateUsage / _MB, 1),
        }
    except Exception:  # noqa: BLE001
        return {}


def _top_object_types(limit: int = 8) -> list[tuple[str, int]]:
    try:
        counts = Counter(type(o).__name__ for o in gc.get_objects())
        return counts.most_common(limit)
    except Exception:  # noqa: BLE001
        return []


def _tracemalloc_top(limit: int = 15) -> list[str]:
    try:
        import tracemalloc

        if not tracemalloc.is_tracing():
            return []
        stats = tracemalloc.take_snapshot().statistics("traceback")[:limit]
        lines = []
        for stat in stats:
            frame = stat.traceback[0] if len(stat.traceback) else None
            where = f"{os.path.basename(frame.filename)}:{frame.lineno}" if frame else "?"
            lines.append(f"{stat.size / 1024:.0f} KB x{stat.count} @ {where}")
        return lines
    except Exception:  # noqa: BLE001
        return []


def collect_memory_diagnostics(*, include_objects: bool = True) -> dict:
    """调用这一刻读一次：进程内存、线程、GC 代计数、对象类型 Top 8、分配栈 Top 15。"""
    data: dict = dict(_process_memory())
    data["threads"] = threading.active_count()
    data["thread_names"] = sorted(t.name for t in threading.enumerate())[:32]
    data["gc_count"] = tuple(gc.get_count())
    data["top_objects"] = _top_object_types(8) if include_objects else []
    data["tracemalloc"] = _tracemalloc_top(15)
    return data


def format_memory_diagnostics(data: dict | None = None) -> str:
    """一行紧凑摘要（+ 可选分配栈），整体严格控制在 12 KB 以内。"""
    if data is None:
        data = collect_memory_diagnostics()
    parts = []
    if "working_set_mb" in data:
        parts.append(
            f"ws={data['working_set_mb']}MB peak={data.get('peak_working_set_mb')}MB "
            f"private={data.get('private_bytes_mb')}MB"
        )
    parts.append(f"threads={data.get('threads')}")
    parts.append(f"gc={','.join(str(x) for x in data.get('gc_count') or ())}")
    top = data.get("top_objects") or []
    if top:
        parts.append("objs=" + ",".join(f"{name}:{n}" for name, n in top))
    text = "memory: " + " ".join(parts)
    names = data.get("thread_names") or []
    if names:
        text += "\nthread_names: " + ", ".join(names)
    tm = data.get("tracemalloc") or []
    if tm:
        text += "\ntracemalloc_top:\n  " + "\n  ".join(tm)
    if len(text.encode("utf-8")) > _TEXT_LIMIT:
        text = text.encode("utf-8")[:_TEXT_LIMIT].decode("utf-8", "ignore")
    return text
