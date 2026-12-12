"""应用入口：托盘常驻 + 全局热键唤起 + 主窗口。

形态：QSystemTrayIcon 常驻；关闭主窗 = 最小化到托盘；托盘菜单「退出」才真正退出。
全局热键：Alt+F（可在 config 改）。注册失败不致命，仅记录。
"""
from __future__ import annotations

import ctypes
import logging
import multiprocessing
import os
import queue
import sys
import threading
import time

from PySide6.QtCore import QAbstractNativeEventFilter, Qt, QUrl
from PySide6.QtGui import QAction, QColor, QDesktopServices, QFont, QIcon, QPainter, QPixmap
from PySide6.QtNetwork import QLocalServer, QLocalSocket
from PySide6.QtWidgets import QApplication, QDialog, QDialogButtonBox, QLabel, QMenu, QMessageBox, QSystemTrayIcon, QVBoxLayout
try:
    from shiboken6 import isValid as _qt_is_valid
except Exception:  # noqa: BLE001
    def _qt_is_valid(_obj) -> bool:
        return True

from .config import (
    enabled_index_exts,
    ext_path,
    get_autostart,
    get_document_search_enabled,
    get_hotkey,
    get_smart_grouping_enabled,
    get_version_management_enabled,
    set_completed_index_feature_signature,
    set_version_management_enabled,
)
from .ui.main_window import MainWindow
from .ui.version_bridge import VersionBridge
from .versioning import autostart
from .versioning.manager import VersionManager
from .versioning.vault import VaultCapacityError
from .versioning.watcher import VaultWatcher, default_watch_paths

WM_HOTKEY = 0x0312
_MODS = {"CTRL": 0x0002, "CONTROL": 0x0002, "ALT": 0x0001, "SHIFT": 0x0004, "WIN": 0x0008}
HOTKEY_ID = 1


def _autostart_sync_allowed() -> bool:
    """隔离数据目录 = 测试 / 验收 / 体验副本在跑。开机自启是整台机器只有一份的快捷方式，
    这类实例改写它会让用户的开机自启指向一个临时目录里的 exe（2026-10-13 实测踩到）。"""
    return not os.environ.get("PPTX_FINDER_DATA_DIR", "").strip()


def _sync_autostart_preference() -> bool:
    if not _autostart_sync_allowed():
        logging.getLogger(__name__).info("isolated data dir: leave the Startup shortcut alone")
        return False
    desired = get_autostart()
    try:
        # A versioned green-install folder moves on every release.  Merely
        # checking whether the Startup shortcut exists leaves it pointing at
        # a deleted old executable after upgrades.  Rewriting an enabled link
        # is cheap and makes the configured target self-healing.
        if desired:
            return autostart.set_enabled(True)
        # Remove the link by filename even when its target points at a stale
        # versioned install directory. ``is_enabled`` intentionally reports
        # target mismatches as false, which is not the same as "no link".
        return autostart.set_enabled(False)
    except Exception:  # noqa: BLE001
        logging.getLogger(__name__).warning("failed to sync autostart preference", exc_info=True)
        return False


def _start_autostart_sync() -> threading.Thread:
    """Repair the Startup shortcut without delaying the first visible frame."""

    def run() -> None:
        pythoncom = None
        initialized = False
        try:
            import pythoncom as _pythoncom  # type: ignore

            pythoncom = _pythoncom
            pythoncom.CoInitialize()
            initialized = True
        except Exception:  # noqa: BLE001 WScript may still work without pywin32 COM init
            pass
        try:
            _sync_autostart_preference()
        finally:
            if initialized and pythoncom is not None:
                try:
                    pythoncom.CoUninitialize()
                except Exception:  # noqa: BLE001
                    pass

    thread = threading.Thread(
        target=run,
        name="PPTDoctorAutostartSync",
        daemon=True,
    )
    thread.start()
    return thread


def _parse_hotkey(spec: str) -> tuple[int, int | None]:
    mods, vk = 0, None
    for part in spec.upper().split("+"):
        part = part.strip()
        if part in _MODS:
            mods |= _MODS[part]
        elif len(part) == 1:
            vk = ord(part)
    return mods, vk


#: 启动暂存清扫延后多久（秒）：避开首屏、索引检查、监听启动同时抢盘
_STARTUP_SWEEP_DELAY_SEC = 8.0


def _make_icon() -> QIcon:
    from .config import resource_path
    for logo in (
        resource_path("assets", "app.ico"),
        resource_path("assets", "logo.png"),
    ):
        if not logo.exists():
            continue
        ic = QIcon(str(logo))
        if not ic.isNull():
            return ic
    # 回退：资源缺失时画一个蓝底 P
    pm = QPixmap(64, 64)
    pm.fill(Qt.transparent)
    painter = QPainter(pm)
    painter.setRenderHint(QPainter.Antialiasing)
    painter.setBrush(QColor("#0A84FF"))
    painter.setPen(Qt.NoPen)
    painter.drawRoundedRect(4, 4, 56, 56, 14, 14)
    painter.setPen(QColor("white"))
    painter.setFont(QFont("Arial", 30, QFont.Bold))
    painter.drawText(pm.rect(), Qt.AlignCenter, "P")
    painter.end()
    return QIcon(pm)


def _connect_tray_quit(app, win, tray, action) -> None:
    # All real exits use MainWindow's storage-transaction completion barrier.
    # Keep the tray available while an asynchronous quit is pending.
    action.triggered.connect(win.force_quit)
    app.aboutToQuit.connect(tray.hide)


def _open_version_window(owner, version_mgr, *, window_cls=None):
    windows = getattr(owner, "_version_windows", None)
    if windows is None:
        windows = []
        owner._version_windows = windows

    for window in list(windows):
        try:
            if not _qt_is_valid(window) or getattr(window, "_closing", False) or not window.isVisible():
                windows.remove(window)
                continue
            window.raise_()
            window.activateWindow()
            return window
        except RuntimeError:
            if window in windows:
                windows.remove(window)

    if window_cls is None:
        prompt = getattr(owner, '_prompt_version_storage', None)
        if callable(prompt):
            prompt()
        from .ui.version_window import VersionWindow
        window_cls = VersionWindow
    window = window_cls(version_mgr)
    try:
        window._closing_owner = owner
    except Exception:  # noqa: BLE001
        pass
    bg_tasks = getattr(owner, "_bg_tasks", None)
    if isinstance(bg_tasks, list):
        try:
            window._parent_bg_tasks = bg_tasks
        except Exception:  # noqa: BLE001
            pass
    windows.append(window)
    try:
        window.destroyed.connect(
            lambda _=None, w=window: windows.remove(w) if w in windows else None)
    except AttributeError:
        pass
    window.show()
    window.raise_()
    window.activateWindow()
    return window


def _open_imgtext_window(owner, *, window_cls=None):
    """图片转可编辑文字：一次只留一个窗口，重复点击就把已开的那个带到前台。"""
    existing = getattr(owner, "_imgtext_window", None)
    if existing is not None:
        try:
            if _qt_is_valid(existing) and existing.isVisible():
                existing.raise_()
                existing.activateWindow()
                return existing
        except RuntimeError:
            pass
    if window_cls is None:
        from .ui.imgtext_window import ImgTextWindow
        window_cls = ImgTextWindow
    window = window_cls(getattr(owner, "_tok", {}), owner)
    owner._imgtext_window = window
    try:
        window.destroyed.connect(
            lambda _=None: setattr(owner, "_imgtext_window", None))
    except AttributeError:
        pass
    window.show()
    window.raise_()
    window.activateWindow()
    return window


def _open_material_window(owner):
    existing = getattr(owner, "_material_window", None)
    if existing is not None and _qt_is_valid(existing):
        existing.show()
        existing.raise_()
        existing.activateWindow()
        return existing
    from .ui.material_window import MaterialWindow
    window = MaterialWindow(getattr(owner, "_tok", {}), owner)
    owner._material_window = window
    window.show()
    window.raise_()
    window.activateWindow()
    return window


def _open_settings_dialog(owner, version_mgr, *, dialog_cls=None):
    if dialog_cls is None:
        from .ui.settings_dialog import SettingsDialog
        dialog_cls = SettingsDialog
    kwargs = {"on_rescan": getattr(owner, "_request_full_rescan", None)}
    feature_cb = getattr(owner, "_feature_change_cb", None)
    if callable(feature_cb):
        kwargs["on_feature_change"] = feature_cb
    dialog = dialog_cls(version_mgr, owner, **kwargs)
    owner._settings_dialog = dialog
    try:
        return dialog.exec()
    finally:
        if getattr(owner, "_settings_dialog", None) is dialog:
            owner._settings_dialog = None


class _LazyVersionManager:
    """Do not even open/migrate versions.db for the 90% basic-mode path."""

    def __init__(self, factory) -> None:
        self._factory = factory
        self._instance = None
        self._lock = threading.Lock()

    def _get(self):
        instance = self._instance
        if instance is not None:
            return instance
        with self._lock:
            if self._instance is None:
                self._instance = self._factory()
            return self._instance

    def is_initialized(self) -> bool:
        return self._instance is not None

    def supports(self, name: str) -> bool:
        """Advertise capabilities without constructing the heavy backend."""
        return not str(name).startswith("_") and callable(
            getattr(VersionManager, str(name), None)
        )

    def stop(self) -> None:
        # Shutdown must not turn an unused optional feature into startup work.
        instance = self._instance
        if instance is not None:
            instance.stop()

    def __getattr__(self, name: str):
        if name.startswith("_"):
            raise AttributeError(name)
        return getattr(self._get(), name)


class _FeatureRuntime:
    """Own the one filesystem watcher and serialize version-service transitions.

    Search freshness must not depend on version management. The shared watcher
    always sends enabled file types to the live indexer; only the PPT snapshot
    branch is switched on for advanced users.
    """

    _STOP = object()
    _NAMES_BATCH_SEC = 0.3
    #: 一批里最多攒这么多条不同路径；再多说明在解压大包/装软件，交给全量校准
    _NAMES_PENDING_MAX = 50_000

    def __init__(self, win, manager, bridge) -> None:
        self._win = win
        self._manager = manager
        self._bridge = bridge
        self.version_enabled = get_version_management_enabled()
        self.document_enabled = get_document_search_enabled()
        self.smart_grouping_enabled = get_smart_grouping_enabled()
        self._watcher = None
        self._names_lock = threading.Lock()
        # 按 normcase(路径) 去重、有界：同一文件反复保存只投递一次，churn 时内存不会无界涨
        self._names_pending: dict[str, str] = {}
        # 同一批里被删的路径。一个路径只在两个集合之一，取最后一次事件：
        # PowerPoint 安全保存是「删旧 → 新文件改名就位」，绝不能被一个更早的删除撤掉。
        self._names_deleted: dict[str, str] = {}
        self._names_overflowed = False
        self._names_event = threading.Event()
        self._names_thread: threading.Thread | None = None
        self._feed_conn_lock = threading.Lock()
        self._feed_conn = None
        self._transition_q: queue.Queue = queue.Queue()
        self._transition_thread = threading.Thread(
            target=self._version_transition_loop,
            name="PPTDoctorFeatureRuntime",
            daemon=True,
        )
        self._lifecycle_lock = threading.Lock()
        self._stop_requested = threading.Event()
        self._started = False
        self._watcher_error = ""
        self._version_error = ""
        self._version_running = False
        self._capacity_notice = ''

    def allowed_exts(self) -> tuple[str, ...]:
        return enabled_index_exts(self.document_enabled)

    def start(self) -> None:
        with self._lifecycle_lock:
            if self._started or self._stop_requested.is_set():
                return
            self._started = True
            self._transition_thread.start()
        try:
            roots_provider = getattr(self._win, "index_roots", None)
            watch_roots = (
                list(roots_provider())
                if callable(roots_provider) else default_watch_paths()
            )
            watcher = VaultWatcher(
                watch_roots,
                self._on_ppt_saved,
                self._on_moved,
                self._on_content_saved,
                self._on_removed,
                allowed_exts=self.allowed_exts,
                on_other_dir_changed=self._on_other_dir_changed,
                on_name_changed=self._on_name_changed,
                on_name_deleted=self._on_name_deleted,
                known_rows=self._known_rows,
                on_gap=self._on_journal_gap,
            )
            watcher.start()
        except Exception as exc:  # noqa: BLE001 optional live freshness must not crash app
            self._watcher_error = f"{type(exc).__name__}: {exc}"
            logging.getLogger(__name__).error(
                "filesystem watcher failed to start: %s", exc, exc_info=True,
            )
            self._report_runtime_error(
                "实时监听启动失败；搜索仍可用，稍后会靠后台扫描补齐"
            )
            if self.version_enabled and not self._stop_requested.is_set():
                # Reconcile can still protect already-known PPTs even when the
                # low-latency watcher is unavailable.
                self._transition_q.put(True)
            return
        with self._lifecycle_lock:
            stop_late_start = self._stop_requested.is_set()
            if not stop_late_start:
                self._watcher = watcher
        if stop_late_start:
            # start() runs off the GUI thread. A fast user exit can arrive while
            # watchdog is still constructing; never let that late winner leak.
            watcher.stop()
            return
        if self.version_enabled and not self._stop_requested.is_set():
            self._transition_q.put(True)

    def diagnostic_lines(self) -> list[str]:
        with self._lifecycle_lock:
            watcher_alive = self._watcher is not None
            started = self._started
        return [
            "feature_runtime: "
            f"started={started} stopping={self._stop_requested.is_set()} "
            f"watcher_alive={watcher_alive} "
            f"version={self.version_enabled} documents={self.document_enabled} "
            f"smart_grouping={self.smart_grouping_enabled} "
            f"version_running={self._version_running} "
            f"watcher_error={self._watcher_error or '-'} "
            f"version_error={self._version_error or '-'}"
        ]

    def _report_runtime_error(self, message: str) -> None:
        emit = getattr(self._bridge, "emit_runtime_error", None)
        if callable(emit):
            emit(message)

    def _on_ppt_saved(self, path: str) -> None:
        if not self.version_enabled:
            self._bridge.emit_content_changed(path)
            return
        try:
            version_id = self._manager.snapshot_now(path)
        except VaultCapacityError as exc:
            message = str(exc)
            if message != self._capacity_notice:
                self._capacity_notice = message
                self._version_error = message
                self._report_runtime_error(message)
            self._bridge.emit_content_changed(path)
            return  # Capacity is not a transient save race: do not retry four times.
        except Exception:  # noqa: BLE001 watcher owns the bounded retry policy
            logging.getLogger(__name__).warning("version snapshot failed", exc_info=True)
            # Search freshness is independent from version retention, so still
            # enqueue a live re-index.  Re-raise afterwards: ``VaultWatcher``
            # interprets callback failure as a transient save race and retries
            # at 0.75/2/5 seconds.  Swallowing this exception silently lost the
            # historical version while making the watcher believe it succeeded.
            self._bridge.emit_content_changed(path)
            raise
        # A failed snapshot must never make the searchable index stale.
        if version_id and self._capacity_notice:
            self._capacity_notice = ''
            self._version_error = ''
        if not version_id:
            self._bridge.emit_content_changed(path)

    def _on_content_saved(self, path: str) -> None:
        self._bridge.emit_content_changed(path)

    def _known_rows(self, directory: str, recursive: bool):
        """流水账线程专用的只读查询；连接按需建、线程内复用。"""
        from . import db, indexer
        from .config import db_path

        with self._feed_conn_lock:
            if self._stop_requested.is_set():
                return []
            if self._feed_conn is None:
                self._feed_conn = db.connect_readonly(db_path())
            return indexer.known_rows_under(self._feed_conn, directory, recursive=recursive)

    def _on_journal_gap(self, root: str, reason: str) -> None:
        emit = getattr(self._bridge, "emit_journal_gap", None)
        if callable(emit):
            emit(root, reason)

    def wake_change_feed(self) -> None:
        with self._lifecycle_lock:
            watcher = self._watcher
        if watcher is not None and hasattr(watcher, "wake"):
            watcher.wake()

    def watcher_status(self) -> list[dict]:
        with self._lifecycle_lock:
            watcher = self._watcher
        return watcher.status() if watcher is not None and hasattr(watcher, "status") else []

    def _on_other_dir_changed(self, directory: str) -> None:
        """非内容扩展名的文件变动：只上报目录，由主窗按目录批量对账盘点行。

        必须廉价——churn 目录一分钟能来几千次。这里只做一次信号发射，
        合并与节流全在主窗侧（见 MainWindow._note_inventory_dir_dirty）。
        """
        emit = getattr(self._bridge, "emit_inventory_dir_changed", None)
        if callable(emit):
            emit(directory)

    def _on_name_changed(self, path: str) -> None:
        """流水账线程逐条报上来的路径：攒成一批再投递主线程，churn 时不刷爆信号队列。"""
        overflow_now = False
        with self._names_lock:
            if self._stop_requested.is_set():
                return
            key = os.path.normcase(path)
            self._names_deleted.pop(key, None)
            if key in self._names_pending or len(self._names_pending) < self._NAMES_PENDING_MAX:
                self._names_pending[key] = path   # 保留最新的原路径写法
            elif not self._names_overflowed:
                self._names_overflowed = True     # 超限：丢弃新条目，本批只报一次断档
                overflow_now = True
            if self._names_thread is None:
                self._names_thread = threading.Thread(
                    target=self._names_loop, name="PptDoctor-NamesBatch", daemon=True)
                self._names_thread.start()
            self._names_event.set()
        if overflow_now:
            # 主窗按「断档」处理：补一次低开销对账，并留标记让冷却期满后补跑全量校准
            self._on_journal_gap("", "names_pending_overflow")

    def _on_name_deleted(self, path: str) -> None:
        """流水账线程报上来的删除：与新增同批投递，同一路径以最后一次事件为准。"""
        with self._names_lock:
            if self._stop_requested.is_set():
                return
            key = os.path.normcase(path)
            if key in self._names_pending:
                # 同一批里已经报过「改过」：以改过为准（落盘时会重新 stat，真删了自然撤下）。
                # 流水账按文件编号首次出现的顺序派发，不是按发生时间：Office 安全保存里
                # 「新文件改名就位」常排在「旧备份删除（缓存里还记着原路径）」前面（评审 P1）
                return
            if key in self._names_deleted or len(self._names_deleted) < self._NAMES_PENDING_MAX:
                self._names_deleted[key] = path   # 超限就丢：热层落盘与目录对账照样会撤下
            if self._names_thread is None:
                self._names_thread = threading.Thread(
                    target=self._names_loop, name="PptDoctor-NamesBatch", daemon=True)
                self._names_thread.start()
            self._names_event.set()

    def _names_loop(self) -> None:
        # 单一常驻批处理线程：Event 唤醒 + 可中断等待，不为每批新建 Timer 线程
        from .thread_diag import set_current_thread_name
        set_current_thread_name("PptDoctor-NamesBatch")
        while not self._stop_requested.is_set():
            self._names_event.wait()
            self._names_event.clear()
            if self._stop_requested.wait(self._NAMES_BATCH_SEC):
                return
            self._flush_names()

    def _flush_names(self) -> None:
        with self._names_lock:
            pending, self._names_pending = self._names_pending, {}
            deleted, self._names_deleted = self._names_deleted, {}
            self._names_overflowed = False
            self._names_event.clear()
        if self._stop_requested.is_set():
            return
        batch = list(pending.values())
        emit = getattr(self._bridge, "emit_names_changed", None)
        if batch and callable(emit):
            emit(batch)
        # 发出前在本（批处理）线程核实一次：路径上现在有文件的（改名替换、删后重建）
        # 绝不当删除处理，交给普通「改过」通道
        gone, back = [], []
        for path in deleted.values():
            try:
                (back if os.path.lexists(ext_path(path)) else gone).append(path)
            except (OSError, ValueError):
                back.append(path)
        if back and callable(emit):
            emit(back)
        emit_gone = getattr(self._bridge, "emit_names_deleted", None)
        if gone and callable(emit_gone):
            emit_gone(gone)

    def _on_moved(self, old_path: str, new_path: str) -> None:
        if self.version_enabled:
            try:
                self._manager.move_path(old_path, new_path)
            except Exception:  # noqa: BLE001
                logging.getLogger(__name__).warning("version identity move failed", exc_info=True)

    def _on_removed(self, path: str) -> None:
        if self.version_enabled:
            try:
                self._manager.mark_deleted(path)
            except Exception:  # noqa: BLE001
                logging.getLogger(__name__).warning("version delete marker failed", exc_info=True)

    def set_version_enabled(self, enabled: bool) -> None:
        self.version_enabled = bool(enabled)
        self._win.set_version_manager(self._manager if self.version_enabled else None)
        if not self._stop_requested.is_set():
            self._transition_q.put(self.version_enabled)

    def set_document_enabled(self, enabled: bool) -> None:
        self.document_enabled = bool(enabled)

    def set_smart_grouping_enabled(self, enabled: bool) -> None:
        self.smart_grouping_enabled = bool(enabled)

    def _version_transition_loop(self) -> None:
        running = False
        try:
            while True:
                target = self._transition_q.get()
                if target is self._STOP:
                    return
                # Coalesce rapid clicks while preserving the final state.
                while True:
                    try:
                        newer = self._transition_q.get_nowait()
                    except queue.Empty:
                        break
                    if newer is self._STOP:
                        return
                    target = newer
                target = bool(target)
                if target == running:
                    continue
                if target:
                    try:
                        self._manager.start(watch=False)
                    except Exception as exc:  # noqa: BLE001 optional backend must not kill loop
                        self._version_error = f"{type(exc).__name__}: {exc}"
                        # start() may fail after creating one maintenance thread
                        # or opening the repository.  Clean that partial runtime
                        # here while still on the lifecycle-owner thread.
                        try:
                            self._manager.stop()
                        except Exception:  # noqa: BLE001 preserve original failure
                            logging.getLogger(__name__).warning(
                                "partial version backend cleanup failed",
                                exc_info=True,
                            )
                        # Do not leave a decorative "enabled" switch behind when
                        # the backend never started.  Otherwise every subsequent
                        # save repeatedly attempts snapshots/retries against the
                        # same broken repository while the UI falsely promises
                        # version protection.
                        self.version_enabled = False
                        set_version_management_enabled(False)
                        emit_state = getattr(self._bridge, "emit_feature_state", None)
                        if callable(emit_state):
                            emit_state("version_management", False)
                        logging.getLogger(__name__).error(
                            "version backend failed to start: %s", exc, exc_info=True,
                        )
                        self._report_runtime_error(
                            "版本管理启动失败；已停止版本保护，请到设置的健康诊断查看原因"
                        )
                        continue
                    self._version_error = ""
                    running = True
                    self._version_running = True
                else:
                    try:
                        self._manager.stop()
                    except Exception as exc:  # noqa: BLE001
                        self._version_error = f"{type(exc).__name__}: {exc}"
                        logging.getLogger(__name__).error(
                            "version backend failed to stop: %s", exc, exc_info=True,
                        )
                        self._report_runtime_error(
                            "版本管理停止异常；退出程序会再次清理，请查看健康诊断"
                        )
                        continue
                    running = False
                    self._version_running = False
        finally:
            if running:
                try:
                    self._manager.stop()
                except Exception:  # noqa: BLE001 shutdown stays best-effort
                    logging.getLogger(__name__).warning(
                        "version backend final stop failed", exc_info=True,
                    )
            self._version_running = False

    def stop(self) -> None:
        self._stop_requested.set()
        self._names_event.set()
        if self._names_thread is not None and threading.current_thread() is not self._names_thread:
            self._names_thread.join(timeout=1)
        with self._names_lock:
            self._names_pending.clear()
            self._names_deleted.clear()
        with self._lifecycle_lock:
            watcher = self._watcher
            self._watcher = None
            started = self._started
        if watcher is not None:
            watcher.stop()
        with self._feed_conn_lock:
            if self._feed_conn is not None:
                self._feed_conn.close()
                self._feed_conn = None
        fallback_stop = not started
        if started:
            self._transition_q.put(self._STOP)
            if threading.current_thread() is not self._transition_thread:
                self._transition_thread.join(timeout=3)
                # The transition loop owns normal manager lifecycle.  Only use
                # a direct stop as a bounded-shutdown fallback when that owner is
                # genuinely stuck; routine double-stop can race backend cleanup.
                fallback_stop = self._transition_thread.is_alive()
        if fallback_stop:
            try:
                self._manager.stop()
            except Exception:  # noqa: BLE001 application exit must continue
                logging.getLogger(__name__).warning(
                    "version backend stop failed during app shutdown", exc_info=True,
                )


class _HotkeyFilter(QAbstractNativeEventFilter):
    def __init__(self, hotkey_id: int, callback):
        super().__init__()
        self._id = hotkey_id
        self._cb = callback

    def nativeEventFilter(self, etype, message):  # noqa: N802
        try:
            if etype in (b"windows_generic_MSG", "windows_generic_MSG"):
                from ctypes import wintypes

                msg = wintypes.MSG.from_address(int(message))
                if msg.message == WM_HOTKEY and msg.wParam == self._id:
                    self._cb()
        except Exception:  # noqa: BLE001 事件过滤器绝不能抛
            pass
        return False, 0


SINGLETON_NAME = "pptx-finder-singleton-v1"


def _on_singleton_message(sock, win) -> None:
    """单实例通道的消息：show = 把窗口带到前台；quit = 安装器覆盖安装前请本程序正常退出。

    2026-11-23：覆盖安装时 PPT-Doctor.exe 还被占着没换掉（界面一直是旧版本号）。安装器现在
    先发 quit，走和托盘「退出」相同的收尾，等不到才强制结束。
    """
    try:
        data = bytes(sock.readAll().data())
    except Exception:  # noqa: BLE001
        data = b""
    text = data.decode("utf-8", "replace").strip()
    if text.startswith("quit"):
        # 只认「要覆盖的正是我所在的目录」：别处的安装（开发版、另一份解压版）收到了也不理
        if _same_install_dir(text[4:].strip(), os.path.dirname(sys.executable)):
            logging.getLogger(__name__).info("quit requested over singleton channel (installer)")
            win.force_quit()
        return
    _show_window(win)


def _same_install_dir(target: str, mine: str) -> bool:
    if not target:
        return False
    norm = lambda p: os.path.normcase(os.path.abspath(p)).rstrip("\\/")  # noqa: E731
    try:
        return norm(target) == norm(mine)
    except (OSError, ValueError):
        return False


def _singleton_name() -> str:
    """默认保持单实例；只允许测试/便携沙箱显式换一个本地 socket 名。"""
    return os.environ.get("PPTX_FINDER_SINGLETON_NAME", "").strip() or SINGLETON_NAME


def _force_foreground(win: MainWindow) -> None:
    """把主窗稳定带到前台。

    Windows 前台锁定下 SetForegroundWindow 常被拒（表现为任务栏闪一下、窗口不弹）。
    按托盘应用惯例绕开：AttachThreadInput 借用前台线程权限 + 短暂 TOPMOST 脉冲；
    非 Windows / 任何一步失败都退化为 Qt 三件套，不致命。
    """
    win.showNormal()
    try:
        u32 = ctypes.windll.user32
        k32 = ctypes.windll.kernel32
        hwnd = int(win.winId())
        if u32.IsIconic(hwnd):
            u32.ShowWindow(hwnd, 9)  # SW_RESTORE
        fore = u32.GetForegroundWindow()
        fore_tid = u32.GetWindowThreadProcessId(fore, None)
        cur_tid = k32.GetCurrentThreadId()
        attached = False
        if fore_tid and fore_tid != cur_tid:
            attached = bool(u32.AttachThreadInput(cur_tid, fore_tid, True))
        try:
            u32.BringWindowToTop(hwnd)
            u32.SetForegroundWindow(hwnd)
        finally:
            if attached:
                u32.AttachThreadInput(cur_tid, fore_tid, False)
        # 短暂 TOPMOST 脉冲强制刷新 Z 序（不抢激活态）
        swp = 0x0001 | 0x0002 | 0x0010 | 0x0040  # NOMOVE|NOSIZE|NOACTIVATE|SHOWWINDOW
        u32.SetWindowPos(hwnd, -1, 0, 0, 0, 0, swp)
        u32.SetWindowPos(hwnd, -2, 0, 0, 0, 0, swp)
    except Exception:  # noqa: BLE001
        pass
    win.raise_()
    win.activateWindow()


_TOGGLE_DEBOUNCE_SEC = 0.4  # 同一次按压可能投递多条 WM_HOTKEY（含长按自动重复），合并为一次切换


def _show_window(win: MainWindow) -> None:
    _force_foreground(win)


def _toggle_window(win: MainWindow) -> None:
    now = time.monotonic()
    if now - getattr(win, "_last_toggle_ts", 0.0) < _TOGGLE_DEBOUNCE_SEC:
        return
    win._last_toggle_ts = now
    if win.isVisible() and not win.isMinimized() and win.isActiveWindow():
        win.hide()
    else:
        _force_foreground(win)
        win.focus_search()


def _apply_global_hotkey(app, win, spec: str) -> bool:
    """(重新)注册全局唤起热键：先注销旧的、移除旧 filter，再注册新的，并更新状态栏标签。
    可被设置页反复调用做热重绑。返回是否注册成功。失败不致命（仅状态栏标黄提示）。"""
    log = logging.getLogger(__name__)
    try:
        ctypes.windll.user32.UnregisterHotKey(int(win.winId()), HOTKEY_ID)
    except Exception:  # noqa: BLE001 没注册过 / 非 Windows
        pass
    old = getattr(app, "_hotkey_filter", None)
    if old is not None:
        try:
            app.removeNativeEventFilter(old)
        except Exception:  # noqa: BLE001
            pass
        app._hotkey_filter = None
    ok = False
    try:
        mods, vk = _parse_hotkey(spec or "")
        if vk is not None and mods:
            if ctypes.windll.user32.RegisterHotKey(int(win.winId()), HOTKEY_ID, mods, vk):
                filt = _HotkeyFilter(HOTKEY_ID, lambda: _toggle_window(win))
                app.installNativeEventFilter(filt)
                app._hotkey_filter = filt  # 防 GC
                ok = True
            else:
                log.warning("RegisterHotKey failed (maybe taken): %s", spec)
    except Exception as e:  # noqa: BLE001
        log.warning("hotkey setup error: %s", e)
    try:
        win.set_hotkey_status(spec, ok)
    except Exception:  # noqa: BLE001
        pass
    return ok


def _install_qt_chinese(app) -> bool:
    """加载 Qt 自带的简体中文翻译：确认框不再是 Yes/No、输入框右键菜单不再是英文。

    打包配置本来就保留了 qtbase_zh_CN.qm，只是从没加载过。
    """
    from PySide6.QtCore import QLibraryInfo, QTranslator
    import PySide6

    candidates = [QLibraryInfo.path(QLibraryInfo.TranslationsPath),
                  os.path.join(os.path.dirname(PySide6.__file__), "translations")]
    for folder in candidates:
        tr = QTranslator(app)
        if folder and tr.load("qtbase_zh_CN", folder):
            app.installTranslator(tr)
            app._qt_zh_translator = tr  # 防 GC
            return True
    logging.getLogger(__name__).info("qtbase_zh_CN translation not found")
    return False


def _open_log_directory() -> None:
    from .config import data_dir
    QDesktopServices.openUrl(QUrl.fromLocalFile(str(data_dir())))


def _ask_index_recovery(path, detail: str) -> str:
    dialog = QDialog()
    dialog.setWindowTitle("搜索索引损坏，暂时无法启动")
    layout = QVBoxLayout(dialog)
    message = QLabel(
        "搜索索引无法读取，可能在上次写入时损坏了。\n"
        "可以保留故障索引，再从原文件重新建立搜索索引。\n"
        "PPT 原文件、历史版本和用户设置都会保留。\n\n"
        f"索引位置：{path}\n原因：{detail}")
    message.setTextFormat(Qt.PlainText)
    message.setWordWrap(True)
    layout.addWidget(message)
    buttons = QDialogButtonBox()
    rebuild = buttons.addButton("保留故障索引并重新建立", QDialogButtonBox.AcceptRole)
    logs = buttons.addButton("查看日志", QDialogButtonBox.ActionRole)
    quit_button = buttons.addButton("退出", QDialogButtonBox.RejectRole)
    quit_button.setDefault(True)
    rebuild.clicked.connect(dialog.accept)
    logs.clicked.connect(_open_log_directory)
    quit_button.clicked.connect(dialog.reject)
    layout.addWidget(buttons)
    return "rebuild" if dialog.exec() == QDialog.Accepted else "exit"


def _create_main_window():
    from . import db
    log = logging.getLogger(__name__)
    while True:
        try:
            return MainWindow(do_index=True)
        except db.CorruptSearchIndex as exc:
            log.exception("search index is corrupt: %s", exc.path)
            if _ask_index_recovery(exc.path, str(exc)) != "rebuild":
                return None
            try:
                backup = db.preserve_broken_index(exc.path)
                log.warning("preserved broken search index: %s", backup)
            except OSError as error:
                log.exception("cannot preserve broken search index")
                QMessageBox.critical(None, "暂时无法重新建立索引",
                                     f"故障索引未能完整保留，程序将退出。\n"
                                     f"请查看日志，确认索引目录可以写入后再启动。\n{error}")
                return None


def main() -> int:
    multiprocessing.freeze_support()  # PyInstaller 下多进程必需
    from .thread_diag import maybe_start_tracemalloc
    maybe_start_tracemalloc()   # 仅 PPTX_FINDER_TRACEMALLOC=1 时开启，默认不开
    from .logging_setup import configure_logging
    configure_logging()
    log = logging.getLogger(__name__)
    from .ui.window_drag import forbid_native_siblings
    forbid_native_siblings()
    app = QApplication(sys.argv)
    _install_qt_chinese(app)

    # 单实例：已有实例在跑则通知其显示窗口并退出本实例（防重复全盘索引、数据库抢锁）
    singleton_name = _singleton_name()
    probe = QLocalSocket()
    probe.connectToServer(singleton_name)
    if probe.waitForConnected(200):
        probe.write(b"show")
        probe.flush()
        probe.waitForBytesWritten(300)
        log.info("another instance already running; activated it, exiting")
        return 0
    QLocalServer.removeServer(singleton_name)
    singleton_server = QLocalServer()
    singleton_server.listen(singleton_name)

    # 启动清扫必须在单实例确认之后：否则第二实例会扫掉第一实例的在途留底暂存。
    # 2026-12-07：挪出主线程、错峰到首屏之后。它要把整个 %TEMP% 列一遍——本机
    # D:\Temp 有 15 万个条目，单是列目录就要 0.57 秒，以前全压在窗口出来之前。
    # 挪到后台后本次运行可能已经开始留底，所以只删「本次启动之前」就有的暂存：
    # max_age 取「距启动的秒数 + 5 秒余量」，本次运行新建的一律不碰。
    _start_wall = time.time()
    _sweep_stop = threading.Event()

    def _sweep_snapshot_temps_later() -> None:
        if _sweep_stop.wait(_STARTUP_SWEEP_DELAY_SEC):
            return
        try:
            from .versioning.vault import sweep_stale_snapshot_temps
            sweep_stale_snapshot_temps(
                max_age_sec=max(1.0, time.time() - _start_wall + 5.0))
        except Exception:  # noqa: BLE001
            log.warning("stale snapshot temp sweep failed", exc_info=True)

    threading.Thread(
        target=_sweep_snapshot_temps_later,
        name="PPTDoctorTempSweep",
        daemon=True,
    ).start()
    try:
        from .versioning.vault import sweep_stale_migration_backups
        # 超龄迁移备份（index.db*.bak / vault/backups/versions-pre-*.db）后台清扫，不拖启动
        threading.Thread(
            target=sweep_stale_migration_backups,
            name="PPTDoctorBackupSweep",
            daemon=True,
        ).start()
    except Exception:  # noqa: BLE001
        log.warning("stale migration backup sweep failed to start", exc_info=True)

    app.setQuitOnLastWindowClosed(False)
    icon = _make_icon()
    app.setWindowIcon(icon)

    win = _create_main_window()
    if win is None:
        return 1
    win._to_tray_on_close = True

    # 基础模式只保留一个轻量文件监听器维持 PPT 索引新鲜；版本对账/维护仅在
    # 用户主动开启高阶功能后启动。
    bridge = VersionBridge()
    app._version_bridge = bridge  # 防 GC
    version_mgr = _LazyVersionManager(
        lambda: VersionManager(
            on_snapshot=bridge.emit_snapshot,
            on_content_saved=bridge.emit_content_changed,
            index_roots=win.index_roots(),
        )
    )
    app._version_manager = version_mgr  # 防 GC
    bridge.snapshotted.connect(win.on_version_snapshot)
    bridge.content_changed.connect(win.on_content_changed)
    bridge.inventory_dir_changed.connect(win.note_inventory_dir_dirty)
    bridge.names_changed.connect(win.note_names_changed)
    bridge.names_deleted.connect(win.note_names_deleted)
    bridge.journal_gap.connect(win.on_journal_gap)
    bridge.runtime_error.connect(win._toast)
    feature_runtime = _FeatureRuntime(win, version_mgr, bridge)
    app._feature_runtime = feature_runtime
    win._feature_runtime = feature_runtime
    win._version_backend = version_mgr
    win.set_version_manager(version_mgr if feature_runtime.version_enabled else None)
    def _on_singleton_conn() -> None:
        sock = singleton_server.nextPendingConnection()
        if sock is not None:
            sock.readyRead.connect(lambda s=sock: _on_singleton_message(s, win))
    singleton_server.newConnection.connect(_on_singleton_conn)
    app._singleton_server = singleton_server  # 防 GC

    # 托盘
    tray = QSystemTrayIcon(icon, app)
    win._tray_notice = tray.showMessage
    tray.setToolTip("PPT Doctor · PPT 查询助手")
    menu = QMenu()
    act_show = QAction("显示主窗口", app)
    act_show.triggered.connect(lambda: _toggle_window(win))

    win._version_windows = []  # 防 GC 已打开的版本窗口

    def _open_version_mgr() -> None:
        if feature_runtime.version_enabled:
            _open_version_window(win, version_mgr)

    def _open_settings() -> None:
        _open_settings_dialog(win, version_mgr)

    def _open_imgtext() -> None:
        _open_imgtext_window(win)

    act_versions = QAction("版本管理…", app)
    act_versions.triggered.connect(_open_version_mgr)
    act_versions.setEnabled(feature_runtime.version_enabled)
    act_imgtext = QAction("图片转可编辑文字…", app)
    act_screenshot = QAction("截图（普通 / 滚动 / 小图模式）…", app)
    act_screenshot.triggered.connect(win._open_screenshot_from_rail)
    menu.addAction(act_screenshot)
    act_imgtext.triggered.connect(_open_imgtext)
    act_materials = QAction("素材库…", app)
    act_materials.triggered.connect(lambda: _open_material_window(win))
    act_settings = QAction("设置…", app)
    act_settings.triggered.connect(_open_settings)
    act_rescan = QAction("重新扫描全盘", app)
    act_rescan.triggered.connect(lambda: win._start_indexing(None, None))
    act_quit = QAction("退出", app)

    def _request_feature_rescan() -> None:
        if not win._start_indexing(None, None):
            win._schedule_full_coverage_scan(None, "feature_change")

    def _on_feature_change(key: str, enabled: bool) -> None:
        dialog = getattr(win, "_settings_dialog", None)
        apply_runtime_state = getattr(dialog, "apply_runtime_feature_state", None)
        if callable(apply_runtime_state):
            apply_runtime_state(key, enabled)
        if key == "version_management":
            feature_runtime.set_version_enabled(enabled)
            act_versions.setEnabled(enabled)
            win._open_version_cb = (
                (lambda: _open_version_window(win, version_mgr)) if enabled else None
            )
            return
        if key == "document_search":
            feature_runtime.set_document_enabled(enabled)
            win.apply_feature_flags(document_search_enabled=enabled)
            if enabled:
                _request_feature_rescan()
            else:
                set_completed_index_feature_signature(
                    win._current_index_feature_signature()
                )
            return
        if key == "smart_grouping":
            feature_runtime.set_smart_grouping_enabled(enabled)
            win.apply_feature_flags(smart_grouping_enabled=enabled)
            if enabled:
                _request_feature_rescan()
            else:
                set_completed_index_feature_signature(
                    win._current_index_feature_signature()
                )

    win._feature_change_cb = _on_feature_change
    bridge.feature_state.connect(_on_feature_change)
    # Connect rollback/status delivery before optional services can fail.  A
    # startup failure must not race ahead and leave the tray action enabled.
    threading.Thread(
        target=feature_runtime.start,
        name="PPTDoctorWatcherStart",
        daemon=True,
    ).start()

    _connect_tray_quit(app, win, tray, act_quit)
    menu.addAction(act_show)
    menu.addSeparator()
    menu.addAction(act_rescan)
    menu.addAction(act_versions)
    menu.addAction(act_imgtext)
    menu.addAction(act_materials)
    menu.addAction(act_settings)
    menu.addSeparator()
    menu.addAction(act_quit)
    tray.setContextMenu(menu)
    tray.activated.connect(
        lambda reason: _toggle_window(win)
        if reason == QSystemTrayIcon.Trigger else None
    )
    tray.show()

    win.show()
    app._autostart_sync_thread = _start_autostart_sync()
    win.maybe_show_welcome()  # 首次运行弹欢迎引导

    # 全局热键（可在设置里改；当前值持久化在 config.ui.json，默认 GLOBAL_HOTKEY）
    win._open_settings_cb = _open_settings          # 状态栏热键标签点击 → 打开设置
    win._open_version_cb = (
        (lambda: _open_version_window(win, version_mgr))
        if feature_runtime.version_enabled else None
    )  # 搜索结果 → 版本历史（D3/D6）
    win._apply_hotkey = lambda spec: _apply_global_hotkey(app, win, spec)  # 设置页热重绑
    _apply_global_hotkey(app, win, get_hotkey())
    from .ui.screenshot_shortcuts import install_screenshot_shortcuts
    screenshot_shortcuts = install_screenshot_shortcuts(app, win)
    act_repeat = QAction('截图：重复上次区域', app)
    act_repeat.triggered.connect(lambda: screenshot_shortcuts.activate('repeat'))
    menu.addAction(act_repeat)
    act_shortcuts = QAction('截图快捷键…', app)
    act_shortcuts.triggered.connect(screenshot_shortcuts.show_settings)
    menu.addAction(act_shortcuts)
    act_screenshot.setToolTip(screenshot_shortcuts.description())

    try:
        return app.exec()
    finally:
        _sweep_stop.set()


if __name__ == "__main__":
    sys.exit(main())
