"""Filesystem watcher for PPTX saves, creates, and moves."""
from __future__ import annotations

import logging
import os
import queue
import threading
import time

from watchdog.events import FileSystemEventHandler
from watchdog.observers import Observer as PlatformObserver
from watchdog.observers.api import EventQueue

from ..config import CONTENT_EXTS, PPTX_EXT, data_dir
from ..path_policy import IndexPathPolicy, is_temporary_file
from ..usn_journal import volume_root
from .editing import document_of_lock, is_open_for_editing

DEBOUNCE_SEC = 1.5
SAVE_RETRY_DELAYS_SEC = (0.75, 2.0, 5.0)
log = logging.getLogger(__name__)

DIRWATCH_QUEUE_LIMIT = 8192
PENDING_SAVE_LIMIT = 8192
#: 一次打开会连着产生几条占用标记事件，这段时间内只算一次
OPENED_REPEAT_SEC = 10.0
_GAP_WAKE = object()


class _DirEventQueue(EventQueue):
    """The emitter never waits for a callback. Report dropped batches by root."""

    def __init__(self, handler, maxsize):
        super().__init__(maxsize=maxsize)
        self._handler = handler
        self._gap_roots = set()

    def put(self, item, block=True, timeout=None):
        if isinstance(item, tuple):
            event, watch = item
            if self._handler.skip_runtime_event(event):
                return
        # Keep the overflow flag under the queue mutex. A consumer cannot drain
        # the final item before the producer records the dropped event.
        with self.not_full:
            if item == self._last_item:
                return
            if self._qsize() >= self.maxsize:
                if not isinstance(item, tuple):
                    raise queue.Full
                self._gap_roots.add(watch.path)
                return
            self._put(item)
            self.unfinished_tasks += 1
            self.not_empty.notify()

    def take_gap_roots(self):
        with self.mutex:
            if self._qsize() > self.maxsize // 2:
                return ()
            roots = self._gap_roots
            self._gap_roots = set()
            return roots

    def note_native_overflow(self, root):
        with self.not_empty:
            self._gap_roots.add(root)
            if not self._qsize():
                self._put(_GAP_WAKE)
                self.unfinished_tasks += 1
                self.not_empty.notify()


if os.name == "nt":
    from watchdog.observers.read_directory_changes import WindowsApiEmitter
    from watchdog.observers import winapi
    from winerror import ERROR_NOTIFY_ENUM_DIR

    class _WindowsEmitter(WindowsApiEmitter):
        def _read_events(self):
            if not self._whandle:
                return []
            try:
                data, count = winapi.read_directory_changes(
                    self._whandle, self.watch.path, recursive=self.watch.is_recursive,
                )
            except OSError as exc:
                if getattr(exc, "winerror", None) != ERROR_NOTIFY_ENUM_DIR:
                    raise
                count = 0
            if count == 0:
                if self.should_keep_running():
                    self._event_queue.note_native_overflow(self.watch.path)
                return []
            return [winapi.WinAPINativeEvent(action, path)
                    for action, path in winapi._parse_event_buffer(data, count)]


class Observer(PlatformObserver):
    def __init__(self, handler):
        super().__init__()
        if os.name == "nt":
            self._emitter_class = _WindowsEmitter
        self._event_queue = _DirEventQueue(handler, DIRWATCH_QUEUE_LIMIT)
        self._handler = handler

    def dispatch_events(self, event_queue):
        entry = event_queue.get()
        try:
            if entry is self.stop_event:
                return
            if entry is not _GAP_WAKE:
                event, watch = entry
                with self._lock:
                    handlers = tuple(self._handlers.get(watch, ()))
                for handler in handlers:
                    handler.dispatch(event)
            for root in event_queue.take_gap_roots():
                self._handler.note_gap(root, "directory watch notification overflow")
        finally:
            event_queue.task_done()


class _PendingCall:
    """One logical debounce entry; many entries share a single wake timer."""

    def __init__(self, owner, path: str, deadline: float, attempt: int):
        self.owner = owner
        self.path = path
        self.deadline = float(deadline)
        self.attempt = int(attempt)
        self.cancelled = False

    def cancel(self) -> None:
        # Preserve the old timer-like testing/debugging surface without creating
        # a native thread for every changed file.
        self.cancelled = True


def default_watch_paths() -> list[str]:
    from ..scanner import fixed_drives
    return fixed_drives()


def _norm_path(path: str) -> str:
    return os.path.normcase(os.path.abspath(path))


class _Handler(FileSystemEventHandler):
    def __init__(
        self,
        on_saved,
        on_moved=None,
        roots: list[str] | None = None,
        on_content_saved=None,
        on_removed=None,
        allowed_exts=None,
        on_other_dir_changed=None,
        on_name_changed=None,
        on_gap=None,
        on_name_deleted=None,
        on_opened=None,
    ):
        self._on_saved = on_saved
        self._on_opened = on_opened
        self._opened_at: dict[str, float] = {}
        self._on_moved = on_moved
        self._on_content_saved = on_content_saved
        self._on_removed = on_removed
        self._allowed_exts_source = allowed_exts
        self._on_other_dir_changed = on_other_dir_changed
        self._on_name_changed = on_name_changed
        self._on_name_deleted = on_name_deleted
        self._on_gap = on_gap
        self._policy = IndexPathPolicy(roots or (), exclude_roots=(data_dir(),))
        self._timers: dict[str, _PendingCall] = {}
        self._retry_delays = SAVE_RETRY_DELAYS_SEC
        self._lock = threading.RLock()
        self._wake_timer: threading.Timer | None = None
        self._wake_deadline = 0.0
        self._wake_generation = 0
        self._draining = False
        self._save_gap: set[str] = set()
        self._stopped = False

    def _allowed_exts(self) -> set[str]:
        source = self._allowed_exts_source
        values = source() if callable(source) else source
        return {e.lower() for e in (values if values is not None else CONTENT_EXTS)}

    def _skip_path(self, path: str) -> bool:
        self._policy.refresh_vault()
        document = document_of_lock(path) if self._on_opened is not None else ""
        if document:
            self._note_opened(document)
            return True  # 占用标记本身从不进索引
        return self._policy.skip(path)

    def _note_opened(self, document: str) -> None:
        """Office / WPS 刚打开了一份稿子。备「打开时的样子」要拷文件，绝不占用事件线程。"""
        if self._stopped or self._policy.skip(document) or not is_open_for_editing(document):
            return
        now = time.monotonic()
        key = _norm_path(document)
        with self._lock:
            if now - self._opened_at.get(key, -OPENED_REPEAT_SEC) < OPENED_REPEAT_SEC:
                return
            if len(self._opened_at) >= 256:
                self._opened_at.clear()
            self._opened_at[key] = now
        threading.Thread(target=self._run_opened, args=(document,),
                         name="PptDoctor-DocumentOpened", daemon=True).start()

    def _run_opened(self, document: str) -> None:
        try:
            self._on_opened(document)
        except Exception:  # noqa: BLE001 备份原样是尽力而为，保存时仍会照常留版
            log.warning("document-opened callback failed", exc_info=True)

    def skip_runtime_event(self, event) -> bool:
        """Emitter-side filtering is pure path work, with no stat or callbacks."""
        if self._policy.vault_changed():
            return False  # Let the consumer refresh its view before filtering again.
        if self._on_opened is not None and document_of_lock(event.src_path):
            return False  # 打开稿子的信号，很少见，交给消费侧判断
        return self._policy.skip(
            event.src_path, is_dir=event.is_directory, check_project=False,
        ) and (not event.dest_path or self._policy.skip(
            event.dest_path, is_dir=event.is_directory, check_project=False,
        ))

    def note_gap(self, path: str, reason: str) -> None:
        if self._on_gap is not None and not self._stopped:
            try:
                self._on_gap(path, reason)
            except Exception:  # noqa: BLE001 Keep consuming filesystem events.
                log.debug("filesystem gap callback failed", exc_info=True)

    # ---- 事件来源（目录监听 / 流水账）共用的判定 ----
    def skip_path(self, path: str) -> bool:
        return self._skip_path(path)

    def skip_directory(self, directory: str) -> bool:
        self._policy.refresh_vault()
        return self._policy.skip(directory, is_dir=True)

    def is_content_path(self, path: str) -> bool:
        return (
            os.path.splitext(path)[1].lower() in self._allowed_exts()
            and not is_temporary_file(os.path.basename(path))
        )

    def other_dir_changed(self, directory: str) -> None:
        cb = self._on_other_dir_changed
        if cb is not None:
            try:
                cb(directory)
            except Exception:  # noqa: BLE001 盘点是尽力而为
                pass

    def name_changed(self, path: str) -> bool:
        """某个文件/目录刚出现或改过：文件名热层逐条收下（Everything 式，见 hot_names.py）。"""
        cb = self._on_name_changed
        if cb is not None:
            try:
                cb(path)
                return True
            except Exception:  # noqa: BLE001 文件名层是尽力而为，绝不能拖垮 watcher
                pass
        return False

    def name_deleted(self, path: str) -> None:
        """流水账确认某个最近见过的文件被删了：只让文件名热层复核它，不当新文件记账。"""
        cb = self._on_name_deleted
        if cb is not None:
            try:
                cb(path)
            except Exception:  # noqa: BLE001 文件名层是尽力而为，绝不能拖垮 watcher
                pass

    def accept_content_event(self, path: str) -> None:
        """USN already checked policy, content type and hot-name publication."""
        self._schedule(path, DEBOUNCE_SEC, 0)

    def _trigger(self, path: str) -> None:
        if self._skip_path(path):
            return
        self.name_changed(path)
        if os.path.splitext(path)[1].lower() not in self._allowed_exts():
            # 「索引所有文件」的盘点通道：只上报所在目录，不为每个文件事件排防抖
            # 定时器、更不逐个写库。浏览器缓存这类目录一分钟能churn几千个文件，
            # 但落到消费侧只是同一个目录名进一次集合，天然合并；随后由后台按目录
            # 做一次 scandir 对账即可（新增/删除一并解决）。回调必须廉价且不抛。
            cb = self._on_other_dir_changed
            if cb is not None:
                try:
                    cb(os.path.dirname(path))
                except Exception:  # noqa: BLE001 盘点是尽力而为，绝不能拖垮 watcher
                    pass
            return
        self._schedule(path, DEBOUNCE_SEC, 0)

    def _schedule(self, path: str, delay: float, attempt: int) -> None:
        with self._lock:
            if self._stopped:
                return
            old = self._timers.get(path)
            if self._draining and attempt and old is not None and old.attempt == 0:
                return  # A newer filesystem event already scheduled a fresh save.
            if old is None and len(self._timers) >= PENDING_SAVE_LIMIT:
                self._save_gap.add(volume_root(path) or os.path.splitdrive(path)[0] + os.sep)
                return
            if old is not None:
                old.cancelled = True
            pending = _PendingCall(
                self,
                path,
                time.monotonic() + max(0.0, float(delay)),
                attempt,
            )
            self._timers[path] = pending
            self._arm_wake_timer_locked(pending.deadline)

    def _arm_wake_timer_locked(self, new_deadline: float | None = None) -> None:
        if self._draining:
            return
        if self._stopped or not self._timers:
            if self._wake_timer is not None:
                self._wake_timer.cancel()
            self._wake_timer = None
            self._wake_deadline = 0.0
            return
        if new_deadline is None:
            # Only the wake/drain path needs to find the next outstanding batch.
            deadline = min((entry.deadline for entry in self._timers.values()
                            if not entry.cancelled), default=None)
            if deadline is None:
                if self._wake_timer is not None:
                    self._wake_timer.cancel()
                self._wake_timer = None
                self._wake_deadline = 0.0
                return
        else:
            # Insertion knows its deadline. An existing earlier wake remains
            # safe even when that file was rescheduled: drain rechecks deadlines.
            # Avoid scanning every pending save for every new filesystem event.
            deadline = new_deadline
        # A timer already due no later than the new earliest entry can service
        # the whole batch. Reusing it is what turns 1,000 saves into one thread.
        if self._wake_timer is not None and self._wake_deadline <= deadline + 0.001:
            return
        if self._wake_timer is not None:
            self._wake_timer.cancel()
        self._wake_generation += 1
        gen = self._wake_generation
        timer = threading.Timer(
            max(0.0, deadline - time.monotonic()),
            lambda gen=gen: self._drain_due(gen),
        )
        timer.daemon = True
        self._wake_timer = timer
        self._wake_deadline = deadline
        timer.start()

    def _drain_due(self, generation: int) -> None:
        ready: list[_PendingCall] = []
        with self._lock:
            if generation != self._wake_generation or self._stopped:
                return
            self._wake_timer = None
            self._wake_deadline = 0.0
            self._draining = True
            gaps, self._save_gap = self._save_gap, set()
            now = time.monotonic()
            for path, entry in list(self._timers.items()):
                if entry.cancelled:
                    if self._timers.get(path) is entry:
                        self._timers.pop(path, None)
                    continue
                if entry.deadline <= now + 0.01:
                    if self._timers.get(path) is entry:
                        self._timers.pop(path, None)
                        ready.append(entry)
        try:
            for root in gaps:
                self.note_gap(root, "pending file save queue overflow")
            for entry in ready:
                self._fire(entry.path, entry.attempt, _scheduled=True)
        finally:
            with self._lock:
                self._draining = False
                self._arm_wake_timer_locked()

    def stop(self) -> None:
        with self._lock:
            self._stopped = True
            for entry in self._timers.values():
                entry.cancelled = True
            self._timers.clear()
            self._save_gap.clear()
            if self._wake_timer is not None:
                self._wake_timer.cancel()
            self._wake_timer = None
            self._wake_deadline = 0.0

    def _schedule_retry(self, path: str, attempt: int) -> None:
        if attempt >= len(self._retry_delays):
            log.warning("watcher save retry exhausted: %s", path)
            return
        self._schedule(path, self._retry_delays[attempt], attempt + 1)

    def _fire(self, path: str, attempt: int = 0, *, _scheduled: bool = False) -> None:
        with self._lock:
            if self._stopped:
                return
            if not _scheduled:
                self._timers.pop(path, None)
        ext = os.path.splitext(path)[1].lower()
        if ext not in self._allowed_exts() or (_scheduled and self._skip_path(path)):
            return
        callback = self._on_saved if ext == PPTX_EXT else self._on_content_saved
        if callback is None:
            return
        # PowerPoint 保存常用“临时文件 -> 原子替换”，事件到达时目标路径可能
        # 短暂不存在。只对 PPTX 做有限重试；Word/PDF 的 missing 回调承担删索引。
        if ext == PPTX_EXT and not os.path.exists(path):
            if os.path.isdir(os.path.dirname(path)):
                self._schedule_retry(path, attempt)
            return
        try:
            callback(path)
        except Exception:  # noqa: BLE001
            self._schedule_retry(path, attempt)

    def on_modified(self, e):  # noqa: N802
        if not e.is_directory:
            self._trigger(e.src_path)

    def on_created(self, e):  # noqa: N802
        if not e.is_directory:
            self._trigger(e.src_path)
        elif not self.skip_directory(e.src_path):
            self.name_changed(e.src_path)

    def on_moved(self, e):  # noqa: N802
        if not e.is_directory:
            src_skipped = self._skip_path(e.src_path)
            dest_skipped = self._skip_path(e.dest_path)
            if (
                not src_skipped
                and self._on_content_saved is not None
                and os.path.splitext(e.src_path)[1].lower() in self._allowed_exts()
            ):
                try:
                    self._on_content_saved(e.src_path)  # 删除旧路径的搜索索引
                except Exception:  # noqa: BLE001
                    pass
            if (
                not src_skipped
                and not dest_skipped
                and self._on_moved is not None
                and os.path.splitext(e.dest_path)[1].lower() == PPTX_EXT
            ):
                try:
                    self._on_moved(e.src_path, e.dest_path)
                except Exception:  # noqa: BLE001
                    pass
            elif (
                not src_skipped
                and dest_skipped
                and self._on_removed is not None
                and os.path.splitext(e.src_path)[1].lower() == PPTX_EXT
            ):
                try:
                    self._on_removed(e.src_path)
                except Exception:  # noqa: BLE001
                    pass
            if not dest_skipped:
                self._trigger(e.dest_path)

    def on_deleted(self, e):  # noqa: N802
        if e.is_directory or self._skip_path(e.src_path):
            return
        ext = os.path.splitext(e.src_path)[1].lower()
        if ext not in self._allowed_exts():
            cb = self._on_other_dir_changed  # 盘点通道：删除同样按目录对账
            if cb is not None:
                try:
                    cb(os.path.dirname(e.src_path))
                except Exception:  # noqa: BLE001
                    pass
            return
        if self._on_content_saved is not None:
            try:
                self._on_content_saved(e.src_path)
            except Exception:  # noqa: BLE001
                pass
        if ext == PPTX_EXT and self._on_removed is not None:
            try:
                self._on_removed(e.src_path)
            except Exception:  # noqa: BLE001
                pass


def _usn_enabled() -> bool:
    return os.environ.get("PPTX_FINDER_WATCH_BACKEND", "").strip().lower() != "dirwatch"


class VaultWatcher:
    """监听文件变化，事件来源按卷自动选：

    - 整卷监听且卷上有 NTFS 流水账 → UsnFeed：不丢事件、离线变化下次补上、空闲几乎零开销。
    - 其余情况（exFAT、U 盘、网络路径、只监听子目录、日志未开）→ watchdog 目录监听。
    """

    def __init__(self, roots, on_saved, on_moved=None, on_content_saved=None, on_removed=None,
                 allowed_exts=None, on_other_dir_changed=None, *, known_rows=None, on_gap=None,
                 state_path=None, on_name_changed=None, on_name_deleted=None, on_opened=None):
        self._obs = None
        handler = _Handler(on_saved, on_moved, roots, on_content_saved, on_removed,
                           allowed_exts, on_other_dir_changed, on_name_changed, on_gap,
                           on_name_deleted, on_opened)
        self._handler = handler
        self._feed = None
        self._lock = threading.Lock()
        self._scheduled = set()
        self._started = False
        self._stopped = False
        existing = [r for r in roots if os.path.isdir(r)]
        volumes = [r for r in existing if _norm_path(r) == _norm_path(volume_root(r) or r)]
        taken = set()
        if volumes and _usn_enabled() and os.name == "nt":
            from .usn_feed import UsnFeed
            feed = UsnFeed(handler, [volume_root(r) for r in volumes], known_rows=known_rows,
                           on_gap=on_gap, on_unavailable=self._fall_back_to_dirwatch,
                           state_path=state_path)
            taken = {_norm_path(r) for r in feed.open()}
            if taken:
                self._feed = feed
        for r in existing:
            # 自定义子目录落在已被流水账接管的卷上：整卷都已覆盖，不再挂目录监听
            if _norm_path(r) in taken or _norm_path(volume_root(r) or r) in taken:
                continue
            self._schedule_dirwatch(r)

    def _schedule_dirwatch(self, root):
        with self._lock:
            key = _norm_path(root)
            if self._stopped or key in self._scheduled:
                return
            observer = self._obs
            if observer is None:
                observer = Observer(self._handler)
            observer.schedule(self._handler, root, recursive=True)
            if self._obs is None and self._started:
                observer.start()
            self._obs = observer
            self._scheduled.add(key)

    def _fall_back_to_dirwatch(self, root, reason):
        log.warning("change journal lost on %s, falling back to directory watch: %s", root, reason)
        try:
            self._schedule_dirwatch(root)
        except Exception:  # noqa: BLE001
            log.warning("directory watch fallback failed on %s", root, exc_info=True)

    def start(self):
        with self._lock:
            if self._started or self._stopped:
                return
            if self._obs is not None:
                self._obs.start()
            self._started = True
            if self._feed is not None:
                self._feed.start()

    def wake(self):
        """用户正要搜索：马上追平变化，不等下一个轮询周期。"""
        if self._feed is not None:
            self._feed.wake()

    def status(self):
        rows = list(self._feed.status()) if self._feed is not None else []
        known = {str(row.get("root")).lower() for row in rows}
        with self._lock:
            scheduled = sorted(self._scheduled)
        for key in scheduled:
            if key.lower() not in known:
                rows.append({"root": key, "backend": "dirwatch"})
        return rows

    def stop(self):
        with self._lock:
            if self._stopped:
                return
            self._stopped = True
            observer, self._obs = self._obs, None
        self._handler.stop()
        if observer is not None:
            try:
                observer.stop()
                if observer.is_alive():
                    observer.join(timeout=3)
            except Exception:  # noqa: BLE001
                log.debug("directory watch shutdown failed", exc_info=True)
        if self._feed is not None:
            self._feed.stop()
