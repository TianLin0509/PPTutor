"""把 NTFS 流水账翻译成 watcher 事件：整卷监听的低开销实现。

对外的形状刻意和 watchdog 的 Observer 一样——往同一个 ``_Handler`` 里喂
created / modified / moved / deleted。防抖、重试、扩展名过滤、版本留底这些逻辑
一行都没动，换掉的只是「事件从哪儿来」。

事件来源换掉之后省下的钱（真机：程序常驻 15 小时累计用掉 5.8 小时 CPU）：

- 不再每个文件事件都走一遍 Python。流水账按块读，临时目录、依赖目录里的变化在
  「父目录已被排除」这一步就丢掉，连路径都不用反查。
- 记录里没有文件名（非特权读取会抹掉），只有文件编号和父目录编号。父目录翻译成路径
  后按编号缓存，同一目录下一万个文件只查一次。

删除和改名怎么办：文件删掉之后编号就打不开了，路径无从反查。所以改成对账——
删除事件发生的目录，拿索引里已知的那几行逐个看还在不在，不在的就是被删/被挪走的。
改名靠「新路径的大小+时间等于某条刚消失的旧记录」配对，保住版本历史的连续性。
"""
from __future__ import annotations

import json
import logging
import os
import threading
import time
from collections import OrderedDict, deque
from collections.abc import Callable, Iterable

from watchdog.events import (
    FileCreatedEvent,
    FileDeletedEvent,
    FileModifiedEvent,
    FileMovedEvent,
)

from .. import usn_journal as usn
from ..config import version_vault_revision
from ..path_policy import is_temporary_file
from ..usn_journal import ATTRS, FID, PARENT, REASON

log = logging.getLogger(__name__)

POLL_SEC = 3.0
#: 单轮最多连读几块（每块 256 KB，约 4000 条）。读不完留到下一轮，后台线程不能霸占 GIL。
MAX_CHUNKS_PER_POLL = 64
SAVE_STATE_SEC = 30.0
DIR_CACHE_MAX = 20_000
FILE_CACHE_MAX = 20_000
PATH_CACHE_MAX = 20_000
#: 一个新挪进来的目录树最多展开多少项。超过就交给全量校准，别在后台线程里遍历半个盘。
SUBTREE_WALK_LIMIT = 50_000
#: 对账一次最多核对多少行：最坏情形是某个顶层目录下的全部已知文件
MAX_RECONCILE_ROWS = 20_000
#: 落盘的读取位置要比实际读到的晚这么久，必须长过防抖加最大重试（1.5 + 7.75 秒）。
#: 否则「刚存完就退出/崩溃」：事件还排在防抖里被丢弃，位置却已写过它，这次变更永远补不回来。
#: 晚一点的代价只是下次启动重放几条，处理本身是幂等的。
STATE_LAG_SEC = 12.0
#: 高频变动小目录（2026-12-09 真机：D:\VibeData\remote-entry 15 个文件，64 MB 流水账里
#: 4 万条记录——程序反复「写临时文件再改名」保存状态，每次都换一个新文件编号，
#: 每个编号都要 OpenFileById 反查一次路径，占流水账线程约 65% 的 CPU）。
#: 一个目录一分钟内反查超过 CHURN_MIN_RESOLVES 次，就在接下来改成「这一块记录处理完列一次
#: 目录、和上次的列表比对」，比对出的新名字照样逐条记进文件名热层，可搜时效不变。
#: 只对不含内容文件（PPT 等）的小目录生效：列表里一出现内容文件，立即退回逐个反查，
#: 并且本次运行内这个目录不再走列表，版本历史、改名配对等内容语义完全不变。
CHURN_WINDOW_SEC = 60.0
CHURN_MIN_RESOLVES = 64
CHURN_LIST_MAX = 2_000
CHURN_LISTINGS_MAX = 256
CHURN_BLOCKED_MAX = 4_096
_RENAME_OLD = usn.USN_REASON_RENAME_OLD_NAME
_RENAME_NEW = usn.USN_REASON_RENAME_NEW_NAME
_DELETE = usn.USN_REASON_FILE_DELETE
_CREATE = usn.USN_REASON_FILE_CREATE
_IS_DIR = usn.FILE_ATTRIBUTE_DIRECTORY
_DATA_CHANGE = (usn.USN_REASON_DATA_OVERWRITE | usn.USN_REASON_DATA_EXTEND
                | usn.USN_REASON_DATA_TRUNCATION)
# ReasonMask filters records, not the returned reason bits; DATA|CLOSE is common.
_CLOSE = 0x80000000

#: known_rows(目录, 是否含子目录) → [(路径, 字节数, 修改时间)]：索引里已知的内容文件
KnownRows = Callable[[str, bool], Iterable[tuple[str, int, float]]]


def _default_state_path() -> str:
    from ..config import data_dir

    return str(data_dir() / "usn-state.json")


def load_state(path: str) -> dict:
    try:
        with open(path, encoding="utf-8") as fh:
            data = json.load(fh)
    except (OSError, ValueError):
        return {}
    return data if isinstance(data, dict) else {}


def save_state(path: str, state: dict) -> None:
    tmp = f"{path}.{os.getpid()}.tmp"
    try:
        with open(tmp, "w", encoding="utf-8") as fh:
            json.dump(state, fh)
        os.replace(tmp, path)
    except OSError:
        try:
            os.unlink(tmp)
        except OSError:
            pass


_MISSING = object()


class _PathCache(OrderedDict):
    """FIFO paths grouped by parent to avoid normalizing 60k paths per rename."""

    def __init__(self):
        super().__init__()
        self._parents: dict[str, set[int]] = {}
        self._unknown: set[int] = set()
        self.excluded: set[int] = set()
        self.evictions = 0

    def _remove_index(self, fid, path):
        self.excluded.discard(fid)
        if path is None:
            self._unknown.discard(fid)
            return
        parent = os.path.normcase(os.path.dirname(path))
        bucket = self._parents[parent]
        bucket.remove(fid)
        if not bucket:
            del self._parents[parent]

    def __setitem__(self, fid, path):
        if fid in self:
            if self[fid] == path:
                return
            self._remove_index(fid, self[fid])
        super().__setitem__(fid, path)
        if path is None:
            self._unknown.add(fid)
        else:
            parent = os.path.normcase(os.path.dirname(path))
            self._parents.setdefault(parent, set()).add(fid)

    def __delitem__(self, fid):
        self._remove_index(fid, self[fid])
        super().__delitem__(fid)

    def pop(self, fid, default=_MISSING):
        if fid in self:
            value = self[fid]
            del self[fid]
            return value
        if default is _MISSING:
            raise KeyError(fid)
        return default

    def popitem(self, last=True):
        fid, path = super().popitem(last=last)
        self._remove_index(fid, path)
        self.evictions += 1
        return fid, path

    def clear(self):
        super().clear()
        self._parents.clear()
        self._unknown.clear()
        self.excluded.clear()
        self.evictions = 0

    def update(self, *args, **kwargs):
        for fid, path in dict(*args, **kwargs).items():
            self[fid] = path

    def invalidate_subtree(self, directory):
        key = os.path.normcase(directory).rstrip("\\/")
        prefix = key + os.sep
        candidates = set(self._unknown)
        candidates.update(self._parents.get(os.path.dirname(key), ()))
        for parent, bucket in self._parents.items():
            if parent == key or parent.startswith(prefix):
                candidates.update(bucket)
        for fid in candidates:
            path = self[fid]
            candidate = os.path.normcase(path).rstrip("\\/") if path is not None else None
            if candidate is None or candidate == key or candidate.startswith(prefix):
                del self[fid]


class _Volume:
    __slots__ = (
        "journal", "root", "journal_id", "cursor", "dirs", "files", "paths", "pending_moves",
        "pending_dir_moves", "records", "losses", "caught_up_at", "safe_cursor", "history",
        "vault_revision", "churn_counts", "churn_prev", "churn_window_at", "listings",
        "churn_blocked", "churn_listed", "churn_saved",
    )

    def __init__(self, journal: usn.VolumeJournal, root: str) -> None:
        self.journal = journal
        self.root = root
        self.journal_id = 0
        self.cursor = 0
        # 父目录编号 → 路径；None 表示这个目录被排除（或已不存在），子文件一律不看
        self.dirs: OrderedDict[int, str | None] = _PathCache()
        # 内容文件身份专用；非内容日志 churn 不能挤掉版本历史的改名配对依据。
        self.files: OrderedDict[int, str] = _PathCache()
        # 所有扩展名的近期路径；DATA_* 可复用，结构变化仍重新核实。
        self.paths: OrderedDict[int, str] = _PathCache()
        # 只看到改名前半截（旧名）的文件：编号 → 旧父目录编号，等下一块的后半截
        self.pending_moves: dict[int, int] = {}
        # 目录改名前半截：编号 → (旧路径或 None, 旧父目录路径或 None)
        self.pending_dir_moves: dict[int, tuple[str | None, str | None]] = {}
        self.safe_cursor = 0
        self.history: deque[tuple[float, int]] = deque()
        self.records = 0
        self.losses = 0
        self.caught_up_at = 0.0
        self.vault_revision = version_vault_revision()
        # 高频变动目录：本窗口 / 上一窗口各目录的反查次数
        self.churn_counts: dict[str, int] = {}
        self.churn_prev: dict[str, int] = {}
        self.churn_window_at = 0.0
        # 归一化目录 → {文件名: (大小, 修改时间 ns)}，最近用过的排在后面
        self.listings: OrderedDict[str, dict[str, tuple[int, int]]] = OrderedDict()
        # 见过内容文件的目录：本次运行不再走列表
        self.churn_blocked: set[str] = set()
        self.churn_listed = 0     # 列目录次数（诊断用）
        self.churn_saved = 0      # 因此省掉的反查次数（诊断用）

    def note_resolve(self, dir_key: str, now: float) -> None:
        if now - self.churn_window_at >= CHURN_WINDOW_SEC:
            self.churn_prev = self.churn_counts
            self.churn_counts = {}
            self.churn_window_at = now
        self.churn_counts[dir_key] = self.churn_counts.get(dir_key, 0) + 1

    def is_churny(self, dir_key: str) -> bool:
        if dir_key in self.churn_blocked:
            return False
        return (self.churn_counts.get(dir_key, 0) >= CHURN_MIN_RESOLVES
                or self.churn_prev.get(dir_key, 0) >= CHURN_MIN_RESOLVES)

    def block_churn(self, dir_key: str) -> None:
        self.listings.pop(dir_key, None)
        if len(self.churn_blocked) >= CHURN_BLOCKED_MAX:
            self.churn_blocked.clear()
        self.churn_blocked.add(dir_key)

    def clear_churn(self) -> None:
        self.churn_counts = {}
        self.churn_prev = {}
        self.listings.clear()
        self.churn_blocked.clear()


class UsnFeed:
    """一个后台线程，轮询若干个卷的流水账并把变化喂给 handler。"""

    def __init__(
        self,
        handler,
        roots: list[str],
        *,
        state_path: str | None = None,
        poll_sec: float = POLL_SEC,
        known_rows: KnownRows | None = None,
        on_gap: Callable[[str, str], None] | None = None,
        on_unavailable: Callable[[str, str], None] | None = None,
    ) -> None:
        self._handler = handler
        self._roots = list(roots)
        self._state_path = state_path or _default_state_path()
        self._poll_sec = float(poll_sec)
        self._known_rows = known_rows
        self._on_gap = on_gap
        self._on_unavailable = on_unavailable
        self._volumes: list[_Volume] = []
        self._stop = threading.Event()
        self._wake = threading.Event()
        self._thread: threading.Thread | None = None
        self._state_saved_at = 0.0
        self._state_dirty = False
        self.unavailable: dict[str, str] = {}

    # ---------------------------------------------------------------- 生命周期
    def open(self) -> list[str]:
        """打开各卷，返回成功接管的卷根。打不开的卷由调用方退回目录监听。"""
        state = load_state(self._state_path)
        opened: list[str] = []
        for root in self._roots:
            journal = None
            try:
                journal = usn.VolumeJournal(root)
                info = journal.query()
            except OSError as exc:
                if journal is not None:
                    journal.close()
                self.unavailable[root] = str(exc)
                log.info("USN journal unavailable on %s: %s", root, exc)
                continue
            vol = _Volume(journal, root)
            saved = state.get(root) if isinstance(state.get(root), dict) else None
            vol.journal_id = info.journal_id
            vol.cursor = info.next_usn
            if saved is None:
                pass                      # 第一次见这个卷：从现在开始，历史交给全量扫描
            elif (
                int(saved.get("id", 0)) == info.journal_id
                and info.first_usn <= int(saved.get("usn", -1)) <= info.next_usn
            ):
                vol.cursor = int(saved["usn"])   # 接着上次读的位置：离线期间的变化一条不漏
            else:
                self._note_gap(vol, "offline changes overwrote the saved position")
            vol.safe_cursor = vol.cursor
            self._volumes.append(vol)
            opened.append(root)
        return opened

    def start(self) -> None:
        if self._thread is not None or not self._volumes:
            return
        self._thread = threading.Thread(target=self._run, name="PptDoctor-UsnFeed", daemon=True)
        self._thread.start()

    def stop(self) -> None:
        self._stop.set()
        self._wake.set()
        thread = self._thread
        if thread is not None:
            thread.join(timeout=3)
        self._persist(force=True)
        if thread is not None and thread.is_alive():
            # 线程还卡在一次对账里：现在关句柄，它下一次系统调用可能打到被复用的句柄上。
            # 守护线程随进程退出，句柄也随之回收。
            log.warning("usn feed thread still busy at shutdown; leaving handles to process exit")
            return
        for vol in self._volumes:
            vol.journal.close()

    def wake(self) -> None:
        """用户正要搜索：马上读一轮，不等下一个轮询周期。"""
        self._wake.set()

    def status(self) -> list[dict]:
        now = time.time()
        rows = []
        for vol in self._volumes:
            rows.append({
                "root": vol.root,
                "backend": "usn",
                "records": vol.records,
                "gaps": vol.losses,
                "last_caught_up_sec": (now - vol.caught_up_at) if vol.caught_up_at else None,
            })
        for root, reason in self.unavailable.items():
            rows.append({"root": root, "backend": "dirwatch", "reason": reason})
        return rows

    # ---------------------------------------------------------------- 主循环
    def _run(self) -> None:
        from ..thread_diag import set_current_thread_name
        set_current_thread_name("PptDoctor-UsnFeed")
        while not self._stop.is_set():
            self._wake.clear()
            for vol in list(self._volumes):
                if self._stop.is_set():
                    break
                try:
                    self._poll(vol)
                except usn.UsnContinuityLost as exc:
                    self._recover_gap(vol, str(exc))
                except OSError as exc:
                    self._drop_volume(vol, str(exc))
                except Exception:  # noqa: BLE001 一轮处理失败不能杀死整个监听线程
                    log.warning("usn feed round failed on %s", vol.root, exc_info=True)
            self._persist()
            self._wake.wait(self._poll_sec)

    def _poll(self, vol: _Volume) -> None:
        journal = vol.journal
        revision = version_vault_revision()
        if vol.vault_revision != revision:
            vol.dirs.clear()  # Previously visible/excluded parents may have changed.
            vol.vault_revision = revision
        # 没有变化时只有这一次系统调用：这就是空闲开销几乎为零的原因
        info = journal.query()
        if info.journal_id != vol.journal_id:
            raise usn.UsnContinuityLost(f"journal recreated on {vol.root}")
        if info.next_usn == vol.cursor:
            vol.caught_up_at = time.time()
            return
        for _ in range(MAX_CHUNKS_PER_POLL):
            next_usn, records = journal.read(vol.cursor, vol.journal_id)
            if next_usn == vol.cursor:
                vol.caught_up_at = time.time()
                return
            self._process(vol, records)
            vol.cursor = next_usn
            history = vol.history
            now = time.monotonic()
            if history and now - history[-1][0] < 1.0:
                history[-1] = (history[-1][0], next_usn)
            else:
                history.append((now, next_usn))
            vol.records += len(records)
            self._state_dirty = True
            if self._stop.is_set():
                return
            if not records:
                # 整块记录都被原因筛掉了：位置前进但没内容，继续读
                continue
        # 读满额度还没追平：下一轮马上接着读，别等满一个周期
        self._wake.set()

    # ---------------------------------------------------------------- 断档与退化
    def _note_gap(self, vol: _Volume, reason: str) -> None:
        vol.losses += 1
        log.info("usn feed gap on %s: %s", vol.root, reason)
        if self._on_gap is not None:
            try:
                self._on_gap(vol.root, reason)
            except Exception:  # noqa: BLE001
                log.debug("usn gap callback failed", exc_info=True)

    def _recover_gap(self, vol: _Volume, reason: str) -> None:
        info = vol.journal.query()
        vol.journal_id = info.journal_id
        vol.cursor = info.next_usn
        vol.safe_cursor = info.next_usn
        vol.history.clear()
        vol.dirs.clear()
        vol.files.clear()
        vol.paths.clear()
        vol.pending_moves.clear()
        vol.pending_dir_moves.clear()
        vol.clear_churn()
        self._state_dirty = True
        self._note_gap(vol, reason)

    def _drop_volume(self, vol: _Volume, reason: str) -> None:
        log.warning("usn feed stopped on %s: %s", vol.root, reason)
        self._volumes.remove(vol)
        self.unavailable[vol.root] = reason
        vol.journal.close()
        if self._on_unavailable is not None:
            try:
                self._on_unavailable(vol.root, reason)
            except Exception:  # noqa: BLE001
                log.debug("usn unavailable callback failed", exc_info=True)

    def _persist(self, *, force: bool = False) -> None:
        now = time.monotonic()
        if not self._state_dirty and not force:
            return
        if not force and now - self._state_saved_at < SAVE_STATE_SEC:
            return
        state = load_state(self._state_path)   # 保留这次没打开的卷（如拔掉的 U 盘）的位置
        settled = True
        for vol in self._volumes:
            while vol.history and now - vol.history[0][0] >= STATE_LAG_SEC:
                vol.safe_cursor = vol.history.popleft()[1]
            settled = settled and vol.safe_cursor == vol.cursor
            state[vol.root] = {"id": vol.journal_id, "usn": vol.safe_cursor}
        save_state(self._state_path, state)
        self._state_saved_at = now
        self._state_dirty = not settled

    # ---------------------------------------------------------------- 翻译
    def _dir_path(self, vol: _Volume, dir_id: int, *, include_excluded=False) -> str | None:
        cache = vol.dirs
        try:
            path = cache[dir_id]
        except KeyError:
            path = vol.journal.path_for(dir_id)
            if len(cache) >= DIR_CACHE_MAX:
                cache.popitem(last=False)
            cache[dir_id] = path
            if path and self._handler.skip_directory(path):
                cache.excluded.add(dir_id)
        if not include_excluded and dir_id in cache.excluded:
            return None
        return path

    def _process(self, vol: _Volume, records: list[usn.Record]) -> None:
        """一块记录 → handler 事件。同一文件的多条记录先按编号合并，只处理一次。"""
        files: dict[int, list[int]] = {}
        dir_events: list[usn.Record] = []
        dir_path = self._dir_path
        for rec in records:
            if rec[ATTRS] & _IS_DIR:
                if rec[REASON] & (_CREATE | _DELETE | _RENAME_OLD | _RENAME_NEW):
                    dir_events.append(rec)
                continue
            parent = rec[PARENT]
            reason = rec[REASON]
            # 改名前半截的「旧目录」可能已被排除，但文件可能正往可见处挪，不能在这里丢
            if dir_path(vol, parent) is None and not reason & (_RENAME_OLD | _RENAME_NEW):
                continue
            entry = files.get(rec[FID])
            if entry is None:
                files[rec[FID]] = [reason, parent, parent if reason & _RENAME_OLD else 0]
            else:
                entry[0] |= reason
                entry[1] = parent
                if reason & _RENAME_OLD and not entry[2]:
                    entry[2] = parent
        if dir_events:
            self._process_dir_events(vol, dir_events)
        if files:
            self._process_files(vol, files)

    def _process_files(self, vol: _Volume, files: dict[int, list[int]]) -> None:
        handler = self._handler
        known_cache = vol.files
        path_cache = vol.paths
        check_dirs: set[str] = set()
        arrivals: list[tuple[str, int, str]] = []   # (新路径, 编号, 旧目录)
        other_dirs: set[str] = set()
        name_changed = getattr(handler, "name_changed", None)
        accept_content = getattr(handler, "accept_content_event", None)
        churn_ok = name_changed is not None and callable(getattr(handler, "is_content_path", None))
        now = time.monotonic()
        deferred: dict[str, list[tuple[int, list[int]]]] = {}
        work = list(files.items())
        first_pass = True
        while work:
            for fid, (reason, parent, old_parent) in work:
                if vol.pending_moves:
                    pending_parent = vol.pending_moves.pop(fid, None)
                    if pending_parent is not None:
                        old_parent = pending_parent
                        reason |= _RENAME_OLD
                pure_data = bool(reason & _DATA_CHANGE) and not reason & ~(_DATA_CHANGE | _CLOSE)
                parent_path = self._dir_path(vol, parent)
                if reason & _DELETE:
                    if parent_path:
                        check_dirs.add(parent_path)
                        other_dirs.add(parent_path)
                    known = known_cache.pop(fid, None)
                    gone_path = path_cache.pop(fid, None)
                    if gone_path is not None and name_changed is not None:
                        # 最近见过的文件被删：让文件名热层下次落盘时重新核实它（会发现已不存在
                        # 并撤下），不必等目录对账。热层待机落盘沿用旧值后，这是删除的快通道。
                        name_changed(gone_path)
                    if known is not None:
                        check_dirs.add(os.path.dirname(known))
                    continue
                if reason & _RENAME_OLD and not reason & _RENAME_NEW:
                    # 只读到改名前半截，后半截在下一块；也可能是挪到了排除目录
                    vol.pending_moves[fid] = old_parent
                    if len(vol.pending_moves) > 1000:
                        vol.pending_moves.clear()
                    continue
                previous = known_cache.get(fid)
                cached_path = path_cache.get(fid)
                # DATA_* does not change a name. Reusing the same file/parent pair
                # avoids OpenFileById + GetFinalPathNameByHandle on every poll while
                # still delivering every metadata/content event to the hot index.
                # Create/rename/unknown reasons must resolve the current native path.
                path = None
                if (cached_path is not None and parent_path is not None
                        and pure_data
                        and os.path.normcase(os.path.dirname(cached_path))
                        == os.path.normcase(parent_path)):
                    path = cached_path
                dir_key = os.path.normcase(parent_path) if parent_path else None
                if (path is None and first_pass and churn_ok and dir_key is not None
                        and previous is None and not old_parent
                        and not reason & (_RENAME_OLD | _DELETE)
                        and vol.is_churny(dir_key)):
                    deferred.setdefault(parent_path, []).append((fid, [reason, parent, old_parent]))
                    continue
                if path is None:
                    if dir_key is not None:
                        vol.note_resolve(dir_key, now)
                    path = vol.journal.path_for(fid)
                    # Failed lookup cannot be reused for DATA handling, but its old
                    # content identity can still pair a later successful rename.
                    path_cache.pop(fid, None)
                if path is None or handler.skip_path(path):
                    if path is not None:
                        known_cache.pop(fid, None)  # Confirmed move into an excluded location.
                    # 被挪到了看不见的地方（或已经又被删）：旧位置要对账
                    old_dir = self._dir_path(vol, old_parent) if old_parent else None
                    if old_dir:
                        check_dirs.add(old_dir)
                        other_dirs.add(old_dir)
                    if parent_path:
                        other_dirs.add(parent_path)
                    continue
                if fid not in path_cache and len(path_cache) >= PATH_CACHE_MAX:
                    path_cache.popitem(last=False)
                path_cache[fid] = path
                # Everything 式逐条记账：文件名层直接收下这一个路径，不等整目录重列
                name_recorded = False
                if name_changed is not None:
                    name_recorded = name_changed(path) is True
                if handler.is_content_path(path):
                    if fid not in known_cache and len(known_cache) >= FILE_CACHE_MAX:
                        known_cache.popitem(last=False)
                    known_cache[fid] = path
                    if reason & (_RENAME_OLD | _RENAME_NEW):
                        old_dir = self._dir_path(vol, old_parent) if old_parent else None
                        if previous and os.path.normcase(previous) != os.path.normcase(path):
                            handler.on_moved(FileMovedEvent(previous, path))
                        elif old_dir:
                            check_dirs.add(old_dir)
                            arrivals.append((path, fid, old_dir))
                        else:
                            handler.on_created(FileCreatedEvent(path))
                    elif accept_content is not None:
                        accept_content(path)
                    elif reason & _CREATE:
                        handler.on_created(FileCreatedEvent(path))
                    else:
                        handler.on_modified(FileModifiedEvent(path))
                else:
                    known_cache.pop(fid, None)  # Confirmed non-content destination.
                    # The hot layer already refreshes this exact file's size/mtime.
                    # Ordinary log writes do not change directory membership, so
                    # avoid rebuilding the entire overlay for the same hot paths.
                    # Missing/failed callbacks and every structural reason retain
                    # directory reconciliation as before.
                    if not (pure_data and name_recorded):
                        other_dirs.add(os.path.dirname(path))
                    if reason & _RENAME_OLD:
                        old_dir = self._dir_path(vol, old_parent) if old_parent else None
                        if old_dir:
                            other_dirs.add(old_dir)
            work = []
            first_pass = False
            for directory, items in deferred.items():
                changed = self._churn_listing_changes(vol, directory)
                if changed is None:
                    work.extend(items)     # 退回逐个反查（原语义）
                    continue
                vol.churn_saved += len(items)
                for path in changed:
                    if name_changed(path) is not True:
                        other_dirs.add(directory)
                if changed:
                    other_dirs.add(directory)
            deferred = {}
        for directory in other_dirs:
            handler.other_dir_changed(directory)
        if check_dirs or arrivals:
            self._reconcile_dirs(check_dirs, arrivals)

    def _churn_listing_changes(self, vol: _Volume, directory: str) -> list[str] | None:
        """列一次高频变动目录，返回比上次新出现或大小/时间变了的普通文件路径。

        返回 None 表示这一批要退回逐个反查：第一次列（没有上次可比）、目录太大、
        列不出来，或列表里有内容文件（PPT 等，此后本次运行该目录不再走列表）。
        """
        handler = self._handler
        key = os.path.normcase(directory)
        previous = vol.listings.get(key)
        current: dict[str, tuple[int, int]] = {}
        try:
            with os.scandir(directory) as it:
                for entry in it:
                    if len(current) >= CHURN_LIST_MAX:
                        vol.block_churn(key)
                        return None
                    if entry.is_dir(follow_symlinks=False):
                        continue
                    if handler.is_content_path(entry.path):
                        vol.block_churn(key)
                        return None
                    st = entry.stat(follow_symlinks=False)
                    current[entry.name] = (st.st_size, st.st_mtime_ns)
        except OSError:
            vol.listings.pop(key, None)
            return None
        vol.churn_listed += 1
        vol.listings[key] = current
        vol.listings.move_to_end(key)
        while len(vol.listings) > CHURN_LISTINGS_MAX:
            vol.listings.popitem(last=False)
        if previous is None:
            return None
        changed = []
        for name, value in current.items():
            if previous.get(name) != value:
                path = os.path.join(directory, name)
                if not handler.skip_path(path):
                    changed.append(path)
        return changed

    def _reconcile_dirs(self, dirs: set[str], arrivals: list[tuple[str, int, str]]) -> None:
        """对账：这些目录里，索引已知但已经不在了的文件 = 被删除或被挪走。"""
        handler = self._handler
        missing: dict[tuple[int, int], list[str]] = {}
        gone: list[str] = []
        if self._known_rows is not None:
            for directory in dirs:
                try:
                    rows = list(self._known_rows(directory, False))
                except Exception:  # noqa: BLE001 对账失败不影响其余事件
                    log.debug("known rows lookup failed: %s", directory, exc_info=True)
                    continue
                for path, size, mtime in rows:
                    if not os.path.exists(path):
                        gone.append(path)
                        missing.setdefault((int(size), int(mtime)), []).append(path)
        matched: set[str] = set()
        for path, _fid, _old in arrivals:
            source = None
            try:
                st = os.stat(path)
            except OSError:
                st = None
            if st is not None:
                candidates = missing.get((int(st.st_size), int(st.st_mtime)))
                if candidates:
                    source = candidates.pop()
            if source is not None and os.path.normcase(source) != os.path.normcase(path):
                matched.add(source)
                handler.on_moved(FileMovedEvent(source, path))
            else:
                handler.on_created(FileCreatedEvent(path))
        for path in gone:
            if path not in matched:
                handler.on_deleted(FileDeletedEvent(path))

    # ---------------------------------------------------------------- 目录事件
    @staticmethod
    def _invalidate_subtree(vol: _Volume, directory: str | None) -> None:
        """Use a volume reset only when even the parent cannot be resolved."""
        if not directory:
            vol.dirs.clear()
            vol.files.clear()
            vol.paths.clear()
            return
        for cache in (vol.dirs, vol.files, vol.paths):
            cache.invalidate_subtree(directory)

    def _process_dir_events(self, vol: _Volume, events: list[usn.Record]) -> None:
        handler = self._handler
        cache = vol.dirs
        check_parents: set[str] = set()
        for rec in events:
            fid = rec[FID]
            reason = rec[REASON]
            parent_path = self._dir_path(vol, rec[PARENT], include_excluded=True)
            excluded_parent = rec[PARENT] in cache.excluded
            if parent_path and not excluded_parent:
                handler.other_dir_changed(parent_path)
            if reason & _RENAME_OLD:
                old = cache.get(fid)
                visible_old = None if fid in cache.excluded else old
                vol.pending_dir_moves[fid] = (visible_old, None if excluded_parent else parent_path)
                if old or not excluded_parent:
                    self._invalidate_subtree(vol, old or parent_path)
                if len(vol.pending_dir_moves) > 1000:
                    vol.pending_dir_moves.clear()
                continue
            if reason & _CREATE and not reason & _DELETE:
                created = self._dir_path(vol, fid)
                name_changed = getattr(handler, "name_changed", None)
                if created and name_changed is not None:
                    name_changed(created)
            if reason & _DELETE:
                excluded_old = fid in cache.excluded
                old = cache.pop(fid, None)
                if old or not parent_path or (not excluded_parent and cache.evictions):
                    self._invalidate_subtree(vol, old or parent_path)
                if old and not excluded_old:
                    self._dir_removed(old)
                elif parent_path and not excluded_parent:
                    # 这个目录没被缓存过（子文件都没动过），不知道它叫什么。
                    # 递归删除时子目录事件都查不到路径，最外层的父目录一定还在，在那里对账。
                    check_parents.add(parent_path)
                continue
            if reason & _RENAME_NEW:
                pending = vol.pending_dir_moves.pop(fid, None)
                cached = cache.get(fid)
                if pending is None:
                    old, old_parent = (None if fid in cache.excluded else cached), None
                else:
                    old, old_parent = pending
                if old or cached or not excluded_parent:
                    self._invalidate_subtree(vol, old or cached or parent_path)
                cache.pop(fid, None)
                new = self._dir_path(vol, fid)
                if new and getattr(handler, "name_changed", None) is not None:
                    handler.name_changed(new)
                if old and new and os.path.normcase(old) != os.path.normcase(new):
                    self._dir_moved(old, new)
                elif old and not new:
                    self._dir_removed(old)
                elif new:
                    # 旧路径未知，或缓存里已经是新路径（同一块里文件事件先查过）
                    if old_parent:
                        self._dir_moved_from_parent(old_parent, new)
                    self._expand_subtree(new)
                elif old_parent:
                    check_parents.add(old_parent)     # 挪进了排除目录（如回收站）
        for directory in check_parents:
            self._dir_removed(directory)

    def _rows_under(self, directory: str) -> list[tuple[str, int, float]]:
        if self._known_rows is None:
            return []
        try:
            return list(self._known_rows(directory, True))[:MAX_RECONCILE_ROWS]
        except Exception:  # noqa: BLE001 对账失败不影响其余事件
            log.debug("known rows lookup failed: %s", directory, exc_info=True)
            return []

    def _dir_removed(self, directory: str) -> None:
        for path, _size, _mtime in self._rows_under(directory):
            if not os.path.exists(path):
                self._handler.on_deleted(FileDeletedEvent(path))

    def _dir_moved_from_parent(self, old_parent: str, new: str) -> None:
        """只知道旧的父目录：已消失的行按「旧父目录\\某目录\\其余」对到新目录下。"""
        prefix = len(old_parent.rstrip("\\/")) + 1
        for path, _size, _mtime in self._rows_under(old_parent):
            if os.path.exists(path):
                continue
            _first, sep, rest = path[prefix:].replace("/", os.sep).partition(os.sep)
            dest = os.path.join(new, rest) if sep and rest else ""
            if dest and os.path.exists(dest):
                self._handler.on_moved(FileMovedEvent(path, dest))
            else:
                self._handler.on_deleted(FileDeletedEvent(path))

    def _dir_moved(self, old: str, new: str) -> None:
        handler = self._handler
        if self._known_rows is not None:
            try:
                rows = list(self._known_rows(old, True))
            except Exception:  # noqa: BLE001
                log.debug("known rows lookup failed: %s", old, exc_info=True)
                rows = []
            prefix = len(old.rstrip("\\/")) + 1
            for path, _size, _mtime in rows:
                dest = os.path.join(new, path[prefix:])
                if os.path.exists(dest) and not os.path.exists(path):
                    handler.on_moved(FileMovedEvent(path, dest))
        self._expand_subtree(new)

    def _expand_subtree(self, directory: str) -> None:
        """整棵目录挪进来时流水账只记一条，里面的文件要自己展开。"""
        handler = self._handler
        name_changed = getattr(handler, "name_changed", None)
        seen = 0
        stack = [directory]
        while stack and not self._stop.is_set():
            current = stack.pop()
            handler.other_dir_changed(current)
            try:
                with os.scandir(current) as entries:
                    for entry in entries:
                        seen += 1
                        if seen > SUBTREE_WALK_LIMIT:
                            self._note_subtree_overflow(directory)
                            return
                        try:
                            is_dir = entry.is_dir(follow_symlinks=False)
                            if is_dir:
                                if handler.skip_directory(entry.path) or os.path.isjunction(entry.path):
                                    continue
                                stack.append(entry.path)
                            elif is_temporary_file(entry.name) or handler.skip_path(entry.path):
                                continue
                            if name_changed is not None:
                                name_changed(entry.path)
                            if not is_dir and handler.is_content_path(entry.path):
                                handler.on_created(FileCreatedEvent(entry.path))
                        except OSError:
                            continue
            except OSError:
                continue

    def _note_subtree_overflow(self, directory: str) -> None:
        if self._on_gap is not None:
            try:
                self._on_gap(directory, "moved directory too large to expand")
            except Exception:  # noqa: BLE001
                log.debug("usn gap callback failed", exc_info=True)
