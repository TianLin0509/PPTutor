"""「刚变过的文件」热层：Everything 式逐条记账，新文件秒级可搜。

为什么需要第三层（全量 names + 增量 overlay 之外）：
  增量层按「脏目录」整目录重列、再把整份增量层重写一遍。开发机上会话记录、
  浏览器缓存、worktree 一分钟能弄脏几百个目录，于是
    ① 脏目录集合 2 万封顶，满了就不再收——之后新建的文件要等次日全盘扫描；
    ② 增量层涨到十几万条后每轮要 70 多秒，用户刚存的目录排在 churn 后面；
    ③ 全盘扫描进行中（每天一次，15~30 分钟）增量层整轮暂停。
  2026-11-21 真机实测：新建的 txt/xlsx/md 5 分钟后仍搜不到。

Everything 的做法是拿到变更日志里的每一条记录就直接改内存索引，与目录大小无关。
这里照搬这个思路：流水账/目录监听报上来的**每个文件路径**直接记进一个小字典，
1 秒防抖后把这几十、几百条单独写成一份小索引（毫秒级），搜索时与另外两层一起扫。
下一轮增量层对账会把它们并进去，热层随即清空，所以它始终很小。
"""
from __future__ import annotations

import os
import stat
from collections import OrderedDict
from dataclasses import dataclass

from . import namestore
from .path_policy import IndexPathPolicy, is_temporary_file

#: 热层条目上限。正常情况下每轮增量对账都会把它清空，只有增量层也满了才会涨到这里；
#: 超出时丢最早的（它们已经等了最久，下次全盘扫描会收进来）。
HOT_MAX_ENTRIES = 50_000


REUSE_FOUND = 1
REUSE_MISSING = 2


class HotNames:
    """主线程使用：note() 必须 O(1)。"""

    def __init__(self, max_entries: int = HOT_MAX_ENTRIES) -> None:
        # key -> (path, seq, published_on_disk, memory_overlay_pending)
        self._items: OrderedDict[str, tuple[str, int, bool, bool]] = OrderedDict()
        # 「内存热层待推送」的键，按最近记账顺序排列（与 _items 中 mem_pending=True 的条目
        # 一一对应）。主线程每 0.3 秒一批都要问待推送数量和路径：原来每次把最多 5 万条
        # 整个过一遍，2026-12-09 真机剖析占主线程约 10% 采样；单独维护后降为 O(待推送数)。
        self._pending: OrderedDict[str, None] = OrderedDict()
        # 键 -> 上次确认落盘时的记账序号。之后没再被记账（序号没变）的条目，下一次落盘
        # 直接沿用上一份 HOT 文件里的大小/时间，不再逐条 stat：待机态热层能涨到几万条，
        # 原来每次落盘都整份 stat 一遍（2026-12-09 真机剖析占后台约 2% 核）。
        # 值为 (序号, 上次是否找到)。上次落盘时已确认不存在、之后没再记账的条目，
        # 下次落盘直接按「不存在」处理（Agent 的临时文件建完即删，这类条目很多）。
        self._written_seq: dict[str, tuple[int, bool]] = {}
        self._seq = 0
        self._max = max(1, int(max_entries))
        self.evicted = 0
        self.needs_disk_cleanup = False

    def __len__(self) -> int:
        return len(self._items)

    def note(self, path: str) -> bool:
        """Record every change; return whether the name still needs publishing."""
        if not path or is_temporary_file(os.path.basename(path)):
            return False
        key = os.path.normcase(path)
        previous = self._items.get(key)
        published = previous is not None and previous[2] and previous[0] == path
        mem_pending = (previous[3] if previous is not None and previous[0] == path else False) or (not published)
        self._seq += 1
        if key in self._items:
            self._items.move_to_end(key)
        self._items[key] = (path, self._seq, published, mem_pending)
        self._sync_pending(key, mem_pending, move_to_end=True)
        while len(self._items) > self._max:
            old_key, _old = self._items.popitem(last=False)
            self._pending.pop(old_key, None)
            self._written_seq.pop(old_key, None)
            self.evicted += 1
        return not published

    def note_deleted(self, path: str) -> tuple[bool, bool]:
        """流水账报告这个路径被删了。返回 (内存待推送集合变了, 需要落盘复核)。

        只处理热层里还记着的条目：已并入增量层（不在热层）的文件交给目录对账，
        绝不能当「新文件」重新记一笔——那会挤掉真正的新文件、击穿待机合批
        （Antigravity 12-09 R4）。没落过盘的直接摘掉；落过盘的推进序号，
        下次落盘会重新 stat、发现不存在后从 HOT 文件撤下，但不进内存待推送。
        """
        if not path:
            return False, False
        key = os.path.normcase(path)
        current = self._items.get(key)
        if current is None:
            return False, False
        was_pending = key in self._pending
        if not current[2]:
            del self._items[key]
            self._pending.pop(key, None)
            self._written_seq.pop(key, None)
            return was_pending, False
        self._seq += 1
        self._items[key] = (current[0], self._seq, True, False)
        self._pending.pop(key, None)
        self._written_seq.pop(key, None)
        return was_pending, True

    def mark_written(self, snapshot, missing=()) -> bool:
        """Acknowledge names only after a successful background publication."""
        missing = set(missing)
        retry = False
        for item in snapshot:
            key, path, seq = item[0], item[1], item[2]
            current = self._items.get(key)
            if current is not None and current[0] == path:
                published = key not in missing
                still_pending = current[3] if current[1] != seq else False
                self._items[key] = (current[0], current[1], published, still_pending)
                self._sync_pending(key, still_pending)
                if current[1] == seq:
                    self._written_seq[key] = (seq, published)
                else:
                    self._written_seq.pop(key, None)
                retry = retry or (not published and current[1] != seq)
        return retry

    def snapshot(self) -> tuple[tuple[str, str, int], ...]:
        """(归一化键, 路径, 记账序号)。交给后台线程，不共享可变状态。"""
        return tuple((k, p, s) for k, (p, s, _published, _mem) in self._items.items())

    def write_snapshot(self, *, reuse: bool = True) -> tuple[tuple[str, str, int, int], ...]:
        """落盘用快照：(键, 路径, 序号, 沿用方式)。

        沿用方式：0 = 重新 stat；REUSE_FOUND = 沿用上次落盘的大小/时间；
        REUSE_MISSING = 上次已确认不存在。只有上次落盘后没再记账（序号没变）的条目才沿用。
        reuse=False 时全部重新 stat（前台节拍用它：删掉的文件几秒内就从热层消失）。
        """
        if not reuse:
            return tuple((k, p, s, 0)
                         for k, (p, s, _published, _mem) in self._items.items())
        written = self._written_seq
        out = []
        for k, (p, s, _published, _mem) in self._items.items():
            last = written.get(k)
            mode = 0
            if last is not None and last[0] == s:
                mode = REUSE_FOUND if last[1] else REUSE_MISSING
            out.append((k, p, s, mode))
        return tuple(out)

    def _sync_pending(self, key: str, pending: bool, *, move_to_end: bool = False) -> None:
        if pending:
            if key in self._pending:
                if move_to_end:
                    self._pending.move_to_end(key)
            else:
                self._pending[key] = None
        else:
            self._pending.pop(key, None)

    def unpublished_paths(self) -> tuple[str, ...]:
        """尚未确认落盘（或并入增量层）的路径快照，随淘汰/清空自动同步不残留。"""
        items = self._items
        return tuple(items[k][0] for k in self._pending)

    def unpublished_count(self) -> int:
        return len(self._pending)

    def drop_folded(self, folded) -> int:
        """增量层已收下的条目从热层撤掉；期间又被改过的（序号变了）保留。"""
        removed = 0
        for key, seq in folded:
            cur = self._items.get(key)
            if cur is not None and cur[1] == seq:
                del self._items[key]
                self._pending.pop(key, None)
                self._written_seq.pop(key, None)
                removed += 1
        return removed

    def clear(self) -> None:
        self._items.clear()
        self._pending.clear()
        self._written_seq.clear()

    def restore_from_disk(self, *, index_roots=None) -> int:
        """启动时接上上次没来得及并入增量层的热层条目，否则第一次重写会把它们覆盖掉。"""
        store = namestore.open_store(namestore.HOT)
        if store is None:
            return 0
        try:
            policy = IndexPathPolicy(index_roots) if index_roots else None
            count = 0
            for _i, path, _size, _mtime, _is_dir in store.iter_inventory_entries(policy):
                self.note(path)
                count += 1
            self.mark_written(self.snapshot())
            self.needs_disk_cleanup = count != store.count
            return count
        finally:
            store.close()


class StatUnavailable(OSError):
    """文件还在但暂时读不到（共享冲突、权限）：调用方保留条目，下次再试。"""


def stat_entry(path: str):
    """返回 (path, size, mtime, is_dir)；确定已不存在返回 None；暂时读不到抛 StatUnavailable。"""
    try:
        st = os.stat(path)
    except (FileNotFoundError, NotADirectoryError):
        return None
    except OSError as exc:
        raise StatUnavailable(str(exc)) from exc
    is_dir = stat.S_ISDIR(st.st_mode)
    return path, 0 if is_dir else int(st.st_size), st.st_mtime, is_dir


@dataclass(frozen=True)
class HotWriteResult:
    count: int
    changed: bool
    missing: tuple[str, ...] = ()


def refresh_hot_layer(snapshot) -> HotWriteResult:
    """Stat the snapshot, publishing only when the searchable values change.

    快照条目可以是 (键, 路径, 序号) 或带第 4 项「可沿用」的 (键, 路径, 序号, reuse)。
    reuse 为真且上一份 HOT 文件里有同一路径时，直接沿用其大小/时间，不再 stat。
    """
    store = namestore.open_store(namestore.HOT)
    previous = None
    try:
        if store is not None:
            previous = {entry[0]: entry[2:]
                        for entry in (store.entry(i) for i in range(store.count))}
        entries = []
        missing = []
        for item in snapshot:
            key, path = item[0], item[1]
            reuse = item[3] if len(item) > 3 else 0
            entry = None
            if reuse == REUSE_MISSING:
                missing.append(key)
                continue
            if reuse and previous is not None:
                old = previous.get(path)
                if old is not None:
                    size, mtime, is_dir = old
                    entries.append((path, size, mtime, is_dir))
                    continue
            try:
                entry = stat_entry(path)
            except StatUnavailable:
                entry = (path, 0, 0.0, False)
            if entry is not None:
                p, size, mtime, is_dir = entry
                entries.append((p, size, int(mtime), is_dir))
            else:
                missing.append(key)
        if previous is not None and store.count == len(entries):
            remaining = dict(previous)
            if (all(remaining.pop(p, None) == (size, mtime, is_dir)
                    for p, size, mtime, is_dir in entries) and not remaining):
                return HotWriteResult(len(entries), False, tuple(missing))
    finally:
        if store is not None:
            store.close()
    if store is None and not entries:
        return HotWriteResult(0, False, tuple(missing))
    builder = namestore.NameStoreBuilder()
    try:
        for p, size, mtime, is_dir in entries:
            if is_dir:
                builder.add_dir(p, mtime)
            else:
                builder.add(p, size, mtime)
        if entries:
            builder.write(kind=namestore.HOT)
        else:
            namestore.discard(namestore.HOT)
        return HotWriteResult(len(entries), True, tuple(missing))
    finally:
        builder.close()


def write_hot_layer(snapshot) -> int:
    """兼容同步调用：返回热层有效条目数。"""
    return refresh_hot_layer(snapshot).count
