"""Cheap equality check before rewriting the entire live filename overlay.

Only direct children of dirty directories and explicitly hot paths can change.
Compare that small slice first; a real delta still uses the existing rebuild.
"""
from __future__ import annotations

import logging
import os
from array import array
from itertools import chain, islice

from . import hot_names, namestore
from .config import ext_path
from .path_policy import IndexPathPolicy, is_temporary_file

log = logging.getLogger(__name__)
_clean_overlay = None


def _metadata(path, size, mtime, is_dir):
    # Match NameStoreBuilder's on-disk representation without changing images,
    # search precision, path spelling, or the full-file index population.
    return (path, 0 if is_dir else max(0, min(int(size), namestore.SIZE_CAP)),
            max(0, min(int(mtime), 0xFFFFFFFF)), bool(is_dir))


def _directory_delta(
    directory,
    *,
    baseline,
    snapshot_at,
    full_dir_max,
    policy,
    strict=True,
    unreadable_keys: set[str] | None = None,
):
    """One scandir, with bounded lookahead to detect a large directory."""
    with os.scandir(directory) as entries:
        head = list(islice(entries, full_dir_max + 1)) if snapshot_at else ()
        large = len(head) > full_dir_max
        for entry in chain(head, entries):
            if is_temporary_file(entry.name):
                continue
            try:
                is_dir = entry.is_dir(follow_symlinks=False)
                if policy is not None and policy.skip(entry.path, is_dir=is_dir):
                    continue
                st = entry.stat()
            except FileNotFoundError:
                continue
            except OSError:
                if strict:
                    raise
                if unreadable_keys is not None:
                    unreadable_keys.add(os.path.normcase(entry.path))
                continue
            if large and max(st.st_mtime, st.st_ctime) < snapshot_at - 120:
                continue
            key = os.path.normcase(entry.path)
            size = 0 if is_dir else int(st.st_size)
            base = baseline.get(key)
            if base is not None and (int(base[2]), int(base[3]), bool(base[4])) == (
                    size, int(st.st_mtime), is_dir):
                continue
            yield key, _metadata(entry.path, size, st.st_mtime, is_dir)


def unchanged_overlay(dirs, hot, *, baseline, snapshot_at, full_dir_max, policy=None):
    """Return no-op totals, or None when the normal rebuild remains necessary."""
    global _clean_overlay
    previous = namestore.open_store(namestore.OVERLAY)
    if previous is None:
        return None
    dirty_keys = {os.path.normcase(os.path.abspath(str(path))) for path in dirs}
    hot_keys = {key for key, _path, _seq in hot}
    related_dirs = set(dirs)
    related_dirs.update(os.path.dirname(path) for _key, path, _seq in hot)
    try:
        if policy is not None:
            clean_key = (previous.path, policy.cache_key())
            if _clean_overlay != clean_key:
                if sum(1 for _ in previous.iter_inventory_entries(policy)) != previous.count:
                    return None
                _clean_overlay = clean_key
        old = previous.entries_for_directories(related_dirs)
        prior = {
            key: _metadata(row[0], row[2], row[3], row[4])
            for key, row in old.items()
            if os.path.normcase(os.path.dirname(row[0])) in dirty_keys or key in hot_keys
        }
        expected = {}
        folded = []
        for key, path, seq in hot:
            try:
                item = hot_names.stat_entry(path)
            except hot_names.StatUnavailable:
                # Keep the original retry and replacement behavior on unknown
                # state. Never acknowledge a hot entry we could not inspect.
                return None
            if item is not None:
                p, size, mtime, is_dir = item
                if policy is None or not policy.skip(p, is_dir=is_dir):
                    expected[key] = _metadata(p, size, mtime, is_dir)
            folded.append((key, seq))
        checked = 0
        for directory in dirs:
            try:
                for key, metadata in _directory_delta(
                    directory, baseline=baseline, snapshot_at=snapshot_at,
                    full_dir_max=full_dir_max, policy=policy,
                ):
                    expected.setdefault(key, metadata)
                    if len(expected) > len(prior):
                        return None
            except OSError:
                return None
            checked += 1
        if prior != expected:
            return None
        return {"added": 0, "dirs": checked, "entries": previous.count,
                "overflowed": False, "evicted": 0, "evicted_uncovered": 0,
                "hot_folded": folded, "unchanged": True}
    finally:
        previous.close()


def reconcile_overlay(dirs, hot=(), *, index_roots=None, max_entries=200_000,
                      baseline_max_records=15_000_000, full_dir_max=200):
    """Merge the latest paths and dirty directories into a bounded filename layer.

    The caller serializes invocations with the existing inventory task. An empty
    batch can remove excluded legacy entries before the next full scan.
    """
    global _clean_overlay
    hot = tuple(hot)
    policy = IndexPathPolicy(index_roots) if index_roots else None
    if policy is not None:
        dirs = tuple(d for d in dirs if not policy.skip(d, is_dir=True))
    totals = {
        "added": 0, "dirs": 0, "overflowed": False,
        "evicted": 0, "evicted_uncovered": 0, "hot_folded": [],
    }
    builder = None
    previous = None
    try:
        baseline = {}
        snapshot_at = 0
        header = namestore.peek_header(namestore.MAIN)
        if header is not None and header[0] > baseline_max_records:
            snapshot_at = header[1]
        elif header is not None and dirs:
            main = namestore.open_store(namestore.MAIN)
            if main is not None:
                with main:
                    baseline = main.entries_for_directories(dirs)
        try:
            unchanged = unchanged_overlay(dirs, hot, baseline=baseline, snapshot_at=snapshot_at,
                                          full_dir_max=full_dir_max, policy=policy)
        except Exception:  # noqa: BLE001 The fast path must never suppress a real update.
            log.debug("overlay equality check failed", exc_info=True)
            unchanged = None
        if unchanged is not None:
            return unchanged

        previous = namestore.open_store(namestore.OVERLAY)
        if previous is None and not dirs and not hot:
            return {**totals, "entries": 0, "unchanged": True}
        builder = namestore.NameStoreBuilder()
        hot_latest = {}
        dir_latest = {}
        completed_dirty: set[str] = set()
        unreadable_in_dirty: set[str] = set()
        hot_resolved_keys: set[str] = set()

        for key, path, seq in hot:
            try:
                item = hot_names.stat_entry(path)
            except hot_names.StatUnavailable:
                continue
            hot_resolved_keys.add(key)
            if item is not None:
                p, size, mtime, is_dir = item
                if policy is None or not policy.skip(p, is_dir=is_dir):
                    if key not in hot_latest and len(hot_latest) >= max_entries:
                        totals["overflowed"] = True
                        continue
                    hot_latest[key] = _metadata(p, size, mtime, is_dir)
            totals["hot_folded"].append((key, seq))

        for directory in dirs:
            truncated_dir = False
            try:
                for key, record in _directory_delta(
                    directory, baseline=baseline, snapshot_at=snapshot_at,
                    full_dir_max=full_dir_max, policy=policy, strict=False,
                    unreadable_keys=unreadable_in_dirty,
                ):
                    if key in hot_latest or key in dir_latest:
                        continue
                    if len(hot_latest) + len(dir_latest) >= max_entries:
                        totals["overflowed"] = True
                        truncated_dir = True
                        break
                    dir_latest[key] = record
                totals["dirs"] += 1
                if not truncated_dir:
                    completed_dirty.add(os.path.normcase(os.path.abspath(directory)))
                else:
                    break
            except OSError:
                continue
        if previous is not None:
            # Entries are serialized oldest first so the next batch can
            # drop exactly the oldest history when new rows take its slots.
            eligible = array("I")
            seen = set()
            dir_reverified_keys: set[str] = set()
            for i, path, _size, _mtime, _is_dir in previous.iter_inventory_entries(policy):
                key = os.path.normcase(path)
                if key in dir_latest and key not in hot_latest and key not in hot_resolved_keys:
                    dir_reverified_keys.add(key)
                in_completed_dirty = (
                    os.path.normcase(os.path.dirname(path)) in completed_dirty
                    and key not in unreadable_in_dirty
                )
                if (key in hot_latest or key in dir_latest or key in hot_resolved_keys
                        or key in seen or in_completed_dirty):
                    continue
                seen.add(key)
                eligible.append(i)
            del seen
            need_drop = max(0, len(hot_latest) + len(dir_latest) + len(eligible) - max_entries)
            if need_drop == 0:
                totals["evicted"] = 0
                for i in eligible:
                    path, _name, size, mtime, is_dir = previous.entry(i)
                    builder.add_folded(path, size, mtime, is_dir, previous.norm_name(i))
            else:
                # 1) 先在全量 eligible 上按 4096 块分批用紧凑目录映射筛出「主索引已覆盖」条目（纯内存、零磁盘 stat）；
                # 2) 若仍不足 need_drop，在有界本地窗口（<=8192）内淘汰磁盘已不存在条目（跳过 UNC 远程路径）；
                # 3) 若仍有缺口且存在批量脏目录新增 dir_latest，优先裁剪 dir_latest 溢出部分，绝不让单个脏目录
                #    批量灌入把 previous 中未入主索引的存活旧孤本挤丢；
                # 4) 仅当显式 hot_latest + 存活孤本总和仍超 max_entries 时，才 FIFO 淘汰最老孤本并置 overflowed=True。
                drop_positions: set[int] = set()
                covered_positions: set[int] = set()
                cached_paths: dict[int, str] = {}
                if header is not None and header[0] <= baseline_max_records and len(eligible) > 0:
                    main = namestore.open_store(namestore.MAIN)
                    if main is not None:
                        with main:
                            chunk_step = 4096
                            for start in range(0, len(eligible), chunk_step):
                                if len(drop_positions) >= need_drop:
                                    break
                                stop = min(len(eligible), start + chunk_step)
                                chunk_paths = []
                                chunk_dirs = set()
                                for pos in range(start, stop):
                                    p = previous.entry(eligible[pos])[0]
                                    cached_paths[pos] = p
                                    chunk_paths.append((pos, p))
                                    parent = os.path.dirname(p)
                                    if parent:
                                        chunk_dirs.add(parent)
                                if not chunk_dirs:
                                    continue
                                covered = set(main.entries_for_directories(chunk_dirs))
                                if not covered:
                                    continue
                                for pos, p in chunk_paths:
                                    if os.path.normcase(p) in covered:
                                        covered_positions.add(pos)
                                        if len(drop_positions) < need_drop:
                                            drop_positions.add(pos)
                protected_positions: set[int] = set()
                if len(drop_positions) < need_drop:
                    # 8192 次有界 lstat 拆分为「队首最老窗口 4096 + 队尾最新窗口反向剩余预算（>=4096）」，
                    # 既能就近清理最老死项、对 <=8192 规模实现 100% 全覆盖，又能双向保护队首与队尾新近区（如 tail-64）存活孤本；
                    # 同时限制单轮最多访问 32768 个槽位，防止全 UNC/全离线极端层遍历 20 万路径。
                    n_elig = len(eligible)
                    mid_elig = (n_elig + 1) // 2
                    lstat_budget = 8192
                    head_lstat_cap = 4096
                    lstat_calls = 0
                    mounted_drives: dict[str, bool] = {}

                    def _probe_span(positions, call_cap: int, visit_cap: int) -> None:
                        nonlocal lstat_calls
                        visits = 0
                        for pos in positions:
                            if (
                                len(drop_positions) >= need_drop
                                or lstat_calls >= call_cap
                                or visits >= visit_cap
                            ):
                                break
                            if pos in drop_positions or pos in protected_positions:
                                continue
                            visits += 1
                            p = cached_paths.get(pos)
                            if p is None:
                                p = previous.entry(eligible[pos])[0]
                                cached_paths[pos] = p
                            if p.startswith("\\\\"):
                                protected_positions.add(pos)
                                continue
                            drive, _ = os.path.splitdrive(p)
                            if drive:
                                dkey = os.path.normcase(drive)
                                mounted = mounted_drives.get(dkey)
                                if mounted is None:
                                    try:
                                        mounted = os.path.isdir(drive + os.sep)
                                    except OSError:
                                        mounted = False
                                    mounted_drives[dkey] = mounted
                                if not mounted:
                                    # 临时拔出/离线的本地卷绝不当成已删除文件静默淘汰
                                    protected_positions.add(pos)
                                    continue
                            lstat_calls += 1
                            try:
                                os.lstat(ext_path(p))
                            except (FileNotFoundError, ValueError):
                                drop_positions.add(pos)
                            except OSError as exc:
                                # WinError 123 无效文件名可直接淘汰；PermissionError / 共享锁等保留不误删
                                if getattr(exc, "winerror", None) == 123:
                                    drop_positions.add(pos)
                                else:
                                    protected_positions.add(pos)
                            else:
                                protected_positions.add(pos)

                    _probe_span(range(0, mid_elig), head_lstat_cap, 16384)
                    if len(drop_positions) < need_drop and lstat_calls < lstat_budget:
                        _probe_span(
                            range(n_elig - 1, mid_elig - 1, -1), lstat_budget, 16384
                        )
                if len(drop_positions) < need_drop and dir_latest:
                    gap = need_drop - len(drop_positions)
                    net_new_keys = [
                        k for k in reversed(dir_latest) if k not in dir_reverified_keys
                    ]
                    trimmed = 0
                    for k in net_new_keys[:gap]:
                        del dir_latest[k]
                        trimmed += 1
                    if trimmed > 0:
                        totals["overflowed"] = True
                        need_drop -= trimmed
                evicted_uncovered = 0
                if len(drop_positions) < need_drop:
                    # 优先淘汰尚未经 lstat 证实存在的未探测槽位（保守计入 evicted_uncovered 触发后台校准），
                    # 绝不先淘汰已被 lstat 证实存活或受离线/权限保护的条目；仅当未探测槽位耗尽后才回退至 protected_positions。
                    for prefer_unprotected in (True, False):
                        if len(drop_positions) >= need_drop:
                            break
                        for pos in range(len(eligible)):
                            if len(drop_positions) >= need_drop:
                                break
                            if pos in drop_positions:
                                continue
                            if prefer_unprotected and pos in protected_positions:
                                continue
                            drop_positions.add(pos)
                            if pos not in covered_positions:
                                evicted_uncovered += 1
                del cached_paths
                totals["evicted"] = len(drop_positions)
                totals["evicted_uncovered"] = evicted_uncovered
                if evicted_uncovered > 0:
                    totals["overflowed"] = True
                log.info(
                    "overlay evicted %d entries (%d uncovered; overflowed=%s)",
                    totals["evicted"], evicted_uncovered, totals["overflowed"],
                )
                for pos, i in enumerate(eligible):
                    if pos in drop_positions:
                        continue
                    path, _name, size, mtime, is_dir = previous.entry(i)
                    builder.add_folded(path, size, mtime, is_dir, previous.norm_name(i))
        for store_dict in (hot_latest, dir_latest):
            for path, size, mtime, is_dir in store_dict.values():
                if is_dir:
                    builder.add_dir(path, mtime)
                else:
                    builder.add(path, size, mtime)
        totals["added"] = len(hot_latest) + len(dir_latest)
        path = builder.write(kind=namestore.OVERLAY)
        if policy is not None:
            _clean_overlay = (path, policy.cache_key())
        totals["entries"] = len(builder)
    except Exception as exc:  # noqa: BLE001 Keep uncommitted hot entries available to search.
        log.warning("overlay rebuild failed", exc_info=True)
        totals["error"] = f"{type(exc).__name__}: {exc}"
        totals["hot_folded"] = []
    finally:
        if previous is not None:
            previous.close()
        if builder is not None:
            builder.close()
    return totals
