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
from .path_policy import IndexPathPolicy, is_temporary_file

log = logging.getLogger(__name__)
_clean_overlay = None


def _metadata(path, size, mtime, is_dir):
    # Match NameStoreBuilder's on-disk representation without changing images,
    # search precision, path spelling, or the full-file index population.
    return (path, 0 if is_dir else max(0, min(int(size), namestore.SIZE_CAP)),
            max(0, min(int(mtime), 0xFFFFFFFF)), bool(is_dir))


def _directory_delta(directory, *, baseline, snapshot_at, full_dir_max, policy, strict=True):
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
            except OSError:
                if strict:
                    raise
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
                "overflowed": False, "evicted": 0, "hot_folded": folded, "unchanged": True}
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
    totals = {"added": 0, "dirs": 0, "overflowed": False, "evicted": 0, "hot_folded": []}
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
        latest = {}
        dirty = {os.path.normcase(os.path.abspath(d)) for d in dirs}
        hot_keys = {key for key, _path, _seq in hot}

        for key, path, seq in hot:
            try:
                item = hot_names.stat_entry(path)
            except hot_names.StatUnavailable:
                continue
            if item is not None:
                p, size, mtime, is_dir = item
                if policy is None or not policy.skip(p, is_dir=is_dir):
                    if key not in latest and len(latest) >= max_entries:
                        totals["overflowed"] = True
                        continue
                    latest[key] = _metadata(p, size, mtime, is_dir)
            totals["hot_folded"].append((key, seq))

        for directory in dirs:
            try:
                for key, record in _directory_delta(
                    directory, baseline=baseline, snapshot_at=snapshot_at,
                    full_dir_max=full_dir_max, policy=policy, strict=False,
                ):
                    if key in latest:
                        continue
                    if len(latest) >= max_entries:
                        totals["overflowed"] = True
                        break
                    latest[key] = record
                totals["dirs"] += 1
            except OSError:
                continue
        if previous is not None:
            # Entries are serialized oldest first so the next batch can
            # drop exactly the oldest history when new rows take its slots.
            remaining = max_entries - len(latest)
            eligible = array("I")
            seen = set()
            for i, path, _size, _mtime, _is_dir in previous.iter_inventory_entries(policy):
                key = os.path.normcase(path)
                if (key in latest or key in hot_keys or key in seen
                        or os.path.normcase(os.path.dirname(path)) in dirty):
                    continue
                seen.add(key)
                eligible.append(i)
            del seen
            totals["evicted"] = max(0, len(eligible) - remaining)
            for i in islice(eligible, totals["evicted"], None):
                path, _name, size, mtime, is_dir = previous.entry(i)
                builder.add_folded(path, size, mtime, is_dir, previous.norm_name(i))
        for path, size, mtime, is_dir in latest.values():
            if is_dir:
                builder.add_dir(path, mtime)
            else:
                builder.add(path, size, mtime)
        totals["added"] = len(latest)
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
