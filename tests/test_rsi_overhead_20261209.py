"""2026-12-09 开销 RSI：热层增量记账、待机落盘沿用旧值、高频变动目录改列目录。"""
from __future__ import annotations

import os
import random
from collections import Counter
from types import SimpleNamespace

import pytest

from pptx_finder import hot_names, namestore
from pptx_finder import usn_journal as usn
from pptx_finder.versioning import usn_feed as module


# ---------------------------------------------------------------- 热层待推送计数
def _brute_pending(hot):
    return tuple(p for p, _s, _pub, pending in hot._items.values() if pending)


def test_pending_counter_matches_bruteforce_under_random_ops():
    rng = random.Random(20261209)
    hot = hot_names.HotNames(max_entries=50)
    paths = [f"C:/w/f{i}.txt" for i in range(80)] + [f"C:/w/F{i}.txt" for i in range(10)]
    for _ in range(4000):
        op = rng.random()
        if op < 0.55:
            hot.note(rng.choice(paths))
        elif op < 0.75:
            snap = hot.write_snapshot(reuse=rng.random() < 0.5)
            missing = {k for k, *_ in snap if rng.random() < 0.1}
            if rng.random() < 0.5:
                hot.note(rng.choice(paths))   # 落盘期间又被记账
            hot.mark_written(snap, missing)
        elif op < 0.9:
            snap = hot.snapshot()
            hot.drop_folded([(k, s) for k, _p, s in snap if rng.random() < 0.3])
        elif op < 0.92:
            hot.clear()
        assert hot.unpublished_paths() == _brute_pending(hot)
        assert hot.unpublished_count() == len(_brute_pending(hot))


def test_write_snapshot_marks_only_unchanged_written_entries_reusable():
    hot = hot_names.HotNames()
    hot.note("C:/a.txt")
    hot.note("C:/b.txt")
    hot.note("C:/c.txt")
    snap = hot.write_snapshot()
    assert [item[3] for item in snap] == [0, 0, 0]
    hot.mark_written(snap, {"c:\c.txt"})
    hot.note("C:/b.txt")                      # b 又变了
    reuse = {item[1]: item[3] for item in hot.write_snapshot()}
    assert reuse == {"C:/a.txt": hot_names.REUSE_FOUND, "C:/b.txt": 0,
                     "C:/c.txt": hot_names.REUSE_MISSING}
    assert all(item[3] == 0 for item in hot.write_snapshot(reuse=False))


@pytest.fixture
def data_dir(tmp_path, monkeypatch):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "data"))
    return tmp_path


def test_standby_refresh_reuses_previous_values_without_stat(data_dir, monkeypatch):
    files = []
    for i in range(50):
        f = data_dir / f"doc{i}.txt"
        f.write_text("x" * i, encoding="utf-8")
        files.append(str(f))
    hot = hot_names.HotNames()
    for f in files:
        hot.note(f)
    snap = hot.write_snapshot()
    first = hot_names.refresh_hot_layer(snap)
    assert first.count == 50 and first.changed
    hot.mark_written(snap, first.missing)

    calls = Counter()
    real = hot_names.stat_entry

    def counting(path):
        calls[path] += 1
        return real(path)

    monkeypatch.setattr(hot_names, "stat_entry", counting)
    (data_dir / "doc3.txt").write_text("changed-size", encoding="utf-8")
    hot.note(files[3])
    snap = hot.write_snapshot(reuse=True)
    res = hot_names.refresh_hot_layer(snap)
    assert sum(calls.values()) == 1 and calls[files[3]] == 1
    assert res.changed and res.count == 50
    store = namestore.open_store(namestore.HOT)
    with store:
        sizes = {store.entry(i)[0]: store.entry(i)[2] for i in range(store.count)}
    assert sizes[files[3]] == len("changed-size")
    assert sizes[files[10]] == 10

    calls.clear()
    hot.mark_written(snap, res.missing)
    unchanged = hot_names.refresh_hot_layer(hot.write_snapshot(reuse=True))
    assert not unchanged.changed and sum(calls.values()) == 0
    full = hot_names.refresh_hot_layer(hot.write_snapshot(reuse=False))
    assert not full.changed and sum(calls.values()) == 50


def test_known_missing_entries_are_not_restatted_in_standby(data_dir, monkeypatch):
    hot = hot_names.HotNames()
    gone = [str(data_dir / f"tmp{i}.log") for i in range(20)]
    for p in gone:
        hot.note(p)
    snap = hot.write_snapshot()
    res = hot_names.refresh_hot_layer(snap)
    assert len(res.missing) == 20
    hot.mark_written(snap, res.missing)
    calls = Counter()
    monkeypatch.setattr(hot_names, "stat_entry", lambda p: calls.update([p]) or None)
    res2 = hot_names.refresh_hot_layer(hot.write_snapshot(reuse=True))
    assert sum(calls.values()) == 0 and len(res2.missing) == 20
    hot.note(gone[0])                          # 同名文件又出现：重新核实
    hot_names.refresh_hot_layer(hot.write_snapshot(reuse=True))
    assert sum(calls.values()) == 1


def test_refresh_drops_hot_file_when_all_entries_are_gone(data_dir):
    f = data_dir / "gone.txt"
    f.write_text("x", encoding="utf-8")
    hot = hot_names.HotNames()
    hot.note(str(f))
    snap = hot.write_snapshot()
    hot.mark_written(snap, hot_names.refresh_hot_layer(snap).missing)
    f.unlink()
    hot.note(str(f))                       # 删除快通道：重新记账 → 不再沿用
    res = hot_names.refresh_hot_layer(hot.write_snapshot(reuse=True))
    assert res.missing and res.count == 0 and res.changed
    assert namestore.open_store(namestore.HOT) is None


# ---------------------------------------------------------------- 高频变动目录
class Journal:
    def __init__(self):
        self.paths: dict[int, str] = {}
        self.calls = Counter()

    def path_for(self, fid):
        self.calls[fid] += 1
        return self.paths.get(fid)


@pytest.fixture
def churn(tmp_path):
    changed, dirty, events, deleted = [], [], [], []
    handler = SimpleNamespace(
        name_deleted=deleted.append,
        skip_directory=lambda path: "excluded" in path,
        skip_path=lambda path: "excluded" in path,
        is_content_path=lambda path: path.endswith(".pptx"),
        name_changed=lambda p: changed.append(p) or True,
        other_dir_changed=dirty.append,
        on_created=lambda event: events.append(("created", event.src_path)),
        on_modified=lambda event: events.append(("modified", event.src_path)),
        on_moved=lambda event: events.append(("moved", event.src_path, event.dest_path)),
        on_deleted=lambda event: events.append(("deleted", event.src_path)),
    )
    feed = module.UsnFeed(handler, [], state_path=str(tmp_path / "state.json"))
    journal = Journal()
    work = tmp_path / "state"
    work.mkdir()
    journal.paths[1] = str(work)
    vol = module._Volume(journal, str(tmp_path))
    return SimpleNamespace(feed=feed, vol=vol, journal=journal, changed=changed,
                           dirty=dirty, events=events, work=work, deleted=deleted)


def test_rename_between_hidden_dirs_skips_lookup(churn):
    c = churn
    c.journal.paths[5] = "C:/excluded/objects"
    c.journal.paths[6] = "C:/excluded/objects/pack.tmp"
    c.feed._process_files(c.vol, {6: [usn.USN_REASON_RENAME_NEW_NAME | usn.USN_REASON_RENAME_OLD_NAME, 5, 5]})
    c.feed._process_files(c.vol, {6: [usn.USN_REASON_RENAME_NEW_NAME, 5, 0]})
    assert c.journal.calls[6] == 0 and not c.changed and not c.events


def test_rename_out_of_hidden_dir_still_resolves(churn):
    c = churn
    c.journal.paths[5] = "C:/excluded/tmp"
    target = c.work / "汇报.pptx"
    target.write_bytes(b"PK")
    c.journal.paths[6] = str(target)
    c.feed._process_files(c.vol, {6: [usn.USN_REASON_RENAME_NEW_NAME | usn.USN_REASON_RENAME_OLD_NAME, 1, 5]})
    assert c.journal.calls[6] == 1 and str(target) in c.changed


def test_delete_of_recent_path_notifies_name_layer(churn):
    c = churn
    f = c.work / "a.txt"
    f.write_text("x", encoding="utf-8")
    c.journal.paths[7] = str(f)
    c.feed._process_files(c.vol, {7: [usn.USN_REASON_FILE_CREATE, 1, 0]})
    c.changed.clear()
    c.feed._process_files(c.vol, {7: [usn.USN_REASON_FILE_DELETE, 1, 0]})
    # R4：删除走专用链路，不再当「新文件」记进热层
    assert c.changed == [] and c.deleted == [str(f)]


# ---------------------------------------------------------------- 本轮已删除编号免反查
class BatchJournal:
    """两块记录：第一块在临时目录 10 里建文件 11；第二块删掉文件 11 和目录 10。"""

    def __init__(self, fail_second=False):
        D = usn.FILE_ATTRIBUTE_DIRECTORY
        self.chunks = [
            (200, [(10, 1, 101, 0, usn.USN_REASON_FILE_CREATE, D),
                   (11, 10, 102, 0, usn.USN_REASON_FILE_CREATE, 0),
                   (12, 1, 103, 0, usn.USN_REASON_FILE_CREATE, 0)]),
            (300, [(11, 10, 201, 0, usn.USN_REASON_FILE_DELETE, 0),
                   (10, 1, 202, 0, usn.USN_REASON_FILE_DELETE, D)]),
        ]
        self.fail_second = fail_second
        self.calls = Counter()
        self.paths = {1: "C:/work", 12: "C:/work/keep.txt"}

    def query(self):
        return usn.JournalInfo(7, 0, 300, 1 << 20)

    def read(self, start, journal_id):
        for i, (nxt, recs) in enumerate(self.chunks):
            prev = 100 if i == 0 else self.chunks[i - 1][0]
            if start == prev:
                if i == 1 and self.fail_second:
                    raise usn.UsnContinuityLost("boom")
                return nxt, list(recs)
        return start, []

    def path_for(self, fid):
        self.calls[fid] += 1
        return self.paths.get(fid)


def _batch_feed(tmp_path, journal):
    changed = []
    handler = SimpleNamespace(
        skip_directory=lambda path: False, skip_path=lambda path: False,
        is_content_path=lambda path: path.endswith(".pptx"),
        name_changed=lambda p: changed.append(p) or True,
        other_dir_changed=lambda d: None,
        on_created=lambda e: None, on_modified=lambda e: None,
        on_moved=lambda e: None, on_deleted=lambda e: None,
    )
    feed = module.UsnFeed(handler, [], state_path=str(tmp_path / "state.json"))
    vol = module._Volume(journal, "C:/")
    vol.journal_id, vol.cursor = 7, 100
    return feed, vol, changed


def test_ids_deleted_later_in_same_poll_are_never_looked_up(tmp_path):
    journal = BatchJournal()
    feed, vol, changed = _batch_feed(tmp_path, journal)
    feed._poll(vol)
    assert journal.calls[10] == 0 and journal.calls[11] == 0
    assert vol.lookups_skipped >= 1 and vol.cursor == 300
    assert changed == ["C:/work/keep.txt"]           # 活着的新文件照常进热层
    assert vol.gone == frozenset()


def test_read_error_mid_poll_still_processes_earlier_chunks(tmp_path):
    journal = BatchJournal(fail_second=True)
    feed, vol, changed = _batch_feed(tmp_path, journal)
    with pytest.raises(usn.UsnContinuityLost):
        feed._poll(vol)
    assert vol.cursor == 200 and changed == ["C:/work/keep.txt"]
