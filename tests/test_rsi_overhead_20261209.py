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
    snap = hot.write_snapshot()
    assert [item[3] for item in snap] == [False, False]
    hot.mark_written(snap)
    hot.note("C:/b.txt")                      # b 又变了
    reuse = {item[1]: item[3] for item in hot.write_snapshot()}
    assert reuse == {"C:/a.txt": True, "C:/b.txt": False}
    assert all(not item[3] for item in hot.write_snapshot(reuse=False))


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
    changed, dirty, events = [], [], []
    handler = SimpleNamespace(
        skip_directory=lambda path: False,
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
                           dirty=dirty, events=events, work=work)


def _file_calls(c):
    return sum(n for fid, n in c.journal.calls.items() if fid != 1)   # 1 是父目录


def _atomic_save(c, fid, name, body):
    """模拟「写临时文件再改名」：每次一个新文件编号。"""
    target = c.work / name
    target.write_text(body, encoding="utf-8")
    c.journal.paths[fid] = str(target)
    c.feed._process_files(c.vol, {fid: [usn.USN_REASON_FILE_CREATE | usn.USN_REASON_RENAME_NEW_NAME, 1, 0]})


def test_churny_small_dir_switches_to_listing_and_keeps_names_fresh(churn):
    c = churn
    fid = 100
    for i in range(module.CHURN_MIN_RESOLVES):
        _atomic_save(c, fid, "desk.json", f"v{i}")
        fid += 1
    resolved = _file_calls(c)
    assert resolved == module.CHURN_MIN_RESOLVES
    # 第一次走列表只建基线（退回逐个反查），之后不再反查
    _atomic_save(c, fid, "desk.json", "baseline"); fid += 1
    before = _file_calls(c)
    c.changed.clear()
    for i in range(200):
        _atomic_save(c, fid, "desk.json", f"after-{i:04d}")
        fid += 1
    assert _file_calls(c) == before          # 0 次反查
    assert c.vol.churn_saved == 200
    assert c.changed and set(c.changed) == {str(c.work / "desk.json")}
    # 新出现的名字立刻进热层
    _atomic_save(c, fid, "brand-new.log", "hello"); fid += 1
    assert c.changed[-1] == str(c.work / "brand-new.log")


def test_content_file_in_churny_dir_falls_back_and_blocks_listing(churn):
    c = churn
    fid = 100
    for i in range(module.CHURN_MIN_RESOLVES + 2):
        _atomic_save(c, fid, "desk.json", f"v{i}")
        fid += 1
    assert c.vol.listings
    deck = c.work / "汇报.pptx"
    deck.write_bytes(b"PK")
    c.journal.paths[fid] = str(deck)
    c.events.clear()
    c.feed._process_files(c.vol, {fid: [usn.USN_REASON_FILE_CREATE, 1, 0]})
    assert ("created", str(deck)) in c.events                # 内容语义不变
    assert c.journal.calls[fid] == 1
    key = os.path.normcase(str(c.work))
    assert key in c.vol.churn_blocked and key not in c.vol.listings
    before = _file_calls(c)
    _atomic_save(c, fid + 1, "desk.json", "later")
    assert _file_calls(c) == before + 1        # 本次运行不再走列表


def test_quiet_dir_never_uses_listing(churn):
    c = churn
    for fid in range(100, 110):
        _atomic_save(c, fid, f"f{fid}.txt", "x")
    assert not c.vol.listings and c.vol.churn_listed == 0
    assert _file_calls(c) == 10


def test_delete_of_recent_path_notifies_name_layer(churn):
    c = churn
    f = c.work / "a.txt"
    f.write_text("x", encoding="utf-8")
    c.journal.paths[7] = str(f)
    c.feed._process_files(c.vol, {7: [usn.USN_REASON_FILE_CREATE, 1, 0]})
    c.changed.clear()
    c.feed._process_files(c.vol, {7: [usn.USN_REASON_FILE_DELETE, 1, 0]})
    assert c.changed == [str(f)]
