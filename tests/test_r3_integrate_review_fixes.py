from __future__ import annotations

import tempfile
import time

from pptx_finder import db, hot_names, namestore, search, search_relax, text_tokenize
from pptx_finder.ui import search_worker


def test_hot_names_eviction_clears_unpublished_overlay_paths():
    """P1-1: HotNames eviction must never strand evicted paths in unpublished_paths()."""
    hot = hot_names.HotNames(max_entries=100)
    for batch in range(2):
        for i in range(120):
            hot.note(f"D:/churn/b{batch}-f{i}.txt")
        snap = hot.snapshot()
        assert len(snap) == 100
        hot.mark_written(snap)
        assert hot.unpublished_paths() == ()
        assert hot.unpublished_count() == 0


def test_warm_path_keys_aborts_promptly_when_cancelled(tmp_path):
    """P1-2: Prewarming a large overlay must yield within milliseconds on stop/request."""
    dest = tmp_path / "overlay-large.idx"
    builder = namestore.NameStoreBuilder()
    try:
        for i in range(20_000):
            builder.add(str(tmp_path / f"dir{i % 50}" / f"item-{i}.txt"), 10, 1000)
        builder.write(dest)
    finally:
        builder.close()

    flag = {"stop": False}
    seen = {"calls": 0}

    def cancel():
        seen["calls"] += 1
        if seen["calls"] >= 2:
            flag["stop"] = True
        return flag["stop"]

    with namestore.NameStore(dest, kind=namestore.OVERLAY) as store:
        ok = store.warm_path_keys(cancel=cancel)
        assert ok is False
        assert store._path_keys_cache is None
        # Subsequent real search still builds the full valid index.
        idx = store.path_keys()
        assert len(idx) == 20_000


def test_ppt_body_fuzzy_search_keeps_filename_like_anchors():
    """P1-3: Stripping file suffixes in all-file mode must not drop PPT body recall."""
    conn = db.connect(":memory:")
    try:
        db.init_db(conn)
        fid = db.upsert_file(
            conn,
            path="D:/decks/overview.pptx",
            name="overview.pptx",
            ext=".pptx",
            size=1024,
            mtime=100.0,
            content_hash="size:1024",
            page_count=1,
            status="ok",
            error="",
            indexed_at=100.0,
        )
        raw = "请参考附件 axcd.pptx 第 3 页"
        db.replace_pages(conn, fid, [(1, raw, text_tokenize.tokenize(raw))])
        conn.commit()

        anchors = search_relax.fuzzy_anchors("abcd.pptx")
        assert "ppt" in anchors and "ptx" in anchors
        assert "txt" not in search_relax.fuzzy_anchors("quarterly-report-01.txt")
        rows = search.search(conn, "abcd.pptx")
        assert len(rows) == 1
        assert rows[0].path == "D:/decks/overview.pptx"
    finally:
        conn.close()


def test_memory_hot_store_uses_zero_temp_files_when_temp_unwritable(tmp_path, monkeypatch):
    """P2-2: build_memory_hot_store must build purely in RAM without touching TemporaryFile."""
    doc = tmp_path / "刚建的无盘热层文件.txt"
    doc.write_text("hello", encoding="utf-8")

    def forbid_temp(*_args, **_kwargs):
        raise PermissionError("disk temp unwritable")

    monkeypatch.setattr(tempfile, "TemporaryFile", forbid_temp)
    monkeypatch.setattr(tempfile, "mkstemp", forbid_temp)

    mem = search_worker.build_memory_hot_store((str(doc),))
    assert mem is not None
    try:
        hits = search.search_names(mem, "无盘热层文件")
        assert [r.path for r in hits] == [str(doc)]
    finally:
        mem.close()


def test_atomic_hot_overlay_handoff_never_exposes_empty_gap(tmp_path, monkeypatch):
    """P2-1: Retiring memory hot paths atomically marks disk stores invalidated."""
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "appdata"))
    f1 = tmp_path / "handoff-alpha.txt"
    f1.write_text("1", encoding="utf-8")

    worker = search_worker.SearchWorker(str(tmp_path / "appdata" / "index.db"))
    try:
        # 1) Before disk write: found via memory hot store, while priming empty disk stamp.
        worker.set_hot_overlay((str(f1),))
        r1 = worker._search_names("handoff-alpha", None, False)
        assert [r.path for r in r1] == [str(f1)]

        # 2) Disk HOT written, then atomic handoff retires memory overlay + invalidates disk.
        hot = hot_names.HotNames()
        hot.note(str(f1))
        snap = hot.snapshot()
        res = hot_names.refresh_hot_layer(snap)
        assert res.changed is True
        hot.mark_written(snap, res.missing)
        worker.set_hot_overlay(hot.unpublished_paths(), invalidate_disk=True)

        # Immediately next search must reopen disk HOT and still find f1 with 0 miss window.
        r2 = worker._search_names("handoff-alpha", None, False)
        assert [r.path for r in r2] == [str(f1)]
    finally:
        worker._close_name_store()
