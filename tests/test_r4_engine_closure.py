from __future__ import annotations

import os
from pathlib import Path
from types import SimpleNamespace

import pytest

from pptx_finder import db, indexer, inventory_overlay, namestore, path_policy, scanner
from pptx_finder.versioning import manager, usn_feed


def test_full_scan_applies_repo_worktree_wechat_and_explicit_policy(tmp_path):
    repo = tmp_path / "worktree"
    ordinary = tmp_path / "ordinary"
    received = tmp_path / "xwechat_files" / "account"
    explicit = received / "msg" / "attach"
    keep = [
        repo / "src" / "report.HTML",
        repo / "notes.mdc",
        repo / "docs" / "sheet.xlsm",
        ordinary / "run.py",
        received / "msg" / "file" / "2026" / "archive.zip",
        received / "filestorage" / "file" / "legacy.bin",
        explicit / "manual.py",
    ]
    drop = [
        repo / "src" / "run.py",
        repo / "src" / "Makefile",
        repo / ".git-check" / "events.jsonl",
        ordinary / "Android" / "SDK" / "doc.pdf",
        ordinary / "pnpm" / "store" / "doc.pdf",
        ordinary / "AppData" / "Roaming" / "uv" / "doc.pdf",
        ordinary / "gh-runner" / "_work" / "doc.pdf",
        ordinary / "site-packages" / "doc.pdf",
        received / "msg" / "stray.md",
        received / "notes.md",
        received.parent / "all_users" / "msg" / "file" / "doc.pdf",
        received / "msg" / "video" / "clip.mp4",
        received / "filestorage" / "cache" / "doc.pdf",
    ]
    for path in keep + drop:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.touch()
    (repo / ".git").write_text("gitdir: ../metadata", encoding="utf-8")
    dirs = []
    roots = [str(tmp_path), str(explicit)]
    assert set(scanner.iter_ppt_files(
        roots, inventory_all=True, dir_cb=dirs.append, exclude_roots=[],
    )) == set(keep)
    assert str(repo / "src") in dirs
    assert str(received / "msg") in dirs
    policy = path_policy.IndexPathPolicy(roots, exclude_roots=[])
    assert all(not policy.skip(p) for p in keep)
    assert all(policy.skip(p) for p in drop)
    assert path_policy.IndexPathPolicy((repo / "src",), exclude_roots=[]).skip(drop[1]) is False
    assert path_policy.IndexPathPolicy((repo,), exclude_roots=[]).skip(drop[0]) is False
    assert path_policy.IndexPathPolicy((tmp_path,), exclude_roots=[]).skip(keep[-1]) is True


def test_git_cache_detects_marker_after_invalidation(tmp_path):
    folder = tmp_path / "repo" / "src"
    folder.mkdir(parents=True)
    path = folder / "source.js"
    policy = path_policy.IndexPathPolicy((tmp_path,), exclude_roots=[])
    assert not policy.skip(path)
    (folder.parent / ".git").mkdir()
    path_policy.invalidate_project_marker_cache()
    assert policy.skip(path)


@pytest.mark.skipif(os.name != "nt", reason="drive roots need Windows paths")
def test_top_level_temp_and_runtime_explicit_opt_in(tmp_path):
    drive = Path(tmp_path.anchor)
    policy = path_policy.IndexPathPolicy((drive,), exclude_roots=[])
    roots = ("Temp", "Tmp")
    for name in roots:
        parent = drive / name / "fixture"
        file = parent / "design.pptx"
        assert policy.skip(file)
        assert not path_policy.IndexPathPolicy((parent,), exclude_roots=[]).skip(file)
    cache = drive / "Work" / "cache" / "uv"
    assert policy.skip(cache / "design.pptx")
    assert not path_policy.IndexPathPolicy((cache,), exclude_roots=[]).skip(cache / "design.pptx")


@pytest.mark.parametrize("case,tainted,drop_near,drop_far", [
    ("excluded", True, False, False),
    ("clean", False, False, False),
    ("evicted", True, True, False),
    ("rename", False, True, False),
    ("orphan", True, True, True),
])
def test_unseen_usn_directory_never_resets_resolvable_volume(
    case, tainted, drop_near, drop_far,
):
    base = Path.cwd().anchor
    parent = os.path.join(base, "project")
    other = os.path.join(base, "unrelated")
    journal_paths = {1: parent, 2: other}
    if case == "orphan":
        journal_paths.pop(1)
    handler = SimpleNamespace(
        skip_directory=lambda p: case == "excluded" and p == parent,
        other_dir_changed=lambda p: None,
    )
    journal = SimpleNamespace(path_for=journal_paths.get)
    feed = usn_feed.UsnFeed(handler, [])
    volume = usn_feed._Volume(journal, base)
    feed._dir_path(volume, 2)
    volume.dirs[4] = os.path.join(parent, "child")
    for cache in (volume.files, volume.paths):
        cache[5] = os.path.join(parent, "child", "test.pptx")
        cache[6] = os.path.join(other, "test.pptx")
    if tainted:
        volume.dirs[9] = os.path.join(other, "oldest")
        volume.dirs.popitem()
        assert volume.dirs.evictions == 1
    reason = usn_feed._RENAME_OLD if case == "rename" else usn_feed._DELETE
    feed._process_dir_events(volume, [(10, 1, 0, 0, reason, usn_feed._IS_DIR)])
    assert (4 not in volume.dirs) == drop_near
    assert (2 not in volume.dirs) == drop_far
    for cache in (volume.files, volume.paths):
        assert (5 not in cache) == drop_near
        assert (6 not in cache) == drop_far
    if case == "orphan":
        assert volume.dirs.evictions == 0


def test_full_overlay_replaces_oldest_and_acknowledges_deleted_hot(tmp_path, monkeypatch):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "app"))
    old = [tmp_path / f"old-{i}.txt" for i in range(4)]
    builder = namestore.NameStoreBuilder(in_memory=True)
    try:
        for file in old:
            builder.add(str(file), 7, 11)
        builder.write(kind=namestore.OVERLAY)
    finally:
        builder.close()
    for i in range(3):
        hot = tmp_path / f"new-{i}.txt"
        hot.write_text("new", encoding="utf-8")
        gone = tmp_path / "deleted.txt"
        batch = [(os.path.normcase(str(p)), str(p), seq) for seq, p in enumerate((hot, gone))]
        result = inventory_overlay.reconcile_overlay((), batch, max_entries=4)
        assert result["hot_folded"] == [(key, seq) for key, _, seq in batch]
        assert result["entries"] == 4
        assert result["evicted"] == 1 and not result["overflowed"]
        with namestore.open_store(namestore.OVERLAY) as store:
            paths = [Path(store.entry(n)[0]) for n in range(store.count)]
            assert paths == old[i + 1:] + [tmp_path / f"new-{j}.txt" for j in range(i + 1)]


def test_directory_lookup_exact_and_preserves_disjoint_runs(tmp_path, monkeypatch):
    monkeypatch.setattr(namestore, "_DIRECTORY_LOOKUP_MIN_RECORDS", 1)
    one, longer, other = [tmp_path / name for name in ("docs", "docs-extra", "other")]
    path = tmp_path / "main.idx"
    builder = namestore.NameStoreBuilder(in_memory=True)
    try:
        for child in (one / "a.txt", longer / "b.txt", one / "b.txt", other / "c.txt"):
            builder.add(str(child), 10, 20)
        builder.add_dir(str(one / "folder"))
        builder.write(dest=path)
    finally:
        builder.close()
    with namestore.NameStore(path) as store:
        rows = store.entries_for_directories((one, tmp_path / "missing"))
        assert [item[1] for item in rows.values()] == ["a.txt", "b.txt", "folder"]
        first = store._main_directory_lookup(None)
    with namestore.NameStore(path) as store:
        assert store._main_directory_lookup(None) is first
        assert not store.entries_for_directories((tmp_path / "missing",))


def _assert_fts_maps(conn):
    for table in ("pages_fts", "file_names_fts"):
        expected = [tuple(row) for row in conn.execute(f"SELECT rowid,file_id FROM {table} ORDER BY rowid")]
        mapped = [tuple(row) for row in conn.execute(
            f"SELECT fts_rowid,file_id FROM {table}_map ORDER BY fts_rowid",
        )]
        assert mapped == expected


def test_fts_migration_updates_and_purge_keep_maps_in_transaction(tmp_path):
    with db.connect(tmp_path / "index.db") as conn:
        db.init_db(conn)
        doc, text = str(tmp_path / "deck.pptx"), str(tmp_path / "asset.bin")
        file_id = db.upsert_file(conn, path=doc, name="Filename", ext=".pptx",
                                 size=7, mtime=1, content_hash="", page_count=1,
                                 status="ok", error="", indexed_at=1)
        db.replace_pages(conn, file_id, [(1, "original", "original")])
        # Simulate an existing index created before rowid maps were available.
        conn.execute("UPDATE pages_fts SET rowid=1000")
        conn.execute("UPDATE file_names_fts SET rowid=900")
        conn.execute("DROP TABLE pages_fts_map")
        conn.execute("DROP TABLE file_names_fts_map")
        db.delete_meta(conn, "fts_rowid_map_v1")
        conn.commit()
        db.init_db(conn)
        _assert_fts_maps(conn)
        assert conn.execute("SELECT fts_rowid FROM pages_fts_map").fetchone()[0] == 1000
        assert conn.execute("SELECT fts_rowid FROM file_names_fts_map").fetchone()[0] == 900

        indexer._write_filename_only_batch(conn, [(text, "asset", ".bin", 8, 1, 1)])
        indexer._write_filename_only_batch(conn, [(text, "renamed", ".bin", 8, 2, 2)])
        db.replace_pages(conn, file_id, [(2, "updated", "updated")])
        assert conn.execute("SELECT COUNT(*) FROM pages_fts WHERE pages_fts MATCH 'original'").fetchone()[0] == 0
        _assert_fts_maps(conn)
        assert indexer.purge_non_content_filename_only(conn) == 1
        _assert_fts_maps(conn)
        conn.execute("SAVEPOINT trial")
        db.delete_file(conn, doc)
        _assert_fts_maps(conn)
        assert conn.execute("SELECT COUNT(*) FROM pages_fts_map").fetchone()[0] == 0
        conn.execute("ROLLBACK TO trial")
        _assert_fts_maps(conn)
        assert conn.execute("SELECT COUNT(*) FROM pages_fts WHERE pages_fts MATCH 'updated'").fetchone()[0] == 1


def test_storage_incremental_cache_and_near_limit_exact(tmp_path, monkeypatch):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "state"))
    monkeypatch.setattr(manager, "get_vault_max_mb", lambda: 1024)
    obj = manager.VersionManager()
    calls = []
    measure = obj._measure_storage
    monkeypatch.setattr(obj, "_measure_storage", lambda: (calls.append(True), measure())[1])
    clock = manager.time.monotonic
    try:
        obj._check_storage_admission()
        assert len(calls) == 1
        before = obj._storage_data_bytes
        obj._storage_measured_at = clock() - 31
        obj._accept_snapshot_storage("doc", "version", {"bytes": 512, "unknown": False})
        obj._check_storage_admission()
        assert obj._storage_data_bytes == before + 512
        assert len(calls) == 1
        obj._storage_data_bytes = 1000 * 1024**2
        obj._check_storage_admission()
        assert len(calls) == 2
        obj._storage_measured_at = clock() - 3601
        obj._check_storage_admission()
        assert len(calls) == 3
    finally:
        obj.stop()
        obj._read_conn.close()
        obj._conn.close()


def test_fts_downgrade_write_and_reupgrade_repairs_drift_without_wrongful_delete(tmp_path):
    with db.connect(tmp_path / "index.db") as conn:
        db.init_db(conn)
        doc_a, doc_b = str(tmp_path / "a.pptx"), str(tmp_path / "b.pptx")
        fid_a = db.upsert_file(
            conn, path=doc_a, name="AlphaDeck", ext=".pptx",
            size=10, mtime=1, content_hash="", page_count=2,
            status="ok", error="", indexed_at=1,
        )
        db.replace_pages(conn, fid_a, [(1, "alphaone", "alphaone"), (2, "alphatwo", "alphatwo")])
        conn.commit()
        # Simulate rollback to pre-map version: delete A's FTS rows without touching *_map,
        # then insert B (which reuses rowids 1, 2!) and re-insert A at rowid 3.
        conn.execute("DELETE FROM pages_fts WHERE file_id=?", (fid_a,))
        conn.execute("INSERT INTO files(path,name,name_norm,ext,size,mtime,status,indexed_at) "
                     "VALUES(?,?,?,?,?,?,?,?)", (doc_b, "BetaDeck", "betadeck", ".pptx", 10, 2, "ok", 2))
        fid_b = conn.execute("SELECT id FROM files WHERE path=?", (doc_b,)).fetchone()[0]
        conn.execute("INSERT INTO pages_fts(rowid,content,file_id,page_no) VALUES(1,'bravoone',?,1)", (fid_b,))
        conn.execute("INSERT INTO pages_fts(rowid,content,file_id,page_no) VALUES(2,'bravotwo',?,2)", (fid_b,))
        conn.execute("INSERT INTO pages_fts(rowid,content,file_id,page_no) VALUES(3,'alphathree',?,1)", (fid_a,))
        conn.commit()

        # Re-upgrade init_db must detect and repair FTS map drift automatically.
        db.init_db(conn)
        _assert_fts_maps(conn)
        db.replace_pages(conn, fid_a, [(1, "alphafour", "alphafour")])
        assert conn.execute(
            "SELECT COUNT(*) FROM pages_fts WHERE pages_fts MATCH 'bravoone OR bravotwo'"
        ).fetchone()[0] == 2
        assert conn.execute(
            "SELECT COUNT(*) FROM pages_fts WHERE pages_fts MATCH 'alphathree'"
        ).fetchone()[0] == 0
        _assert_fts_maps(conn)


def test_wechat_merged_forwarded_rec_attachments_and_repo_extra_doc_exts(tmp_path):
    repo = tmp_path / "repo"
    (repo / ".git").mkdir(parents=True)
    wx = tmp_path / "xwechat_files" / "wxid_demo" / "msg" / "attach" / "9f8a" / "2026-10"
    keep = [
        wx / "Rec" / "1001" / "F" / "1" / "转发方案.pptx",
        wx / "Rec" / "1001" / "F" / "2" / "纪要.pdf",
        repo / "arch.vsdx",
        repo / "report.wps",
        repo / "invoice.ofd",
        repo / "analysis.ipynb",
        repo / "layout.dwg",
    ]
    drop = [
        wx / "Img" / "thumb.dat",
        wx / "2026-10-direct.dat",
        wx / "Rec" / "1001" / "Img" / "inner.dat",
        wx / "Rec" / "1001" / "F" / "1" / "cipher.dat",
        repo / "main.ts",
    ]
    for p in keep + drop:
        p.parent.mkdir(parents=True, exist_ok=True)
        p.touch()
    found = set(scanner.iter_ppt_files([str(tmp_path)], inventory_all=True, exclude_roots=[]))
    assert found == set(keep)


def test_full_overlay_prioritizes_main_covered_or_dead_before_uncovered_and_flags_compaction(
    tmp_path, monkeypatch
):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "app"))
    docs = tmp_path / "docs"
    docs.mkdir()
    covered = docs / "covered.txt"
    covered.write_text("c", encoding="utf-8")
    uncovered0 = docs / "uncovered-0.txt"
    uncovered0.write_text("u0", encoding="utf-8")
    uncovered1 = docs / "uncovered-1.txt"
    uncovered1.write_text("u1", encoding="utf-8")
    dead = docs / "dead.txt"  # does not exist on disk

    main_builder = namestore.NameStoreBuilder(in_memory=True)
    try:
        main_builder.add(str(covered), 1, 1)
        main_builder.write(kind=namestore.MAIN)
    finally:
        main_builder.close()

    ov_builder = namestore.NameStoreBuilder(in_memory=True)
    try:
        # uncovered0 is oldest, but covered and dead must be evicted before it!
        for p in (uncovered0, covered, dead, uncovered1):
            ov_builder.add(str(p), 1, 2)
        ov_builder.write(kind=namestore.OVERLAY)
    finally:
        ov_builder.close()

    h0, h1 = docs / "hot-0.txt", docs / "hot-1.txt"
    h0.write_text("h0", encoding="utf-8")
    h1.write_text("h1", encoding="utf-8")
    batch1 = [(os.path.normcase(str(p)), str(p), seq) for seq, p in enumerate((h0, h1))]
    res1 = inventory_overlay.reconcile_overlay((), batch1, max_entries=4)
    assert res1["evicted"] == 2
    assert res1["evicted_uncovered"] == 0
    assert res1["overflowed"] is False
    with namestore.open_store(namestore.OVERLAY) as store:
        kept1 = {Path(store.entry(i)[0]) for i in range(store.count)}
    assert kept1 == {uncovered0, uncovered1, h0, h1}

    # Now all 4 entries in OVERLAY are live and NOT in MAIN; adding 1 more must fold hot AND flag overflowed.
    h2 = docs / "hot-2.txt"
    h2.write_text("h2", encoding="utf-8")
    batch2 = [(os.path.normcase(str(h2)), str(h2), 10)]
    res2 = inventory_overlay.reconcile_overlay((), batch2, max_entries=4)
    assert len(res2["hot_folded"]) == 1
    assert res2["evicted"] == 1
    assert res2["evicted_uncovered"] == 1
    assert res2["overflowed"] is True


def test_overlay_chunked_main_lookup_past_1024_and_truncated_dirty_dir_preserves_old(
    tmp_path, monkeypatch
):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "app"))
    docs = tmp_path / "docs"
    docs.mkdir()
    uncovered = []
    for i in range(1100):
        p = docs / f"u-{i:04d}.txt"
        p.write_text("u", encoding="utf-8")
        uncovered.append(p)
    covered = []
    for i in range(40):
        p = docs / f"c-{i:04d}.txt"
        p.write_text("c", encoding="utf-8")
        covered.append(p)

    mb = namestore.NameStoreBuilder(in_memory=True)
    try:
        for p in covered:
            mb.add(str(p), 1, 1)
        mb.write(kind=namestore.MAIN)
    finally:
        mb.close()

    ob = namestore.NameStoreBuilder(in_memory=True)
    try:
        for p in uncovered + covered:
            ob.add(str(p), 1, 2)
        ob.write(kind=namestore.OVERLAY)
    finally:
        ob.close()

    hot_files = []
    for i in range(20):
        p = docs / f"h-{i:02d}.txt"
        p.write_text("h", encoding="utf-8")
        hot_files.append((os.path.normcase(str(p)), str(p), i + 1))
    res = inventory_overlay.reconcile_overlay((), hot_files, max_entries=1140)
    assert res["evicted"] == 20
    assert res["evicted_uncovered"] == 0
    assert res["overflowed"] is False
    with namestore.open_store(namestore.OVERLAY) as store:
        kept = {Path(store.entry(i)[0]) for i in range(store.count)}
    assert set(uncovered).issubset(kept)

    # Half B: dirty dirA truncates at max_entries before dirB is checked -> dirB's previous row stays eligible.
    dir_a, dir_b = tmp_path / "dir_a", tmp_path / "dir_b"
    dir_a.mkdir()
    dir_b.mkdir()
    for i in range(5):
        (dir_a / f"a-{i}.txt").write_text("a", encoding="utf-8")
    b_keep = dir_b / "b-keep.txt"
    b_keep.write_text("b", encoding="utf-8")
    ob2 = namestore.NameStoreBuilder(in_memory=True)
    try:
        ob2.add(str(b_keep), 1, 2)
        ob2.write(kind=namestore.OVERLAY)
    finally:
        ob2.close()
    res_trunc = inventory_overlay.reconcile_overlay((str(dir_a), str(dir_b)), (), max_entries=3)
    assert res_trunc["overflowed"] is True


def test_fts_guard_triggers_detect_old_version_interior_write_and_fast_init_db(
    tmp_path, monkeypatch
):
    monkeypatch.setattr(db, "_FTS_FAST_SYNC_FULL_MAX", 10)
    monkeypatch.setattr(db, "_FTS_FAST_SYNC_HEAD_ROWS", 2)
    monkeypatch.setattr(db, "_FTS_FAST_SYNC_TAIL_ROWS", 2)
    with db.connect(tmp_path / "index.db") as conn:
        db.init_db(conn)
        fids = []
        for i in range(20):
            fid = db.upsert_file(
                conn, path=str(tmp_path / f"f{i}.pptx"), name=f"Deck{i}", ext=".pptx",
                size=10, mtime=1, content_hash="", page_count=1,
                status="ok", error="", indexed_at=1,
            )
            db.replace_pages(conn, fid, [(1, f"tok{i}", f"tok{i}")])
            fids.append(fid)
        conn.commit()
        assert db.meta_value(conn, "fts_map_unverified") in (None, "")

        # Simulate old version writing interior row (rowid=10, outside head=2 and tail=2!)
        # while touching pages_raw without updating pages_fts_map.
        conn.execute("DELETE FROM pages_raw WHERE file_id=?", (fids[9],))
        conn.execute("INSERT OR REPLACE INTO pages_raw(file_id,page_no,raw_text) VALUES(?,1,'oldver')", (fids[10],))
        conn.execute("DELETE FROM pages_fts WHERE rowid=10")
        conn.execute(
            "INSERT INTO pages_fts(rowid,content,file_id,page_no) VALUES(10,'hijackedinterior',?,1)",
            (fids[10],),
        )
        conn.commit()
        assert db.meta_value(conn, "pages_fts_map_unverified") == "1"

        db.init_db(conn)
        assert db.meta_value(conn, "pages_fts_map_unverified") in (None, "")
        _assert_fts_maps(conn)
        db.replace_pages(conn, fids[9], [(1, "newtok9", "newtok9")])
        assert conn.execute(
            "SELECT COUNT(*) FROM pages_fts WHERE pages_fts MATCH 'hijackedinterior'"
        ).fetchone()[0] == 1


def test_fts_per_table_dirty_flag_not_masked_by_filename_rebuild_and_atomic_verify_under_writes(
    tmp_path, monkeypatch
):
    import threading
    import time

    monkeypatch.setattr(db, "_FTS_FAST_SYNC_FULL_MAX", 10)
    monkeypatch.setattr(db, "_FTS_FAST_SYNC_HEAD_ROWS", 2)
    monkeypatch.setattr(db, "_FTS_FAST_SYNC_TAIL_ROWS", 2)
    db_file = tmp_path / "index.db"
    with db.connect(db_file) as conn:
        db.init_db(conn)
        fids = []
        for i in range(20):
            fid = db.upsert_file(
                conn, path=str(tmp_path / f"m{i}.pptx"), name=f"Multi{i}", ext=".pptx",
                size=10, mtime=1, content_hash="", page_count=1,
                status="ok", error="", indexed_at=1,
            )
            db.replace_pages(conn, fid, [(1, f"ptok{i}", f"ptok{i}")])
            fids.append(fid)
        conn.commit()

        # Simultaneously cause interior pages_fts drift AND delete 1 row from file_names_fts
        # so init_db triggers _ensure_filename_index -> _rebuild_filename_fts!
        conn.execute("DELETE FROM pages_raw WHERE file_id=?", (fids[9],))
        conn.execute("INSERT OR REPLACE INTO pages_raw(file_id,page_no,raw_text) VALUES(?,1,'x')", (fids[10],))
        conn.execute("DELETE FROM pages_fts WHERE rowid=10")
        conn.execute(
            "INSERT INTO pages_fts(rowid,content,file_id,page_no) VALUES(10,'survivingten',?,1)",
            (fids[10],),
        )
        conn.execute("DELETE FROM file_names_fts WHERE rowid=5")
        conn.commit()

        db.init_db(conn)
        _assert_fts_maps(conn)
        db.delete_file(conn, str(tmp_path / "m9.pptx"))
        assert conn.execute(
            "SELECT COUNT(*) FROM pages_fts WHERE pages_fts MATCH 'survivingten'"
        ).fetchone()[0] == 1

    # Concurrent normal writer every 2ms must produce 0 false-positive rebuilds in verify_fts_maps_full.
    stop = threading.Event()
    errors = []

    def writer():
        wconn = db.connect(db_file)
        idx = 100
        try:
            while not stop.is_set():
                fid = db.upsert_file(
                    wconn, path=str(tmp_path / f"live-{idx}.pptx"), name=f"Live{idx}", ext=".pptx",
                    size=10, mtime=idx, content_hash="", page_count=1,
                    status="ok", error="", indexed_at=idx,
                )
                db.replace_pages(wconn, fid, [(1, f"livetok{idx}", f"livetok{idx}")])
                wconn.commit()
                idx += 1
                time.sleep(0.002)
        except Exception as exc:  # noqa: BLE001
            errors.append(exc)
        finally:
            wconn.close()

    t = threading.Thread(target=writer)
    t.start()
    try:
        repaired_results = [db.verify_fts_maps_full(db_file) for _ in range(5)]
    finally:
        stop.set()
        t.join(timeout=5)
    assert not errors
    assert repaired_results == [False, False, False, False, False]


def test_overlay_dirty_dir_truncation_trims_bulk_dir_before_evicting_live_orphan(
    tmp_path, monkeypatch
):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "app"))
    dir_a, dir_b = tmp_path / "dir_a", tmp_path / "dir_b"
    dir_a.mkdir()
    dir_b.mkdir()
    for i in range(3):
        (dir_a / f"a-{i}.txt").write_text("a", encoding="utf-8")
    b_orphan = dir_b / "b-orphan.txt"
    b_orphan.write_text("b", encoding="utf-8")

    ob = namestore.NameStoreBuilder(in_memory=True)
    try:
        ob.add(str(b_orphan), 1, 2)
        ob.write(kind=namestore.OVERLAY)
    finally:
        ob.close()

    res = inventory_overlay.reconcile_overlay((str(dir_a),), (), max_entries=2)
    assert res["overflowed"] is True
    assert res["evicted_uncovered"] == 0
    with namestore.open_store(namestore.OVERLAY) as store:
        kept = {Path(store.entry(i)[0]) for i in range(store.count)}
    assert len(kept) == 2
    assert b_orphan in kept


def test_overlay_dirty_dir_trim_preserves_same_dir_live_orphan_and_db_runtime_map_loss(
    tmp_path, monkeypatch
):
    # 1) 同目录旧存活孤本 + 异目录旧存活孤本在 max_entries=2 下不被同目录新文件挤丢
    for idx, names in enumerate((("a-new1.txt", "m-old.txt", "z-new2.txt"), ("a-new1.txt", "z-old.txt"))):
        case_root = tmp_path / f"case_{idx}"
        monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(case_root / "app"))
        dirty_dir = case_root / "dirty"
        untouched_dir = case_root / "untouched"
        dirty_dir.mkdir(parents=True)
        untouched_dir.mkdir(parents=True)
        old_name = [n for n in names if "old" in n][0]
        for n in names:
            (dirty_dir / n).write_text(n, encoding="utf-8")
        same_old = dirty_dir / old_name
        other_kept = untouched_dir / "kept.txt"
        other_kept.write_text("kept", encoding="utf-8")

        ob = namestore.NameStoreBuilder(in_memory=True)
        try:
            ob.add(str(same_old), same_old.stat().st_size, int(same_old.stat().st_mtime))
            ob.add(str(other_kept), other_kept.stat().st_size, int(other_kept.stat().st_mtime))
            ob.write(kind=namestore.OVERLAY)
        finally:
            ob.close()

        res = inventory_overlay.reconcile_overlay((str(dirty_dir),), (), max_entries=2)
        assert res["overflowed"] is True
        assert res["evicted_uncovered"] == 0
        with namestore.open_store(namestore.OVERLAY) as store:
            kept = {Path(store.entry(i)[0]) for i in range(store.count)}
        assert kept == {same_old, other_kept}

    # 2) 运行期人为删空映射表行后，replace_pages / upsert_file / delete_file 仍零旧词孤行残留
    db_file = str(tmp_path / "runtime_map_loss.db")
    conn = db.connect(db_file)
    try:
        db.init_db(conn)
        fid = db.upsert_file(
            conn, path=str(tmp_path / "orphanoldname.pptx"), name="orphanoldname.pptx", ext=".pptx",
            size=10, mtime=1, content_hash="", page_count=1,
            status="ok", error="", indexed_at=1,
        )
        db.replace_pages(conn, fid, [(1, "orphanoldpageword", "orphanoldpageword")])
        conn.commit()
        # 人为清空两张映射表，制造运行期无映射孤行
        conn.execute("DELETE FROM pages_fts_map WHERE file_id=?", (fid,))
        conn.execute("DELETE FROM file_names_fts_map WHERE file_id=?", (fid,))
        conn.commit()

        db.upsert_file(
            conn, path=str(tmp_path / "orphanoldname.pptx"), name="freshnewname.pptx", ext=".pptx",
            size=12, mtime=2, content_hash="", page_count=1,
            status="ok", error="", indexed_at=2,
        )
        db.replace_pages(conn, fid, [(1, "freshnewpageword", "freshnewpageword")])
        conn.commit()
        assert conn.execute(
            "SELECT COUNT(*) FROM pages_fts WHERE pages_fts MATCH 'orphanoldpageword'"
        ).fetchone()[0] == 0
        assert conn.execute(
            "SELECT COUNT(*) FROM file_names_fts WHERE file_names_fts MATCH 'orphanoldname'"
        ).fetchone()[0] == 0

        conn.execute("DELETE FROM pages_fts_map WHERE file_id=?", (fid,))
        conn.execute("DELETE FROM file_names_fts_map WHERE file_id=?", (fid,))
        conn.commit()
        db.delete_file(conn, str(tmp_path / "orphanoldname.pptx"))
        conn.commit()
        assert conn.execute("SELECT COUNT(*) FROM pages_fts").fetchone()[0] == 0
        assert conn.execute("SELECT COUNT(*) FROM file_names_fts").fetchone()[0] == 0
    finally:
        conn.close()


def test_fts_guard_triggers_v3_never_conflict_with_upsert_or_rollback_and_filename_only_map_loss(
    tmp_path,
):
    db_file = str(tmp_path / "v3_upsert_rollback.db")
    conn = db.connect(db_file)
    try:
        # 模拟老库已存在有缺陷的 v2 触发器
        db.init_db(conn)
        conn.execute("DROP TRIGGER IF EXISTS trg_files_au_fts_guard_v3")
        conn.execute(
            "CREATE TRIGGER trg_files_au_fts_guard_v2 AFTER UPDATE OF name, path ON files "
            "BEGIN INSERT OR REPLACE INTO meta(key, value) "
            "VALUES('file_names_fts_map_unverified', '1'); END;"
        )
        conn.commit()
        # 再次 init_db 必须自动卸掉 v2 并装好 v3
        db.init_db(conn)
        trgs = {
            r[0]
            for r in conn.execute(
                "SELECT name FROM sqlite_master WHERE type='trigger'"
            ).fetchall()
        }
        assert "trg_files_au_fts_guard_v2" not in trgs
        assert "trg_files_au_fts_guard_v3" in trgs

        # 模拟回退到旧版（不调 mark_fts_maps_verified）：插入首个文件置位 meta='1'，
        # 随后反复执行外层 INSERT ... ON CONFLICT(path) DO UPDATE 绝不抛 IntegrityError
        p1 = str(tmp_path / "rb-a.pptx")
        for round_no in range(3):
            conn.execute(
                """
                INSERT INTO files(path,name,name_norm,ext,size,mtime,content_hash,page_count,status,error,indexed_at)
                VALUES(?,?,?,?,?,?,?,?,?,?,?)
                ON CONFLICT(path) DO UPDATE SET name=excluded.name, mtime=excluded.mtime
                """,
                (p1, f"rb-{round_no}.pptx", f"rb-{round_no}.pptx", ".pptx", 10, round_no + 1, "", 1, "ok", "", 1),
            )
        conn.commit()
        assert db.meta_value(conn, "file_names_fts_map_unverified") == "1"

        # filename_only 行在未执行非内容剥离时若映射被人为清空，删除文件同样兜底清零 FTS 孤行
        fn_path = tmp_path / "onlyfnameunique.ppt"
        fn_path.write_bytes(b"ppt")
        fid = db.upsert_file(
            conn, path=str(fn_path), name="onlyfnameunique.ppt", ext=".ppt",
            size=3, mtime=1, content_hash="", page_count=0,
            status="filename_only", error="", indexed_at=1,
        )
        conn.execute("DELETE FROM file_names_fts_map WHERE file_id=?", (fid,))
        conn.commit()
        db.delete_file(conn, str(fn_path))
        conn.commit()
        assert conn.execute(
            "SELECT COUNT(*) FROM file_names_fts WHERE file_names_fts MATCH 'onlyfnameunique'"
        ).fetchone()[0] == 0

        # 执行过 delete_non_content_filename_fts 后：保留集内的 .ppt 以及重新登记的 .txt 删空映射后删除均零残留
        ppt_keep = tmp_path / "keptpptafterstrip.ppt"
        fid_ppt = db.upsert_file(
            conn, path=str(ppt_keep), name="keptpptafterstrip.ppt", ext=".ppt",
            size=3, mtime=1, content_hash="", page_count=0,
            status="filename_only", error="", indexed_at=1,
        )
        db.delete_non_content_filename_fts(conn, (".ppt", ".pptx"))
        conn.execute("DELETE FROM file_names_fts_map WHERE file_id=?", (fid_ppt,))
        conn.commit()
        db.delete_file(conn, str(ppt_keep))
        conn.commit()
        assert conn.execute(
            "SELECT COUNT(*) FROM file_names_fts WHERE file_names_fts MATCH 'keptpptafterstrip'"
        ).fetchone()[0] == 0

        txt_readd = tmp_path / "readdedtxtafterstrip.txt"
        fid_txt = db.upsert_file(
            conn, path=str(txt_readd), name="readdedtxtafterstrip.txt", ext=".txt",
            size=3, mtime=1, content_hash="", page_count=0,
            status="filename_only", error="", indexed_at=1,
        )
        conn.execute("DELETE FROM file_names_fts_map WHERE file_id=?", (fid_txt,))
        conn.commit()
        db.delete_file(conn, str(txt_readd))
        conn.commit()
        assert conn.execute(
            "SELECT COUNT(*) FROM file_names_fts WHERE file_names_fts MATCH 'readdedtxtafterstrip'"
        ).fetchone()[0] == 0

        # 待剥离的 .log 行若事先已丢失映射，delete_non_content_filename_fts 仍兜底清除原始 FTS 孤行
        log_orphan = tmp_path / "premissingmaplog.log"
        fid_log = db.upsert_file(
            conn, path=str(log_orphan), name="premissingmaplog.log", ext=".log",
            size=3, mtime=1, content_hash="", page_count=0,
            status="filename_only", error="", indexed_at=1,
        )
        conn.execute("DELETE FROM file_names_fts_map WHERE file_id=?", (fid_log,))
        conn.commit()
        db.delete_non_content_filename_fts(conn, (".ppt", ".pptx"))
        conn.commit()
        assert conn.execute(
            "SELECT COUNT(*) FROM file_names_fts WHERE file_names_fts MATCH 'premissingmaplog'"
        ).fetchone()[0] == 0
    finally:
        conn.close()


def test_overlay_preserves_unmounted_offline_drive_orphan_on_eviction(tmp_path, monkeypatch):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "app"))
    d_live = tmp_path / "live_d.pptx"
    d_live.write_bytes(b"ppt")
    dirty_dir = tmp_path / "dirty_new"
    dirty_dir.mkdir()
    (dirty_dir / "new_d.pptx").write_bytes(b"ppt")

    # 找一个当前未挂载的盘符模拟临时拔出的移动盘
    offline_drive = next(
        f"{ch}:"
        for ch in "ZYXWVUTSRQPONMLKJIHGF"
        if not os.path.isdir(f"{ch}:\\")
    )
    offline_orphan = f"{offline_drive}\\OfflineVault\\unplugged_deck.pptx"

    ob = namestore.NameStoreBuilder(in_memory=True)
    try:
        ob.add(offline_orphan, 100, 10)
        ob.add(str(d_live), 100, 10)
        ob.write(kind=namestore.OVERLAY)
    finally:
        ob.close()

    res = inventory_overlay.reconcile_overlay((str(dirty_dir),), (), max_entries=2)
    assert res["overflowed"] is True
    assert res["evicted_uncovered"] == 0
    with namestore.open_store(namestore.OVERLAY) as store:
        kept = {store.entry(i)[0] for i in range(store.count)}
    assert offline_orphan in kept
    assert str(d_live) in kept

    # 在线卷路径若遇到 PermissionError，lstat 不将其误判为已删除文件
    perm_file = tmp_path / "perm_denied_deck.pptx"
    perm_file.write_bytes(b"ppt")
    ob2 = namestore.NameStoreBuilder(in_memory=True)
    try:
        ob2.add(str(perm_file), 100, 10)
        ob2.add(str(d_live), 100, 10)
        ob2.write(kind=namestore.OVERLAY)
    finally:
        ob2.close()

    real_lstat = os.lstat

    def perm_lstat(p, *a, **kw):
        if "perm_denied_deck.pptx" in str(p):
            raise PermissionError(13, "Access is denied", str(p))
        return real_lstat(p, *a, **kw)

    monkeypatch.setattr(os, "lstat", perm_lstat)
    res2 = inventory_overlay.reconcile_overlay((str(dirty_dir),), (), max_entries=2)
    assert res2["overflowed"] is True
    assert res2["evicted_uncovered"] == 0
    with namestore.open_store(namestore.OVERLAY) as store2:
        kept2 = {store2.entry(i)[0] for i in range(store2.count)}
    assert str(perm_file) in kept2
    assert str(d_live) in kept2
    monkeypatch.setattr(os, "lstat", real_lstat)

    # 同目录内 scandir 仍枚举到 old.docx 但 DirEntry.stat() 抛 PermissionError 时，不因 completed_dirty 误丢该旧记录
    same_dirty_old = dirty_dir / "old_locked_in_dirty.docx"
    same_dirty_old.write_bytes(b"doc")
    ob3 = namestore.NameStoreBuilder(in_memory=True)
    try:
        ob3.add(str(same_dirty_old), 100, 10)
        ob3.add(str(d_live), 100, 10)
        ob3.write(kind=namestore.OVERLAY)
    finally:
        ob3.close()

    real_scandir = os.scandir

    class _PermEntryProxy:
        def __init__(self, inner):
            self._inner = inner

        @property
        def name(self):
            return self._inner.name

        @property
        def path(self):
            return self._inner.path

        def is_dir(self, *a, **kw):
            return self._inner.is_dir(*a, **kw)

        def is_file(self, *a, **kw):
            return self._inner.is_file(*a, **kw)

        def stat(self, *a, **kw):
            if self._inner.name == "old_locked_in_dirty.docx":
                raise PermissionError(13, "Access is denied", self._inner.path)
            return self._inner.stat(*a, **kw)

    class _PermScandirCtx:
        def __init__(self, path):
            self._ctx = real_scandir(path)

        def __enter__(self):
            return (_PermEntryProxy(e) for e in self._ctx.__enter__())

        def __exit__(self, *exc):
            return self._ctx.__exit__(*exc)

    monkeypatch.setattr(os, "scandir", lambda p: _PermScandirCtx(p))
    monkeypatch.setattr(
        os,
        "lstat",
        lambda p, *a, **kw: (_ for _ in ()).throw(PermissionError(13, "Access is denied", str(p)))
        if "old_locked_in_dirty.docx" in str(p)
        else real_lstat(p, *a, **kw),
    )
    res3 = inventory_overlay.reconcile_overlay((str(dirty_dir),), (), max_entries=2)
    assert res3["overflowed"] is True
    assert res3["evicted_uncovered"] == 0
    with namestore.open_store(namestore.OVERLAY) as store3:
        kept3 = {store3.entry(i)[0] for i in range(store3.count)}
    assert str(same_dirty_old) in kept3
    assert str(d_live) in kept3
    monkeypatch.setattr(os, "scandir", real_scandir)
    monkeypatch.setattr(os, "lstat", real_lstat)

    # 2049 槽满：前 2048 条存活、第 2049 条（队尾）已删除，新增 1 条热记录时，
    # lstat 在 8192 预算内找到队尾死项并淘汰，2048 条旧存活文件 + 1 条新热记录 100% 保留
    cap_2049 = 2049
    live_first = tmp_path / "live_head_2049.pptx"
    live_first.write_bytes(b"ppt")
    hot_new = tmp_path / "hot_new_2049.pptx"
    hot_new.write_bytes(b"ppt")
    dead_tail = str(tmp_path / "dead_tail_2049.pptx")
    live_virtual_prefix = str(tmp_path / "v_alive_")
    ob4 = namestore.NameStoreBuilder(in_memory=True)
    try:
        ob4.add(str(live_first), 100, 10)
        for idx in range(1, cap_2049 - 1):
            ob4.add(f"{live_virtual_prefix}{idx}.pptx", 100, 10)
        ob4.add(dead_tail, 100, 10)
        ob4.write(kind=namestore.OVERLAY)
    finally:
        ob4.close()

    fake_st = live_first.stat()

    def virtual_lstat(p, *a, **kw):
        sp = str(p)
        if "v_alive_" in sp:
            return fake_st
        return real_lstat(p, *a, **kw)

    monkeypatch.setattr(os, "lstat", virtual_lstat)
    hot_batch = ((os.path.normcase(str(hot_new)), str(hot_new), 1),)
    res4 = inventory_overlay.reconcile_overlay((), hot_batch, max_entries=cap_2049)
    assert res4["evicted"] == 1
    assert res4["evicted_uncovered"] == 0
    assert res4["overflowed"] is False
    with namestore.open_store(namestore.OVERLAY) as store4:
        kept4 = {store4.entry(i)[0] for i in range(store4.count)}
    assert len(kept4) == cap_2049
    assert str(live_first) in kept4
    assert str(hot_new) in kept4
    assert dead_tail not in kept4

    # 20000 槽（>8192 预算）-> max_entries=2：两条实存孤本无论在队首、首尾各一、队尾或距末尾 64 槽（tail-64），
    # 均被「首 4096 + 尾 4096」双向窗口保护 2/2 保留
    live_second = tmp_path / "live_second_pair.pptx"
    live_second.write_bytes(b"ppt")
    n_big = 20000
    for slots in ((0, 1), (0, n_big - 1), (n_big - 2, n_big - 1), (n_big - 65, n_big - 64)):
        ob5 = namestore.NameStoreBuilder(in_memory=True)
        try:
            for idx in range(n_big):
                if idx == slots[0]:
                    ob5.add(str(live_first), 100, 10)
                elif idx == slots[1]:
                    ob5.add(str(live_second), 100, 10)
                else:
                    ob5.add(str(tmp_path / f"missing_{idx}.pptx"), 100, 10)
            ob5.write(kind=namestore.OVERLAY)
        finally:
            ob5.close()
        res5 = inventory_overlay.reconcile_overlay((str(dirty_dir),), (), max_entries=2)
        assert res5["overflowed"] is True
        with namestore.open_store(namestore.OVERLAY) as store5:
            kept5 = {store5.entry(i)[0] for i in range(store5.count)}
        assert kept5 == {str(live_first), str(live_second)}

    # 40000 槽首尾全为离线卷 X:，中间放 1 条在线死项与 1 条在线活项，常规容量新增 1 条热项：
    # 离线卷不消耗探测预算也不被驱逐，精确找到中间在线死项（lstat=2）且离线孤本 0 丢失
    n_off = 40000
    hot_extra = tmp_path / "hot_extra_40k.pptx"
    hot_extra.write_bytes(b"ppt")
    dead_mid = str(tmp_path / "dead_mid_40k.pptx")
    ob6 = namestore.NameStoreBuilder(in_memory=True)
    try:
        for idx in range(n_off):
            if idx == 19999:
                ob6.add(dead_mid, 100, 10)
            elif idx == 20000:
                ob6.add(str(live_first), 100, 10)
            else:
                ob6.add(f"{offline_drive}\\Off40k\\doc_{idx}.pptx", 100, 10)
        ob6.write(kind=namestore.OVERLAY)
    finally:
        ob6.close()
    res6 = inventory_overlay.reconcile_overlay(
        (), ((os.path.normcase(str(hot_extra)), str(hot_extra), 2),), max_entries=n_off
    )
    assert res6["evicted"] == 1
    assert res6["evicted_uncovered"] == 0
    assert res6["overflowed"] is False
    with namestore.open_store(namestore.OVERLAY) as store6:
        kept6 = {store6.entry(i)[0] for i in range(store6.count)}
    assert len(kept6) == n_off
    assert dead_mid not in kept6
    assert str(live_first) in kept6
    assert str(hot_extra) in kept6
