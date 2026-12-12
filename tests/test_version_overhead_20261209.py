"""2026-12-09 版本管理开销：复用 part 哈希、没变不解析、轻量自检、设置与库位置缓存、体检节流。"""
from __future__ import annotations

import os
import zipfile

import pytest

import fixtures_gen as fx

from pptx_finder import config
from pptx_finder.versioning import store, vault
from pptx_finder.versioning.manager import VersionManager


@pytest.fixture(autouse=True)
def _isolated(tmp_path, monkeypatch):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "appdata"))
    monkeypatch.setenv("PPTUTOR_VERSION_RECONCILE_SEC", "0")
    monkeypatch.setenv("PPTUTOR_VERSION_RECONCILE_COMMON_DIRS", "0")


def _deck(tmp_path, name="d.pptx", body="算力 模型", blob=b""):
    docs = tmp_path / "decks"
    docs.mkdir(exist_ok=True)
    path = docs / name
    fx.make_pptx(path, [{"body": body}, {"body": "第二页"}])
    if blob:
        tmp = path.with_suffix(".t.pptx")
        with zipfile.ZipFile(path) as s, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as d:
            for it in s.infolist():
                d.writestr(it, s.read(it.filename))
            d.writestr("ppt/media/image1.png", blob)
        tmp.replace(path)
    return path


def _edit(path, old: str, new: str):
    tmp = path.with_suffix(".e.pptx")
    with zipfile.ZipFile(path) as s, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as d:
        for it in s.infolist():
            data = s.read(it.filename)
            if it.filename.startswith("ppt/slides/slide"):
                data = data.replace(old.encode(), new.encode())
            d.writestr(it, data)
    tmp.replace(path)


def test_edited_save_reads_only_changed_parts(tmp_path, monkeypatch):
    blob = os.urandom(256 * 1024)
    deck = _deck(tmp_path, blob=blob)
    conn = store.connect(vault.db_path())
    store.init_db(conn)
    assert vault.snapshot(conn, str(deck))
    _edit(deck, "算力", "算力升级")

    opened = []
    real = vault._install_object_stream

    def spy(source, *, part_name=""):
        opened.append(part_name)
        return real(source, part_name=part_name)

    monkeypatch.setattr(vault, "_install_object_stream", spy)
    vid = vault.snapshot(conn, str(deck))
    assert vid
    # 只有改过的那页（及随之变化的部件）重新入池；未变的媒体不再解压、不再写临时文件
    assert "ppt/media/image1.png" not in opened
    assert any(name.startswith("ppt/slides/slide") for name in opened)
    manifest = vault.manifest_for(vault.doc_id_for(str(deck)), vid)
    assert manifest["mode"] == "dedup"
    out = tmp_path / "restored.pptx"
    assert vault.rebuild_to(vault.doc_id_for(str(deck)), vid, str(out))
    assert vault.file_hash(str(out)) == vault.file_hash(str(deck))
    conn.close()


def test_unchanged_save_skips_parsing(tmp_path, monkeypatch):
    deck = _deck(tmp_path)
    conn = store.connect(vault.db_path())
    store.init_db(conn)
    assert vault.snapshot(conn, str(deck))
    calls = []
    real = vault.parse_pptx
    monkeypatch.setattr(vault, "parse_pptx", lambda p: calls.append(p) or real(p))
    os.utime(deck, None)
    assert vault.snapshot(conn, str(deck)) is None
    assert calls == []
    conn.close()


def test_reconcile_metadata_only_churn_stops_copying_but_still_recovers_changes(tmp_path, monkeypatch):
    import time

    p = _deck(tmp_path)
    conn = store.connect(tmp_path / "touch.db")
    mgr = VersionManager(conn)
    first = mgr.snapshot_now(str(p))
    assert first
    touch = time.time() + 60
    os.utime(p, (touch, touch))
    copied = []
    real_copy = vault._copy_source_shared

    def copy(src, dst):
        copied.append(src)
        return real_copy(src, dst)

    monkeypatch.setattr(vault, "_copy_source_shared", copy)
    try:
        for _ in range(4):
            assert mgr.reconcile_known_docs(scan_new_files=False) == 0
        assert len(copied) == 1
        # A save event must still take the normal stable snapshot path.
        assert not mgr.snapshot_now(str(p))
        assert len(copied) == 2
        _edit(p, "模型", "数据")
        os.utime(p, (touch, touch))
        assert mgr.reconcile_known_docs(scan_new_files=False) == 1
        assert len(mgr.list_versions(str(p))) == 2
        assert len(copied) == 3
    finally:
        conn.close()


def test_reconcile_failure_does_not_tag_next_regular_save(tmp_path, monkeypatch):
    import time

    p = _deck(tmp_path)
    conn = store.connect(tmp_path / "after-failure.db")
    mgr = VersionManager(conn)
    try:
        assert mgr.snapshot_now(str(p))
        touch = time.time() + 60
        os.utime(p, (touch, touch))
        snapshot = mgr.snapshot_now
        calls = []

        def wrapped(path, notify=True):
            calls.append(path)
            if len(calls) == 1:
                raise vault.SnapshotSourceError("busy")
            return snapshot(path, notify=notify)

        monkeypatch.setattr(mgr, "snapshot_now", wrapped)
        assert not mgr.reconcile_known_docs(scan_new_files=False)
        assert calls == [str(p)]
        assert not mgr.snapshot_now(str(p))
        assert not mgr._reconciled_digests
        assert not mgr.reconcile_known_docs(scan_new_files=False)
        assert mgr._reconciled_digests
        assert not mgr.reconcile_known_docs(scan_new_files=False)
        assert len(calls) == 3
    finally:
        conn.close()


def test_reconcile_does_not_reuse_digest_when_recovery_point_disappears(tmp_path):
    import time

    p = _deck(tmp_path)
    conn = store.connect(tmp_path / "repair.db")
    mgr = VersionManager(conn)
    try:
        version_id = mgr.snapshot_now(str(p))
        touch = time.time() + 60
        os.utime(p, (touch, touch))
        assert not mgr.reconcile_known_docs(scan_new_files=False)
        doc_id = store.get_doc_by_path(conn, str(p))["doc_id"]
        assert doc_id in mgr._reconciled_digests
        vault._manifest_path(doc_id, version_id).unlink()
        assert mgr.reconcile_known_docs(scan_new_files=False) == 1
        latest = store.latest_version(conn, doc_id)
        assert latest["version_id"] != version_id
        assert vault._recovery_structure_available(doc_id, latest["version_id"])
    finally:
        conn.close()


def test_part_hash_cache_never_applies_to_another_file(tmp_path):
    a = _deck(tmp_path, "a.pptx", body="甲")
    b = _deck(tmp_path, "b.pptx", body="乙")
    with vault.stable_snapshot_source(str(a)) as stable_a:
        vault.file_hash(stable_a)
        assert vault._recall_part_hashes(stable_a)
        assert vault._recall_part_hashes(str(b)) is None
        assert vault._recall_part_hashes(str(a)) is None     # 原文件本身也不复用


def test_fast_verify_rejects_missing_object_and_wrong_hash(tmp_path):
    deck = _deck(tmp_path, blob=os.urandom(4096))
    did = vault.doc_id_for(str(deck))
    chash = vault.file_hash(str(deck))
    names, parts = vault._dedup_store(did, str(deck))
    assert vault._verify(did, names, parts, expected_hash=chash) is True
    assert vault._verify(did, names, parts, expected_hash="pkg:deadbeef") is False
    victim = vault._object_path(did, parts["ppt/media/image1.png"])
    victim.unlink()
    vault._VERIFIED_OBJECT_PATHS.clear()
    assert vault._verify(did, names, parts, expected_hash=chash) is False


def test_ui_settings_cache_sees_every_write():
    config.update_ui_settings(theme="cloud")
    assert config.load_ui_settings()["theme"] == "cloud"
    first = config.load_ui_settings()
    first["theme"] = "mutated-by-caller"            # 调用方改返回值不能污染缓存
    assert config.load_ui_settings()["theme"] == "cloud"
    config.update_ui_settings(theme="ink")
    assert config.load_ui_settings()["theme"] == "ink"


def test_vault_dir_cache_follows_location_change(tmp_path):
    default = vault.vault_dir()
    other = tmp_path / "elsewhere-vault"
    config.set_version_vault_dir(str(other))
    try:
        assert vault.vault_dir() == other and other.is_dir()
    finally:
        config.set_version_vault_dir("")
    assert vault.vault_dir() == default


def test_quick_audit_runs_at_most_daily(tmp_path, monkeypatch):
    deck = _deck(tmp_path)
    mgr = VersionManager(index_roots=[str(deck.parent)])
    try:
        assert mgr.snapshot_now(str(deck), notify=False)
        calls = []
        real = mgr.audit_repository
        monkeypatch.setattr(mgr, "audit_repository", lambda **kw: calls.append(kw) or real(**kw))
        mgr.run_vault_maintenance()
        mgr.run_vault_maintenance()
        assert len(calls) == 1
        assert mgr._vault_maintenance_result["audit"].get("skipped")
        mgr._vault_quick_audit_interval_sec = 0
        mgr.run_vault_maintenance()
        assert len(calls) == 2
    finally:
        mgr.stop()


def test_new_objects_flush_in_parallel_and_failures_fall_back_to_full(tmp_path, monkeypatch):
    deck = _deck(tmp_path, blob=os.urandom(2048))
    conn = store.connect(vault.db_path())
    store.init_db(conn)
    threads = set()
    real = vault._write_fsync_replace

    def spy(objects, dest, data):
        import threading
        threads.add(threading.current_thread().name)
        return real(objects, dest, data)

    monkeypatch.setattr(vault, "_write_fsync_replace", spy)
    vid = vault.snapshot(conn, str(deck))
    assert vid and threads and all(t.startswith("PptDoctor-VaultFsync") for t in threads)
    did = vault.doc_id_for(str(deck))
    assert vault.manifest_for(did, vid)["mode"] == "dedup"
    leftovers = [p for p in vault._global_objects_dir().iterdir() if p.name.startswith(".object-")]
    assert leftovers == []

    # 刷盘失败：本次不留残缺的 dedup 版本，退回整份 full 兜底
    deck2 = _deck(tmp_path, "e.pptx", body="全新内容一", blob=os.urandom(2048))

    def boom(objects, dest, data):
        real(objects, dest, data)
        raise OSError("disk full")

    monkeypatch.setattr(vault, "_write_fsync_replace", boom)
    vid2 = vault.snapshot(conn, str(deck2))
    assert vid2 and vault.manifest_for(vault.doc_id_for(str(deck2)), vid2)["mode"] == "full"
    conn.close()


# ---------------------------------------------------------------- 评审 P1 回归（Antigravity 2026-12-09）
def _snapshot_edit_and_restore(tmp_path, conn, deck, tamper):
    assert vault.snapshot(conn, str(deck))
    did = vault.doc_id_for(str(deck))
    tamper(did)
    _edit(deck, "算力", "算力再改")
    vid = vault.snapshot(conn, str(deck))
    mode = vault.manifest_for(did, vid)["mode"]
    out = tmp_path / f"restored-{vid}.pptx"
    assert vault.rebuild_to(did, vid, str(out)), f"mode={mode} 的新版本恢复不出来"
    return mode


def test_p1_1_corrupt_raw_object_is_not_vouched_for_by_packed_copy(tmp_path):
    deck = _deck(tmp_path)
    conn = store.connect(vault.db_path())
    store.init_db(conn)

    def tamper(did):
        # 让某个共享 xml 零件的「原始件」坏掉，同时池里还有它完好的压缩件
        objects = vault._global_objects_dir()
        packed = next(p for p in objects.iterdir() if p.name.endswith(vault._OBJECT_Z_SUFFIX))
        raw = objects / packed.name[: -len(vault._OBJECT_Z_SUFFIX)]
        raw.write_bytes(b"corrupt")
        vault._VERIFIED_OBJECT_PATHS.clear()

    _snapshot_edit_and_restore(tmp_path, conn, deck, tamper)
    conn.close()


def test_p1_2_object_corrupted_in_place_after_verification_is_caught(tmp_path):
    deck = _deck(tmp_path, blob=os.urandom(8192))
    conn = store.connect(vault.db_path())
    store.init_db(conn)

    def tamper(did):
        manifest = vault.manifest_for(did, store.latest_version(conn, did)["version_id"])
        media = vault._object_path(did, manifest["parts"]["ppt/media/image1.png"])
        size = media.stat().st_size
        media.write_bytes(b"\0" * size)          # 原地清零，大小不变；缓存不清

    _snapshot_edit_and_restore(tmp_path, conn, deck, tamper)
    conn.close()


def test_p1_3_duplicate_part_names_fall_back_to_full(tmp_path):
    deck = _deck(tmp_path)
    with zipfile.ZipFile(deck, "a") as z:
        import warnings
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            z.writestr("docProps/dup.xml", "<a/>")
            z.writestr("docProps/dup.xml", "<b/>")
    conn = store.connect(vault.db_path())
    store.init_db(conn)
    vid = vault.snapshot(conn, str(deck))
    did = vault.doc_id_for(str(deck))
    assert vault.manifest_for(did, vid)["mode"] == "full"
    assert vault.audit_repository(conn, deep=False)["ok"]
    conn.close()


def test_p1_4_failed_quick_audit_is_not_throttled_and_survives_restart(tmp_path):
    deck = _deck(tmp_path, blob=os.urandom(4096))
    mgr = VersionManager(index_roots=[str(deck.parent)])
    try:
        vid = mgr.snapshot_now(str(deck), notify=False)
        mgr.run_vault_maintenance()                          # 第一次：通过并开始节流
        assert mgr._vault_maintenance_result["audit"]["ok"]
        did = vault.doc_id_for(str(deck))
        media = vault._object_path(did, vault.manifest_for(did, vid)["parts"]["ppt/media/image1.png"])
        media.unlink()
        vault._VERIFIED_OBJECT_PATHS.clear()
        mgr._vault_quick_audit_interval_sec = 0
        mgr.run_vault_maintenance()                          # 查出问题
        assert not mgr._vault_maintenance_result["audit"]["ok"]
        mgr._vault_quick_audit_interval_sec = 24 * 3600
        mgr.run_vault_maintenance()                          # 有隔离版本：不节流，继续复检
        assert not mgr._vault_maintenance_result["audit"].get("skipped")
    finally:
        mgr.stop()
    mgr2 = VersionManager(index_roots=[str(deck.parent)])    # 模拟重启
    try:
        mgr2.run_vault_maintenance()
        assert not mgr2._vault_maintenance_result["audit"].get("skipped")
        assert not mgr2._vault_maintenance_result["audit"]["ok"]
    finally:
        mgr2.stop()


def test_p1_4_healthy_skip_after_restart_reports_last_verdict(tmp_path):
    deck = _deck(tmp_path)
    mgr = VersionManager(index_roots=[str(deck.parent)])
    try:
        mgr.snapshot_now(str(deck), notify=False)
        mgr.run_vault_maintenance()
    finally:
        mgr.stop()
    mgr2 = VersionManager(index_roots=[str(deck.parent)])
    try:
        mgr2.run_vault_maintenance()
        audit = mgr2._vault_maintenance_result["audit"]
        assert audit.get("skipped") and audit.get("ok") and audit.get("versions_checked", 1)
    finally:
        mgr2.stop()


def test_p1_5_same_size_settings_writes_never_return_stale_values(tmp_path):
    a, b = str(tmp_path / "vaultA"), str(tmp_path / "vaultB")
    try:
        for _ in range(30):
            config.set_version_vault_dir(a)
            assert config.get_version_vault_dir() == a and vault.vault_dir() == tmp_path / "vaultA"
            config.set_version_vault_dir(b)
            assert config.get_version_vault_dir() == b and vault.vault_dir() == tmp_path / "vaultB"
    finally:
        config.set_version_vault_dir("")


def test_p2_1_part_hashes_are_only_reused_for_stable_copies(tmp_path):
    deck = _deck(tmp_path, body="甲")
    vault.file_hash(str(deck))                      # 直接对用户文件算：不记
    assert vault._recall_part_hashes(str(deck)) is None
    with vault.stable_snapshot_source(str(deck)) as stable:
        vault.file_hash(stable)
        assert vault._recall_part_hashes(stable)
    assert vault._recall_part_hashes(stable) is None
