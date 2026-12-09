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


def test_part_hash_cache_never_applies_to_another_file(tmp_path):
    a = _deck(tmp_path, "a.pptx", body="甲")
    b = _deck(tmp_path, "b.pptx", body="乙")
    vault.file_hash(str(a))
    assert vault._recall_part_hashes(str(a))
    assert vault._recall_part_hashes(str(b)) is None
    _edit(a, "甲", "甲乙丙")                       # 同一路径内容变了：大小/时间变 → 作废
    assert vault._recall_part_hashes(str(a)) is None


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
    real = vault._fsync_and_replace

    def spy(tmp, dest):
        import threading
        threads.add(threading.current_thread().name)
        return real(tmp, dest)

    monkeypatch.setattr(vault, "_fsync_and_replace", spy)
    vid = vault.snapshot(conn, str(deck))
    assert vid and threads and all(t.startswith("PptDoctor-VaultFsync") for t in threads)
    did = vault.doc_id_for(str(deck))
    assert vault.manifest_for(did, vid)["mode"] == "dedup"
    leftovers = [p for p in vault._global_objects_dir().iterdir() if p.name.startswith(".object-")]
    assert leftovers == []

    # 刷盘失败：本次不留残缺的 dedup 版本，退回整份 full 兜底
    deck2 = _deck(tmp_path, "e.pptx", body="全新内容一", blob=os.urandom(2048))

    def boom(tmp, dest):
        real(tmp, dest)
        raise OSError("disk full")

    monkeypatch.setattr(vault, "_fsync_and_replace", boom)
    vid2 = vault.snapshot(conn, str(deck2))
    assert vid2 and vault.manifest_for(vault.doc_id_for(str(deck2)), vid2)["mode"] == "full"
    conn.close()
