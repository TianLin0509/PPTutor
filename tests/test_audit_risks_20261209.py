"""2026-12-09 Antigravity 查漏补缺 R1/R2/R3/R5/R6 回归。"""
from __future__ import annotations

import gzip
import os
import shutil
import stat
import sys
import zipfile

import pytest
import xxhash

import fixtures_gen as fx

from pptx_finder.versioning import store, vault
from pptx_finder.versioning.manager import VersionManager


@pytest.fixture(autouse=True)
def _isolated(tmp_path, monkeypatch):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "appdata"))
    monkeypatch.setenv("PPTUTOR_VERSION_RECONCILE_SEC", "0")
    monkeypatch.setenv("PPTUTOR_VERSION_RECONCILE_COMMON_DIRS", "0")
    vault._VERIFIED_OBJECT_PATHS.clear()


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


def _conn():
    conn = store.connect(vault.db_path())
    store.init_db(conn)
    return conn


# ---------------------------------------------------------------- R1
def test_r1_truncated_object_is_not_recoverable_and_unchanged_save_self_heals(tmp_path):
    deck = _deck(tmp_path, blob=os.urandom(4096))
    conn = _conn()
    vid = vault.snapshot(conn, str(deck))
    did = vault.doc_id_for(str(deck))
    assert vault._recovery_structure_available(did, vid)
    media = vault._object_path(did, vault.manifest_for(did, vid)["parts"]["ppt/media/image1.png"])
    media.write_bytes(b"")                                # 被截成 0 字节
    vault._VERIFIED_OBJECT_PATHS.clear()
    assert not vault._recovery_structure_available(did, vid)
    vid2 = vault.snapshot(conn, str(deck))                # 内容没变，但旧恢复点已坏：补存一版
    assert vid2 and vid2 != vid
    assert vault._recovery_structure_available(did, vid2)
    conn.close()


def test_r1_zero_byte_full_snapshot_is_not_recoverable(tmp_path, monkeypatch):
    deck = _deck(tmp_path)
    conn = _conn()
    monkeypatch.setattr(vault, "_verify", lambda *a, **k: False)   # 逼出 full 兜底
    vid = vault.snapshot(conn, str(deck))
    did = vault.doc_id_for(str(deck))
    assert vault.manifest_for(did, vid)["mode"] == "full"
    assert vault._recovery_structure_available(did, vid)
    vault.version_file(did, vid).write_bytes(b"")
    assert not vault._recovery_structure_available(did, vid)
    conn.close()


def test_r1_empty_content_object_is_still_plausible(tmp_path):
    objects = tmp_path / "objs"
    objects.mkdir()
    empty = objects / vault._EMPTY_OBJECT_HASH
    empty.write_bytes(b"")
    assert xxhash.xxh64(b"").hexdigest() == vault._EMPTY_OBJECT_HASH
    assert vault._object_size_plausible(empty, vault._EMPTY_OBJECT_HASH)
    other = objects / "0123456789abcdef"
    other.write_bytes(b"")
    assert not vault._object_size_plausible(other, "0123456789abcdef")
    packed = objects / ("0123456789abcdef" + vault._OBJECT_Z_SUFFIX)
    packed.write_bytes(b"\x1f\x8b")
    assert not vault._object_size_plausible(packed, "0123456789abcdef")


def test_r1_corrupt_restore_resets_quick_audit_throttle(tmp_path):
    deck = _deck(tmp_path)
    mgr = VersionManager(index_roots=[str(deck.parent)])
    try:
        mgr.snapshot_now(str(deck), notify=False)
        mgr.run_vault_maintenance()
        assert float(store.get_meta(mgr._conn, "vault_quick_audit_last_success", "0")) > 0
        mgr._note_restore_error(vault.REBUILD_ERR_LOCKED)          # 占用不算坏件
        assert float(store.get_meta(mgr._conn, "vault_quick_audit_last_success", "0")) > 0
        mgr._note_restore_error(vault.REBUILD_ERR_CORRUPT)
        assert store.get_meta(mgr._conn, "vault_quick_audit_last_success", "") == "0"
        mgr.run_vault_maintenance()                                 # 下次维护立刻复检
        assert not mgr._vault_maintenance_result["audit"].get("skipped")
    finally:
        mgr.stop()


# ---------------------------------------------------------------- R2
def _both_forms(did, vid, part="ppt/slides/slide1.xml"):
    object_hash = vault.manifest_for(did, vid)["parts"][part]
    objects = vault._global_objects_dir()
    raw, packed = objects / object_hash, objects / (object_hash + vault._OBJECT_Z_SUFFIX)
    data = gzip.decompress(packed.read_bytes()) if packed.exists() else raw.read_bytes()
    return object_hash, raw, packed, data


def test_r2_deep_audit_checks_the_copy_restore_actually_reads(tmp_path):
    deck = _deck(tmp_path)
    conn = _conn()
    vid = vault.snapshot(conn, str(deck))
    did = vault.doc_id_for(str(deck))
    object_hash, raw, packed, data = _both_forms(did, vid)
    packed.write_bytes(gzip.compress(data))            # 好的压缩件
    raw.write_bytes(b"X" * len(data))                  # 坏的原始件（恢复时读它）
    vault._VERIFIED_OBJECT_PATHS.clear()
    active, forms = vault._scan_global_objects()
    assert active[object_hash] == raw and set(forms[object_hash]) == {raw, packed}
    report = vault.audit_repository(conn, deep=True)
    assert not report["ok"] and report["hash_errors"] >= 1
    conn.close()


def test_r2_gc_removes_every_form_of_unreferenced_object(tmp_path):
    deck = _deck(tmp_path)
    conn = _conn()
    vault.snapshot(conn, str(deck))
    objects = vault._global_objects_dir()
    data = b"orphan-content" * 50
    h = xxhash.xxh64(data).hexdigest()
    (objects / h).write_bytes(data)
    (objects / (h + vault._OBJECT_Z_SUFFIX)).write_bytes(gzip.compress(data))
    result = vault.collect_garbage(conn, dry_run=False)
    assert not result["aborted"] and result["objects_removed"] == 2
    assert not (objects / h).exists() and not (objects / (h + vault._OBJECT_Z_SUFFIX)).exists()
    conn.close()


# ---------------------------------------------------------------- R3
def test_r3_transient_permission_error_on_rename_is_retried(tmp_path, monkeypatch):
    deck = _deck(tmp_path, blob=os.urandom(2048))
    conn = _conn()
    real_replace = os.replace
    failures = {"n": 0}

    def flaky(src, dst):
        if ".object-" in os.fspath(src) and failures["n"] < 6:
            failures["n"] += 1
            raise PermissionError(13, "locked by scanner")
        return real_replace(src, dst)

    monkeypatch.setattr(vault.os, "replace", flaky)
    vid = vault.snapshot(conn, str(deck))
    did = vault.doc_id_for(str(deck))
    assert failures["n"] == 6
    assert vault.manifest_for(did, vid)["mode"] == "dedup"
    leftovers = [p for p in vault._global_objects_dir().iterdir() if p.name.startswith(".object-")]
    assert leftovers == []
    assert vault.audit_repository(conn, deep=True)["ok"]
    conn.close()


def test_r3_in_flight_objects_are_bounded(tmp_path, monkeypatch):
    import threading
    import time

    seen = {"now": 0, "max": 0}
    lock = threading.Lock()
    real = vault._write_fsync_replace

    def slow(objects, dest, data):
        with lock:
            seen["now"] += 1
            seen["max"] = max(seen["max"], seen["now"])
        time.sleep(0.01)
        try:
            return real(objects, dest, data)
        finally:
            with lock:
                seen["now"] -= 1

    monkeypatch.setattr(vault, "_write_fsync_replace", slow)
    objects = tmp_path / "objs"
    objects.mkdir()
    with vault._parallel_installs() as batch:
        for i in range(60):
            data = f"part-{i}".encode() * 10
            batch.submit(objects, xxhash.xxh64(data).hexdigest(), data)
    assert len(list(objects.iterdir())) == 60
    assert seen["max"] <= vault._ParallelInstalls._WORKERS


# ---------------------------------------------------------------- R5
@pytest.mark.skipif(sys.platform != "win32", reason="Windows share-mode semantics")
def test_r5_stable_copy_does_not_block_save_by_rename(tmp_path, monkeypatch):
    src = tmp_path / "deck.pptx"
    src.write_bytes(b"A" * (3 << 20))
    newer = tmp_path / "~WRL0001.tmp"
    newer.write_bytes(b"B" * 100)
    renamed = {}
    real_copy = shutil.copyfileobj

    backup = tmp_path / "~WRL0002.tmp"

    def powerpoint_safe_save():
        os.rename(src, backup)                     # 原文件改名让开（需要对方共享删除）
        os.rename(newer, src)                      # 新内容改名就位
        os.unlink(backup)

    def copy_and_save_midway(fsrc, fdst, length=0):
        fdst.write(fsrc.read(1 << 20))
        powerpoint_safe_save()
        renamed["ok"] = True
        return real_copy(fsrc, fdst, length or (1 << 20))

    # 对照：普通打开（shutil.copyfile 的方式）会挡住这一步
    with open(src, "rb"):
        with pytest.raises(PermissionError):
            os.rename(src, backup)

    monkeypatch.setattr(vault.shutil, "copyfileobj", copy_and_save_midway)
    dst = tmp_path / "copy.pptx"
    vault._copy_source_shared(str(src), str(dst))
    assert renamed.get("ok")
    assert dst.read_bytes() == b"A" * (3 << 20)    # 句柄读的仍是旧内容，整份一致
    assert src.read_bytes() == b"B" * 100


@pytest.mark.skipif(sys.platform != "win32", reason="Windows only")
def test_r5_copy_of_missing_source_raises_oserror(tmp_path):
    with pytest.raises(FileNotFoundError):
        vault._copy_source_shared(str(tmp_path / "nope.pptx"), str(tmp_path / "out.pptx"))


# ---------------------------------------------------------------- R6
def test_r6_full_fallback_from_read_only_deck_is_deletable(tmp_path, monkeypatch):
    deck = _deck(tmp_path)
    os.chmod(deck, stat.S_IREAD)
    try:
        conn = _conn()
        monkeypatch.setattr(vault, "_verify", lambda *a, **k: False)
        vid = vault.snapshot(conn, str(deck))
        did = vault.doc_id_for(str(deck))
        full = vault.version_file(did, vid)
        assert full.exists() and os.access(full, os.W_OK)
        vault.delete_version_artifacts(did, vid)
        assert not full.exists()
        conn.close()
    finally:
        os.chmod(deck, stat.S_IWRITE | stat.S_IREAD)


def test_r6_unlink_clears_read_only_bit(tmp_path):
    f = tmp_path / "ro.pptx"
    f.write_bytes(b"x")
    os.chmod(f, stat.S_IREAD)
    vault._unlink_with_retry(f)
    assert not f.exists()


# ---------------------------------------------------------------- R4
def test_r4_delete_only_touches_names_still_in_hot_layer():
    from pptx_finder.hot_names import HotNames

    hot = HotNames()
    assert hot.note_deleted(r"C:\old\folded.txt") == (False, False)   # 不在热层：忽略
    assert len(hot) == 0 and hot.unpublished_count() == 0

    hot.note(r"C:\new\fresh.txt")                                     # 没落过盘 → 直接摘掉
    assert hot.note_deleted(r"C:\new\fresh.txt") == (True, False)
    assert len(hot) == 0 and hot.unpublished_count() == 0

    hot.note(r"C:\new\on_disk.txt")                                   # 已落盘 → 复核但不进待推送
    hot.mark_written(hot.snapshot())
    seq_before = hot.snapshot()[0][2]
    assert hot.note_deleted(r"C:\new\on_disk.txt") == (False, True)
    assert hot.unpublished_count() == 0
    (key, _path, seq, reuse), = hot.write_snapshot(reuse=True)
    assert seq > seq_before and reuse == 0                             # 下次落盘重新 stat


def test_r4_real_journal_order_never_drops_existing_file(tmp_path):
    """真实流水账派发顺序（评审 P1）：改名就位的 changed(P) 在前、旧备份删除的
    deleted(P) 在后。P 仍存在，绝不能当删除发出去。"""
    from pptx_finder import app as app_mod

    changed, deleted = [], []

    class _Bridge:
        def emit_names_changed(self, batch):
            changed.append(list(batch))

        def emit_names_deleted(self, batch):
            deleted.append(list(batch))

        def emit_journal_gap(self, root, reason):
            pass

    class _Win:
        def set_version_manager(self, _m):
            pass

    class _Manager:
        def stop(self):
            pass

    runtime = app_mod._FeatureRuntime(_Win(), _Manager(), _Bridge())
    runtime._names_thread = object()
    try:
        deck = tmp_path / "Book1.xlsx"
        deck.write_bytes(b"x")
        runtime._on_name_changed(str(deck))      # 新文件改名就位
        runtime._on_name_deleted(str(deck))      # 旧备份删除，缓存里记的是原路径
        runtime._flush_names()
        assert changed == [[str(deck)]] and deleted == []

        # 只报了删除、但路径上其实有文件（删后重建）：改走「改过」通道
        changed.clear()
        runtime._on_name_deleted(str(deck))
        runtime._flush_names()
        assert changed == [[str(deck)]] and deleted == []

        # 真删了：才发删除
        gone = tmp_path / "tmp.txt"
        runtime._on_name_deleted(str(gone))
        runtime._flush_names()
        assert deleted == [[str(gone)]]
    finally:
        runtime._names_thread = None
