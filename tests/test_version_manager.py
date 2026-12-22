"""manager 编排测试（不起 watchdog 实时监听，单测逻辑；实时监听走 E2E）。

新架构：谁变管谁——任何 .pptx 保存即 snapshot_now，第一次见到该文件就建 v1。
"""
from __future__ import annotations

import os
import time

import fixtures_gen as fx
import pytest

from pptx_finder.parser import parse_pptx
from pptx_finder.versioning import store, vault
from pptx_finder.versioning.manager import VersionManager


@pytest.fixture(autouse=True)
def _isolated_version_data_dir(monkeypatch, tmp_path):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "appdata"))


def _mgr():
    return VersionManager()


def test_snapshot_any_pptx_builds_v1(tmp_path):
    """谁变管谁：任何 .pptx 保存都建版本，无需预先登记目录（第一次=v1）。"""
    p = tmp_path / "a.pptx"
    fx.make_pptx(p, [{"body": "算力 集群"}])
    mgr = _mgr()
    assert mgr.snapshot_now(str(p))            # 第一次见 → v1
    assert len(mgr.list_versions(str(p))) == 1
    assert mgr.snapshot_now(str(p)) is None     # 没变 → 跳过


def test_project_dist_is_not_added_to_version_vault(tmp_path):
    project = tmp_path / "project"
    dist = project / "dist"
    dist.mkdir(parents=True)
    (project / "pyproject.toml").write_text("[project]\nname='demo'\n", encoding="utf-8")
    deck = dist / "generated.pptx"
    fx.make_pptx(deck, [{"body": "generated copy"}])
    mgr = _mgr()

    assert mgr.snapshot_now(str(deck)) is None
    assert mgr.list_versions(str(deck)) == []


def test_explicit_project_output_root_supports_snapshot_move_and_reopen(tmp_path):
    project = tmp_path / "project"
    output = project / "build"
    output.mkdir(parents=True)
    (project / "pyproject.toml").write_text("[project]\nname='demo'\n", encoding="utf-8")
    original = output / "original.pptx"
    moved = output / "moved.pptx"
    fx.make_pptx(original, [{"body": "v1"}])
    mgr = VersionManager(
        store.connect(tmp_path / "explicit-output-vault.db"),
        index_roots=[str(output)],
    )

    assert mgr.snapshot_now(str(original))
    original.rename(moved)
    assert mgr.move_path(str(original), str(moved)) is True
    fx.make_pptx(moved, [{"body": "v2"}])
    future = time.time() + 3
    os.utime(moved, (future, future))
    mgr.document_opened(str(moved))
    assert len(mgr.list_versions(str(moved))) == 2


def test_save_creates_version_and_skips_unchanged(tmp_path):
    p = tmp_path / "a.pptx"
    fx.make_pptx(p, [{"body": "v1"}])
    mgr = _mgr()
    assert mgr.snapshot_now(str(p))             # 首版
    assert mgr.snapshot_now(str(p)) is None      # 没变 → 跳过
    fx.make_pptx(p, [{"body": "v2 改了"}])
    assert mgr.snapshot_now(str(p))              # 变了 → 记
    assert len(mgr.list_versions(str(p))) == 2


def test_summary_stats_separates_protected_versions_and_rollback_docs(tmp_path):
    p1 = tmp_path / "one-version.pptx"
    p2 = tmp_path / "rollback-ready.pptx"
    fx.make_pptx(p1, [{"body": "only v1"}])
    fx.make_pptx(p2, [{"body": "v1"}])
    mgr = _mgr()
    assert mgr.snapshot_now(str(p1))
    assert mgr.snapshot_now(str(p2))
    fx.make_pptx(p2, [{"body": "v2 changed"}])
    assert mgr.snapshot_now(str(p2))

    stats = mgr.summary_stats()

    assert stats["protected_docs"] == 2
    assert stats["total_versions"] == 3
    assert stats["rollback_docs"] == 1
    assert stats["single_version_docs"] == 1


def test_restore_old_keeps_current(tmp_path, monkeypatch):
    monkeypatch.setattr("pptx_finder.actions.presentation_open_state", lambda path: False)
    p = tmp_path / "a.pptx"
    fx.make_pptx(p, [{"body": "原始 OLDX"}])
    mgr = _mgr()
    mgr.snapshot_now(str(p))
    v1 = mgr.list_versions(str(p))[0]["version_id"]
    fx.make_pptx(p, [{"body": "改后 NEWX"}])
    mgr.snapshot_now(str(p))
    # 恢复 v1（覆盖原文件）→ 恢复前会先把当前(NEWX)也留一版（已是最新则跳过）
    assert mgr.restore_to(str(p), v1)
    txt = "".join(pg.raw_text for pg in parse_pptx(str(p)).pages)
    assert "OLDX" in txt
    assert len(mgr.list_versions(str(p))) == 3      # 恢复本身也记一版：最上面永远是「现在」


def test_list_versions_by_doc_details_uses_fresh_connection_not_ui_read_conn(tmp_path):
    p = tmp_path / "a.pptx"
    fx.make_pptx(p, [{"body": "v1"}])
    mgr = _mgr()
    mgr.snapshot_now(str(p))
    did = vault.doc_id_for(str(p))

    class BrokenReadConn:
        def execute(self, *args, **kwargs):
            raise AssertionError("background version list must not use UI read connection")

    mgr._read_conn = BrokenReadConn()

    rows = mgr.list_versions_by_doc_details(did)

    assert rows
    assert rows[0]["version_id"]
    assert rows[0]["page_count"] == 1


def test_list_versions_details_uses_fresh_connection_not_ui_read_conn(tmp_path):
    p = tmp_path / "a.pptx"
    fx.make_pptx(p, [{"body": "v1"}])
    mgr = _mgr()
    mgr.snapshot_now(str(p))

    class BrokenReadConn:
        def execute(self, *args, **kwargs):
            raise AssertionError("background file version detail must not use UI read connection")

    mgr._read_conn = BrokenReadConn()

    rows = mgr.list_versions_details(str(p))

    assert rows
    assert rows[0]["version_id"]
    assert rows[0]["page_count"] == 1


def test_list_versions_details_includes_summary_and_preview_fields(tmp_path):
    p = tmp_path / "a.pptx"
    fx.make_pptx(p, [{"body": "v1"}])
    mgr = VersionManager(store.connect(tmp_path / "summary-vault.db"))
    assert mgr.snapshot_now(str(p))
    fx.make_pptx(p, [{"body": "v2 changed"}])
    assert mgr.snapshot_now(str(p))

    rows = mgr.list_versions_details(str(p))

    assert len(rows) == 2
    assert rows[0]["changed"]
    assert "thumb_path" in rows[0]


def test_version_store_init_migrates_preview_columns(tmp_path):
    conn = store.connect(tmp_path / "old-vault.db")
    conn.execute(
        """CREATE TABLE versions(
           version_id TEXT PRIMARY KEY, doc_id TEXT NOT NULL, ts REAL DEFAULT 0,
           session_id TEXT DEFAULT '', page_count INTEGER DEFAULT 0, size INTEGER DEFAULT 0,
           content_hash TEXT DEFAULT ''
        )"""
    )

    store.init_db(conn)

    cols = {row["name"] for row in conn.execute("PRAGMA table_info(versions)").fetchall()}
    assert {"changed", "thumb_path"} <= cols


def test_list_docs_details_uses_fresh_connection_not_ui_read_conn(tmp_path):
    p = tmp_path / "a.pptx"
    fx.make_pptx(p, [{"body": "v1"}])
    mgr = _mgr()
    mgr.snapshot_now(str(p))

    class BrokenReadConn:
        def execute(self, *args, **kwargs):
            raise AssertionError("background doc list must not use UI read connection")

    mgr._read_conn = BrokenReadConn()

    rows = mgr.list_docs_details()

    assert rows
    assert rows[0]["path"].endswith("a.pptx")


def test_recover_deleted_file(tmp_path):
    p = tmp_path / "a.pptx"
    fx.make_pptx(p, [{"body": "重要内容 KEEPME"}])
    mgr = _mgr()
    mgr.snapshot_now(str(p))
    did = vault.doc_id_for(str(p))
    p.unlink()                       # 误删原文件
    assert mgr.scan_deleted() == 1   # 标记 deleted
    assert store.get_doc(mgr._conn, did)["status"] == "deleted"
    assert mgr.recover(did)          # 从版本库重建回原路径
    assert p.exists()
    txt = "".join(pg.raw_text for pg in parse_pptx(str(p)).pages)
    assert "KEEPME" in txt
    assert store.get_doc(mgr._conn, did)["status"] == "active"  # 恢复后回 active
