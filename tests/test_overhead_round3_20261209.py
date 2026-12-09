"""2026-12-09 第三轮：启动全表核对节流（Top2）、存储上限按需维护（Top3）。"""
from __future__ import annotations

import time
from types import SimpleNamespace

import pytest

import fixtures_gen as fx

from pptx_finder import __version__, db
from pptx_finder.versioning import vault
from pptx_finder.versioning.manager import VersionManager


@pytest.fixture(autouse=True)
def _isolated(tmp_path, monkeypatch):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "appdata"))
    monkeypatch.setenv("PPTUTOR_VERSION_RECONCILE_SEC", "0")
    monkeypatch.setenv("PPTUTOR_VERSION_RECONCILE_COMMON_DIRS", "0")


def test_full_fts_verify_runs_after_upgrade_or_weekly(tmp_path):
    from pptx_finder.ui.main_window import MainWindow

    conn = db.connect(tmp_path / "i.db")
    db.init_db(conn)
    fake = SimpleNamespace(_conn=conn, _closing=False,
                           _META_FTS_FULL_VERIFY=MainWindow._META_FTS_FULL_VERIFY,
                           _FTS_FULL_VERIFY_MAX_AGE_SEC=MainWindow._FTS_FULL_VERIFY_MAX_AGE_SEC)
    due = lambda: MainWindow._fts_full_verify_due(fake)            # noqa: E731
    assert due()                                                   # 从没核过
    MainWindow._note_fts_full_verified(fake, None)                 # 核对抛错：不记账
    assert due()
    MainWindow._note_fts_full_verified(fake, "ok")
    assert not due()                                               # 同版本、7 天内：跳过
    db.set_meta(conn, MainWindow._META_FTS_FULL_VERIFY, f"0.0.1@{time.time():.0f}")
    assert due()                                                   # 换了版本
    old = time.time() - MainWindow._FTS_FULL_VERIFY_MAX_AGE_SEC - 10
    db.set_meta(conn, MainWindow._META_FTS_FULL_VERIFY, f"{__version__}@{old:.0f}")
    assert due()                                                   # 超过一周
    conn.close()


def test_storage_limit_skips_db_hygiene_when_under_limit(tmp_path, monkeypatch):
    docs = tmp_path / "decks"
    docs.mkdir()
    deck = docs / "d.pptx"
    fx.make_pptx(deck, [{"body": "算力"}])
    calls = []
    real = vault.maintain_db
    monkeypatch.setattr(vault, "maintain_db", lambda conn, **kw: calls.append(1) or real(conn, **kw))
    mgr = VersionManager(index_roots=[str(docs)])
    try:
        mgr.snapshot_now(str(deck), notify=False)
        calls.clear()
        state = mgr.apply_storage_limit()
        assert calls == [] and not state["blocked"]
    finally:
        mgr.stop()
