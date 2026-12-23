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
    db.set_meta(conn, MainWindow._META_FTS_FULL_VERIFY, f"0.0.1@{int(time.time())}")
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
        assert calls == [] and not state["over_limit"]
    finally:
        mgr.stop()


def test_timestamps_never_look_like_clock_going_back(tmp_path, monkeypatch):
    """评审 P1：整秒记账读回时不能因四舍五入进位被当成「时钟回拨」。"""
    from pptx_finder.ui import index_worker  # noqa: F401  确认模块可导入
    from pptx_finder.ui.main_window import MainWindow

    conn = db.connect(tmp_path / "i.db")
    db.init_db(conn)
    fake = SimpleNamespace(_conn=conn, _closing=False,
                           _META_FTS_FULL_VERIFY=MainWindow._META_FTS_FULL_VERIFY,
                           _FTS_FULL_VERIFY_MAX_AGE_SEC=MainWindow._FTS_FULL_VERIFY_MAX_AGE_SEC)
    for frac in (0.1, 0.49, 0.51, 0.99):
        fixed = 1_800_000_000 + frac
        monkeypatch.setattr(time, "time", lambda fixed=fixed: fixed)
        MainWindow._note_fts_full_verified(fake, "ok")
        assert not MainWindow._fts_full_verify_due(fake), frac
        db.set_meta(conn, db.META_FTS_OPTIMIZE_LAST, str(int(time.time())))
        assert not db.fts_optimize_due(conn, 0, now=time.time()), frac
    conn.close()


def test_quick_audit_flags_zero_byte_object(tmp_path):
    """评审 P2：被截成 0 字节的对象，快速体检就能查出来。"""
    import os

    conn = db.connect(tmp_path / "x.db")
    conn.close()
    from pptx_finder.versioning import store

    vconn = store.connect(vault.db_path())
    store.init_db(vconn)
    docs = tmp_path / "decks"
    docs.mkdir()
    deck = docs / "d.pptx"
    fx.make_pptx(deck, [{"body": "算力"}])
    vid = vault.snapshot(vconn, str(deck))
    did = vault.doc_id_for(str(deck))
    assert vault.audit_repository(vconn, deep=False)["ok"]
    part = vault.manifest_for(did, vid)["parts"]["ppt/slides/slide1.xml"]
    path = vault._object_path(did, part)
    path.write_bytes(b"")
    os.utime(path)
    report = vault.audit_repository(vconn, deep=False)
    assert not report["ok"] and vid in report["invalid_versions"]
    vconn.close()
