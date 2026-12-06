"""R3 仪表盘扫表合并 + 版本列表批量插入关重绘 的回归测试。

仪表盘：新实现（_library_snapshot，3 条 SQL）与改前的逐条查询（db.stats + LIMIT 400 +
db.recent_files + _age_buckets，7 条 SQL）在同一个库上产出的 payload 必须逐字段相等，
包括同 mtime 并列、大小写扩展名、非 PPT 干扰行、>400 行、空库、各查询失败的兜底。
"""
from __future__ import annotations

import logging
import random
import time

import pytest

import pptx_finder.ui.dashboard_view as dashboard_mod
import pptx_finder.ui.version_window as version_window_mod
from pptx_finder import db
from pptx_finder.config import PPT_EXTS
from pptx_finder.ui.dashboard_view import DashboardView
from pptx_finder.ui.version_window import VersionWindow
from test_version_window import FakeVersionManager


class FakeWindow:
    _conn = None
    _version_mgr = None
    _tok = {}
    _closing = False


def _old_snapshot(conn) -> dict:
    """改前 _build_payload / _recompute 里的逐条查询，原样搬过来作对照。"""
    out = {"file_count": 0, "page_count": 0, "rows": [], "recents": [], "age_buckets": []}
    if conn is None:
        return out
    try:
        s = db.stats(conn, exts=PPT_EXTS)
        out["file_count"], out["page_count"] = s["file_count"], s["page_count"]
    except Exception:  # noqa: BLE001
        pass
    try:
        out["rows"] = conn.execute(
            "SELECT path, name, mtime FROM files WHERE lower(ext) IN (%s) "
            "ORDER BY mtime DESC LIMIT 400" % ",".join("?" * len(PPT_EXTS)),
            tuple(e.lower() for e in PPT_EXTS),
        ).fetchall()
    except Exception:  # noqa: BLE001
        out["rows"] = []
    recents = []
    try:
        for fr in db.recent_files(conn, limit=6, exts=PPT_EXTS):
            recents.append((fr.name, dashboard_mod._rel_time(fr.mtime),
                            f"{fr.page_count}页" if fr.page_count else "", fr.path))
    except Exception:  # noqa: BLE001
        pass
    out["recents"] = recents
    out["age_buckets"] = dashboard_mod._age_buckets(conn)
    return out


def _make_db(tmp_path, *, n_ppt=520, n_other=300, tie_top=40, seed=7):
    conn = db.connect(tmp_path / "index.db")
    db.init_db(conn)
    rnd = random.Random(seed)
    now = time.time()
    day = 86400
    exts = [".pptx", ".ppt", ".PPTX", ".Ppt"]
    statuses = ["ok", "ok", "ok", "pending", "error", "scanned"]
    rows = []
    for i in range(n_ppt):
        ext = rnd.choice(exts)
        if i < tie_top:
            mtime = now - 3600.0          # 一大批同 mtime 并列在最前面
        else:
            mtime = now - rnd.uniform(0, 800) * day
        folder = rnd.choice(["A/汇报", "B/汇报", "C/方案", "D/周报", "E/x", "F/y", "G/z"])
        rows.append((f"C:/{folder}/deck{i}{ext}", f"deck{i}{ext}", ext, 1000 + i, mtime,
                     rnd.choice([0, 0, 3, 12, 40]), rnd.choice(statuses)))
    for i in range(n_other):
        ext = rnd.choice([".docx", ".pdf", ".txt"])
        # 非 PPT 的 mtime 故意更新，混进来就会改变「最近」结果
        rows.append((f"C:/other/f{i}{ext}", f"f{i}{ext}", ext, 10, now - rnd.uniform(0, 2) * 3600,
                     5, "ok"))
    rnd.shuffle(rows)                      # 打乱 rowid 顺序，并列项不按名字有序
    conn.executemany(
        "INSERT INTO files(path, name, ext, size, mtime, page_count, status) VALUES(?,?,?,?,?,?,?)",
        rows,
    )
    ids = [r[0] for r in conn.execute("SELECT id FROM files").fetchall()]
    pages = []
    for fid in ids:
        for p in range(rnd.choice([0, 1, 3])):
            pages.append((fid, p + 1, "t"))
    conn.executemany("INSERT INTO pages_raw(file_id, page_no, raw_text) VALUES(?,?,?)", pages)
    conn.commit()
    return conn


def _payload(dash, conn, monkeypatch, snapshot_fn):
    monkeypatch.setattr(dashboard_mod, "_library_snapshot", snapshot_fn)
    return dash._build_payload(fallback_conn=conn, version_mgr=None)


def _assert_payload_equal(qtbot, conn, monkeypatch):
    dash = DashboardView(FakeWindow())
    qtbot.addWidget(dash)
    new_fn = dashboard_mod._library_snapshot
    new = _payload(dash, conn, monkeypatch, new_fn)
    old = _payload(dash, conn, monkeypatch, _old_snapshot)
    monkeypatch.setattr(dashboard_mod, "_library_snapshot", new_fn)
    assert new == old
    return new


def test_snapshot_matches_old_queries_on_mixed_library(qtbot, tmp_path, monkeypatch):
    conn = _make_db(tmp_path)
    payload = _assert_payload_equal(qtbot, conn, monkeypatch)
    new = dashboard_mod._library_snapshot(conn)
    old = _old_snapshot(conn)
    # 关键数字单独再钉一遍，避免两边一起错
    ppt = conn.execute(
        "SELECT COUNT(*) FROM files WHERE lower(ext) IN ('.pptx','.ppt')").fetchone()[0]
    assert new["file_count"] == old["file_count"] == ppt == 520
    assert new["page_count"] == old["page_count"] > 0
    assert new["age_buckets"] == old["age_buckets"]
    assert sum(n for _, n in new["age_buckets"]) == ppt
    assert new["recents"] == old["recents"] and len(new["recents"]) == 6
    assert [(r["path"], r["name"], r["mtime"]) for r in new["rows"]] == \
        [(r["path"], r["name"], r["mtime"]) for r in old["rows"]]
    assert len(new["rows"]) == 400
    assert payload["kpi_vals"][0][0] == "520"
    conn.close()


@pytest.mark.parametrize("seed", [1, 2, 3, 4, 5])
def test_recent_top6_with_mtime_ties_matches_recent_files(tmp_path, seed):
    """并列 mtime 的 40 条里取前 6：LIMIT 400 的前 6 条必须与 db.recent_files(limit=6) 同序同项。"""
    conn = _make_db(tmp_path, n_ppt=200, n_other=50, tie_top=40, seed=seed)
    new = dashboard_mod._library_snapshot(conn)
    expect = [fr.path for fr in db.recent_files(conn, limit=6, exts=PPT_EXTS)]
    assert [r[3] for r in new["recents"]] == expect
    # 两条查询走同一个执行计划（并列项的扫描顺序才一致）
    exts = tuple(e.lower() for e in PPT_EXTS)
    marks = ",".join("?" * len(exts))
    plan_a = conn.execute(
        f"EXPLAIN QUERY PLAN SELECT path, name, mtime, page_count FROM files "
        f"WHERE lower(ext) IN ({marks}) ORDER BY mtime DESC LIMIT 400", exts).fetchall()
    plan_b = conn.execute(
        f"EXPLAIN QUERY PLAN SELECT * FROM files WHERE lower(ext) IN ({marks}) "
        f"ORDER BY mtime DESC LIMIT ?", (*exts, 6)).fetchall()
    assert [tuple(r)[3] for r in plan_a] == [tuple(r)[3] for r in plan_b]
    conn.close()


def test_snapshot_matches_old_on_small_and_empty_library(qtbot, tmp_path, monkeypatch):
    small = tmp_path / "s"
    small.mkdir()
    conn = _make_db(small, n_ppt=4, n_other=3, tie_top=2)
    _assert_payload_equal(qtbot, conn, monkeypatch)
    assert len(dashboard_mod._library_snapshot(conn)["recents"]) == 4
    conn.close()

    empty = tmp_path / "e"
    empty.mkdir()
    conn = db.connect(empty / "index.db")
    db.init_db(conn)
    payload = _assert_payload_equal(qtbot, conn, monkeypatch)
    assert payload["recent"] == [] and payload["kpi_vals"][0][0] == "0"
    conn.close()


def test_snapshot_none_conn(qtbot, monkeypatch):
    _assert_payload_equal(qtbot, None, monkeypatch)


class _FailingConn:
    """对含指定片段的 SQL 抛错，其余透传——模拟合并查询失败时的兜底。"""

    def __init__(self, conn, needle: str):
        self._conn = conn
        self._needle = needle

    def execute(self, sql, *args):
        if self._needle in sql:
            raise RuntimeError("boom")
        return self._conn.execute(sql, *args)


@pytest.mark.parametrize("needle", [
    "COUNT(*), SUM",                     # 合并的计数+分档查询失败 → 退回 db.stats + _age_buckets
    "SELECT COUNT(*) FROM pages_raw",    # 页数失败 → 退回 db.stats（同样失败 → 0/0）
    "ORDER BY mtime DESC LIMIT 400",     # 400 条查询失败 → 最近 6 条退回 db.recent_files
])
def test_snapshot_fallbacks_keep_old_behavior(qtbot, tmp_path, monkeypatch, caplog, needle):
    conn = _make_db(tmp_path, n_ppt=60, n_other=10)
    failing = _FailingConn(conn, needle)
    caplog.set_level(logging.WARNING)
    new = dashboard_mod._library_snapshot(failing)
    old = _old_snapshot(failing)
    assert new["file_count"] == old["file_count"]
    assert new["page_count"] == old["page_count"]
    assert new["age_buckets"] == old["age_buckets"]
    assert new["recents"] == old["recents"]
    assert [tuple(r)[:3] for r in new["rows"]] == [tuple(r)[:3] for r in old["rows"]]
    if needle == "ORDER BY mtime DESC LIMIT 400":
        assert new["rows"] == [] and len(new["recents"]) == 6
        assert "db files query failed in dashboard" in caplog.text
    if needle == "SELECT COUNT(*) FROM pages_raw":
        assert new["file_count"] == 0 and new["page_count"] == 0
        assert "db.stats failed in dashboard" in caplog.text
    conn.close()


def test_recompute_matches_old_queries(qtbot, tmp_path, monkeypatch):
    conn = _make_db(tmp_path)
    win = FakeWindow()
    win._conn = conn
    dash = DashboardView(win)
    qtbot.addWidget(dash)
    new_fn = dashboard_mod._library_snapshot

    def capture():
        return (list(dash._kpi_vals), list(dash._folders), list(dash._topics),
                list(dash._week), dash._week_shield_text, list(dash._recent))

    dash._recompute()
    new = capture()
    monkeypatch.setattr(dashboard_mod, "_library_snapshot", _old_snapshot)
    dash._recompute()
    old = capture()
    monkeypatch.setattr(dashboard_mod, "_library_snapshot", new_fn)
    assert new == old
    assert len(new[5]) == 6 and new[2]  # 最近活跃 6 条、年龄分档非空
    conn.close()


# ---------- 版本窗口：批量插入关重绘 ----------

def test_version_list_fill_restores_updates_and_counts(qtbot, monkeypatch):
    monkeypatch.setattr(version_window_mod.QTimer, "singleShot", lambda *_args: None)
    win = VersionWindow(FakeVersionManager())
    qtbot.addWidget(win)
    win._cur_doc = ("doc1", "C:/deck-a.pptx", "active")
    seen = []
    orig = win.ver_list.setUpdatesEnabled

    def spy(flag):
        seen.append(bool(flag))
        orig(flag)

    monkeypatch.setattr(win.ver_list, "setUpdatesEnabled", spy)
    versions = [{"version_id": f"v{i}", "ts": 1_700_000_000 - i * 60, "page_count": i}
                for i in range(120)]
    win._on_versions_loaded(win._versions_load_token, "doc1", versions)
    assert win.ver_list.updatesEnabled() is True
    assert win.ver_list.count() == 120
    assert seen[:1] == [False] and seen[-1] is True
    assert win.ver_list.currentRow() == 0

    seen.clear()
    hits = [{"doc_path": "C:/deck-a.pptx", "ts": 1_700_000_000, "page_no": i, "version_id": f"v{i}"}
            for i in range(35)]
    win._on_history_search_done(win._search_token, "旧内容", {"total": 35, "rows": hits})
    assert win.ver_list.updatesEnabled() is True
    assert win.ver_list.count() == 35
    assert seen[:1] == [False] and seen[-1] is True
    assert win.ver_list.currentRow() == 0
    assert win.btn_restore.isEnabled()


def test_version_list_fill_restores_updates_on_error(qtbot, monkeypatch):
    monkeypatch.setattr(version_window_mod.QTimer, "singleShot", lambda *_args: None)
    win = VersionWindow(FakeVersionManager())
    qtbot.addWidget(win)
    win._cur_doc = ("doc1", "C:/deck-a.pptx", "active")

    def bad_item(*_a, **_k):
        raise RuntimeError("boom")

    monkeypatch.setattr(win, "_make_version_item", bad_item)
    with pytest.raises(RuntimeError):
        win._on_versions_loaded(win._versions_load_token, "doc1", [{"version_id": "v1", "ts": 1}])
    assert win.ver_list.updatesEnabled() is True
