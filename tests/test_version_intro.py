"""P0-1 版本存在感：留版回调 → 跨线程桥 VersionBridge → UI 盾牌 + 仅首次告知。"""
from __future__ import annotations

import fixtures_gen as fx
from test_ui import StubRender, _index

from pptx_finder import config
from pptx_finder.models import FileResult
from pptx_finder.ui.main_window import MainWindow
from pptx_finder.ui.version_bridge import VersionBridge
from pptx_finder.versioning.manager import VersionManager


# ---------- manager 回调 ----------
def test_snapshot_fires_callback(tmp_path):
    p = tmp_path / "a.pptx"
    fx.make_pptx(p, [{"body": "算力 集群"}])
    seen = []
    mgr = VersionManager(on_snapshot=lambda path, vid: seen.append((path, vid)))
    vid = mgr.snapshot_now(str(p))
    assert seen == [(str(p), vid)]              # 留版成功 → 回调
    seen.clear()
    assert mgr.snapshot_now(str(p)) is None     # 内容没变
    assert seen == []                            # 不回调


# ---------- 跨线程桥 ----------
def test_bridge_emits_signal(qtbot):
    bridge = VersionBridge()
    got = []
    bridge.snapshotted.connect(lambda path, vid: got.append((path, vid)))
    with qtbot.waitSignal(bridge.snapshotted, timeout=500):
        bridge.emit_snapshot("C:/x.pptx", "v1")
    assert got == [("C:/x.pptx", "v1")]


def test_bridge_queues_feature_runtime_rollback(qtbot):
    bridge = VersionBridge()
    got = []
    bridge.feature_state.connect(lambda key, enabled: got.append((key, enabled)))
    with qtbot.waitSignal(bridge.feature_state, timeout=500):
        bridge.emit_feature_state("version_management", False)
    assert got == [("version_management", False)]


# ---------- 主窗盾牌 + 首次告知 ----------
class _StubVer:
    def __init__(self, docs=0, versions=None):
        self._docs = docs
        self._v = versions or []

    def list_docs(self):
        return list(range(self._docs))

    def list_versions(self, path):
        return self._v

    def is_managed(self, path):
        return True

    def restore_to(self, *a, **k):
        return True

    def export(self, *a, **k):
        return True


def test_current_file_snapshot_refreshes_detail_debounced(qtbot, monkeypatch, tmp_path):
    monkeypatch.setattr(MainWindow, "_DETAIL_UPDATE_DELAY_MS", 20, raising=False)
    win = MainWindow(conn=_index(tmp_path), render_worker=StubRender(), do_index=False)
    qtbot.addWidget(win)
    monkeypatch.setattr(win, "_index_file_live", lambda _path: None)
    monkeypatch.setattr(win, "_maybe_show_version_intro", lambda: None)
    win._cur = FileResult(
        file_id=1,
        path="C:/current.pptx",
        name="current.pptx",
        ext=".pptx",
        mtime=1,
        size=1,
        page_count=1,
        status="ok",
        score=1,
        name_hit=False,
    )
    detail_calls = []
    monkeypatch.setattr(win, "_update_detail", lambda **kwargs: detail_calls.append(kwargs.get("force")))

    win.on_version_snapshot("C:/current.pptx", "v1")
    win.on_version_snapshot("C:/current.pptx", "v2")
    win.on_version_snapshot("C:/current.pptx", "v3")

    assert detail_calls == []
    qtbot.waitUntil(
        lambda: detail_calls == [True],
        timeout=1000,
    )


def test_first_snapshot_intro_once(qtbot, tmp_path):
    (config.data_dir() / "version_intro.flag").unlink(missing_ok=True)  # 清首次标记
    win = MainWindow(conn=_index(tmp_path), render_worker=StubRender(),
                     version_mgr=_StubVer(docs=1), do_index=False)
    qtbot.addWidget(win)
    win.show()
    qtbot.wait(30)
    win.on_version_snapshot("C:/x.pptx", "v1")
    assert getattr(win, "_spotlight", None) is not None     # 首次 → 聚光灯
    assert "自动留了一版" in win._spotlight._text
    assert "任意历史版本" in win._spotlight._text
    assert not any(token in win._spotlight._text for token in ("鏁", "鍚", "锛", "鈥", "馃", "\ufffd"))
    win._spotlight = None
    win.on_version_snapshot("C:/y.pptx", "v2")
    assert getattr(win, "_spotlight", None) is None         # 之后永久静默


# ---------- P0-2 详情按钮红点 ----------
# ---------- P0-3 首次搜索框 coachmark ----------
def test_search_coach_targets_searchbox(qtbot, tmp_path):
    win = MainWindow(conn=_index(tmp_path), render_worker=StubRender(), do_index=False)
    qtbot.addWidget(win)
    win.show()
    qtbot.wait(20)
    win._welcome = None
    win._show_search_coach()
    assert getattr(win, "_spotlight", None) is not None
    assert win._spotlight._target is win.search_box
    assert "输入你 PPT 里写过的字" in win._spotlight._text
    assert "在哪个文件、第几页" in win._spotlight._text
    assert not any(token in win._spotlight._text for token in ("鏁", "鍚", "锛", "鈥", "馃", "\ufffd"))


def test_show_spotlight_replaces_old(qtbot, tmp_path):
    win = MainWindow(conn=_index(tmp_path), render_worker=StubRender(), do_index=False)
    qtbot.addWidget(win)
    win.show()
    qtbot.wait(20)
    win._show_spotlight(win.search_box, "a")
    first = win._spotlight
    tab_bar = win.detail_panel.tabs.tabBar()
    win._show_spotlight(tab_bar, "b")             # 弹新的应替换旧的
    assert win._spotlight is not first
    assert win._spotlight._target is tab_bar


# ---------- P1-1 索引完成庆祝 ----------
def test_index_celebration_once(qtbot, tmp_path):
    win = MainWindow(conn=_index(tmp_path), render_worker=StubRender(), do_index=False)
    qtbot.addWidget(win)
    win.show()
    qtbot.wait(20)
    win._on_index_done({})
    assert win._index_celebrated is True
    qtbot.waitUntil(lambda: "PPT" in win._toast_label.text(), timeout=2000)
    assert "PPT" in win._toast_label.text()


# ---------- P1-2 空白起步引导 ----------
def test_start_hint_when_no_recent(qtbot, tmp_path):
    from pptx_finder import db
    conn = db.connect(tmp_path / "empty.db")
    db.init_db(conn)
    win = MainWindow(conn=conn, render_worker=StubRender(), do_index=False)
    qtbot.addWidget(win)
    win.search_box.setText("")
    win._do_search()                              # 空查询 + 无最近文件 → 起步引导
    qtbot.waitUntil(lambda: not win.empty_hint.isHidden(), timeout=2000)
    assert not win.empty_hint.isHidden()
    assert "整理" in win._empty_query_label.text()


# ---------- P1-3 恢复确认 ----------
# ---------- P1-4 详情首开提示 ----------


def test_restore_keepbottom_does_not_notify(tmp_path):
    """恢复前的自动留底 notify=False，不触发用户可见的「新版本」通知。"""
    p = tmp_path / "a.pptx"
    fx.make_pptx(p, [{"body": "OLD"}])
    seen = []
    mgr = VersionManager(on_snapshot=lambda *a: seen.append(a))
    mgr.snapshot_now(str(p))
    v1 = mgr.list_versions(str(p))[0]["version_id"]
    fx.make_pptx(p, [{"body": "NEW"}])
    mgr.snapshot_now(str(p))
    seen.clear()
    mgr.restore_to(str(p), v1)                   # 恢复前留底应静默
    assert seen == []
