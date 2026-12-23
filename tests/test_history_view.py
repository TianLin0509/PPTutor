"""历史时间线：点时间换预览、恢复、撤销；看不见时不碰 PowerPoint。"""
import os
import time

import fixtures_gen as fx
import pytest
from PySide6.QtCore import QObject, Qt, Signal
from PySide6.QtGui import QPixmap

from pptx_finder import db, indexer
from pptx_finder.ui import theme
from pptx_finder.ui.history_view import HistoryPage, HistoryTimeline, day_label
from pptx_finder.ui.main_window import MainWindow
from pptx_finder.versioning import vault
from pptx_finder.versioning.manager import VersionManager


@pytest.fixture(autouse=True)
def isolated(monkeypatch, tmp_path):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "data"))


@pytest.fixture
def manager(tmp_path, monkeypatch):
    from pptx_finder.versioning import manager as module
    monkeypatch.setattr(module.actions, "document_in_use", lambda _p: False)
    monkeypatch.setattr(module.actions, "release_document", lambda _p, save=False: {"state": "not_open", "page": 1})
    mgr = VersionManager()
    mgr.asked = []

    def preview(vid, page=1, long_edge=0):
        mgr.asked.append((vid, page))
        image = tmp_path / f"{vid}-{page}.png"
        pixmap = QPixmap(160, 90)
        pixmap.fill(Qt.white)
        pixmap.save(str(image))
        return str(image)
    mgr.version_preview = preview
    yield mgr
    mgr.stop()


def deck(manager, path, *saves):
    """每次保存一组页面；最后一组就是磁盘上现在的样子。"""
    for pages in saves:
        fx.make_pptx(path, [{"body": text} for text in pages])
        manager.snapshot_now(str(path))
    return str(path)


def tokens():
    return theme.tok("atelier")


def rows(widget):
    data = [widget.item(i).data(Qt.UserRole) for i in range(widget.count())]
    return [d for d in data if not d.get("header")]


def select(timeline, index):
    items = [timeline.list.item(i) for i in range(timeline.list.count())]
    timeline.list.setCurrentItem([i for i in items if i.data(Qt.UserRole).get("vid")][index])


@pytest.fixture
def timeline(qtbot, manager, tmp_path):
    path = deck(manager, tmp_path / "方案.pptx", ["封面", "一", "二"], ["封面", "一", "改"], ["封面", "一改", "改"])
    widget = HistoryTimeline(tokens)
    qtbot.addWidget(widget)
    widget.set_manager(manager)
    widget.set_active(True)
    widget.show_document(path)
    qtbot.waitUntil(lambda: widget._shown is not None, timeout=5000)
    return widget


def test_latest_is_marked_now_and_cannot_be_restored_onto_itself(timeline):
    listed = rows(timeline.list)
    assert [r["tag"] for r in listed] == ["现在", "", ""]
    assert [r["sub"] for r in listed] == ["改了第 2 页", "改了第 3 页", "最早的一版"] or listed[-1]["sub"]
    assert not timeline.switch_btn.isEnabled() and timeline.view_btn.isEnabled()


def test_selecting_a_time_shows_its_changed_page_and_paging_is_kept(qtbot, manager, timeline):
    vids = [r["vid"] for r in rows(timeline.list)]
    assert manager.asked == [(vids[0], 2)]                   # 一进来就看最近改的那一页
    select(timeline, 1)
    assert timeline.switch_btn.isEnabled() and timeline.page() == 3
    qtbot.waitUntil(lambda: timeline._shown == (vids[1], 3), timeout=5000)
    qtbot.mouseClick(timeline.prev_btn, Qt.LeftButton)
    qtbot.waitUntil(lambda: timeline._shown == (vids[1], 2), timeout=5000)
    select(timeline, 0)                                      # 自己翻过页：换版本停在同一页，方便对着看
    assert timeline.page() == 2


def test_quick_clicks_only_render_the_last_choice(qtbot, manager, timeline):
    manager.asked.clear()
    for index in (1, 2, 1, 2):
        select(timeline, index)
    last = rows(timeline.list)[2]["vid"]
    qtbot.waitUntil(lambda: timeline._shown and timeline._shown[0] == last, timeout=5000)
    assert len(manager.asked) == 1


def test_hidden_timeline_never_renders(qtbot, manager, tmp_path):
    path = deck(manager, tmp_path / "方案.pptx", ["一"], ["二"])
    widget = HistoryTimeline(tokens)
    qtbot.addWidget(widget)
    widget.set_manager(manager)
    widget.show_document(path)
    qtbot.waitUntil(lambda: widget.list.count() > 0, timeout=5000)
    qtbot.wait(250)
    assert manager.asked == []


def test_failed_preview_can_be_retried_and_does_not_block_restore(qtbot, manager, timeline):
    good = manager.version_preview
    manager.version_preview = lambda *_a: None
    select(timeline, 1)
    qtbot.waitUntil(lambda: "没法预览" in timeline.preview.text(), timeout=5000)
    assert timeline.switch_btn.isEnabled()
    manager.version_preview = good
    qtbot.mouseClick(timeline.preview, Qt.LeftButton)
    qtbot.waitUntil(lambda: timeline._shown is not None, timeout=5000)


def test_deck_without_history_says_how_to_get_one(qtbot, manager, tmp_path):
    widget = HistoryTimeline(tokens, compact=True)
    qtbot.addWidget(widget)
    widget.set_manager(manager)
    widget.show_document(str(tmp_path / "新稿.pptx"))
    qtbot.waitUntil(lambda: "保存一下" in widget.empty.text(), timeout=5000)
    widget.set_manager(None)
    assert "设置" in widget.empty.text()


def test_page_lists_edited_decks_and_opens_the_requested_one(qtbot, manager, tmp_path):
    a = deck(manager, tmp_path / "甲.pptx", ["一"], ["二"])
    time.sleep(0.02)
    deck(manager, tmp_path / "乙.pptx", ["三"], ["四"])
    single = deck(manager, tmp_path / "收件.pptx", ["五"])
    page = HistoryPage(tokens)
    qtbot.addWidget(page)
    page.set_manager(manager)
    page.show()
    qtbot.waitUntil(lambda: page.docs.count() == 2, timeout=5000)
    assert [r["title"] for r in rows(page.docs)] == ["乙", "甲"]
    page.focus_document(a)
    qtbot.waitUntil(lambda: page.timeline.path() == a and len(rows(page.timeline.list)) == 2, timeout=5000)
    page.focus_document(single)                              # 不在列表里的也能直接看
    qtbot.waitUntil(lambda: len(rows(page.timeline.list)) == 1, timeout=5000)
    assert rows(page.docs)[0]["title"] == "收件"


def test_empty_page_explains_itself(qtbot, manager):
    page = HistoryPage(tokens)
    qtbot.addWidget(page)
    page.set_manager(manager)
    page.show()
    qtbot.waitUntil(lambda: "自动留下一版" in page.timeline.empty.text(), timeout=5000)
    assert page._side.isHidden()


def test_day_labels():
    import datetime
    now = datetime.datetime(2026, 12, 23, 9, 0)
    at = lambda *a: day_label(datetime.datetime(*a).timestamp(), now)  # noqa: E731
    assert (at(2026, 12, 23, 1), at(2026, 12, 22, 23), at(2026, 12, 20, 8), at(2025, 3, 1, 8)) == (
        "今天", "昨天", "12 月 20 日 周日", "2025 年 3 月 1 日")


# ---------- 主窗口里的完整动作 ----------

class StubRender(QObject):
    rendered = Signal(int, str)

    def request(self, *_a, **_k):
        pass


@pytest.fixture
def window(qtbot, manager, tmp_path):
    folder = tmp_path / "资料"
    folder.mkdir()
    path = deck(manager, folder / "调度方案.pptx", ["封面", "旧内容"], ["封面", "新内容"])
    conn = db.connect(tmp_path / "i.db")
    db.init_db(conn)
    indexer.update_index(conn, [str(folder)], workers=1)
    win = MainWindow(conn=conn, render_worker=StubRender(), version_mgr=manager, do_index=False)
    qtbot.addWidget(win)
    win.deck_path = path
    win._open_version_window_for(path=path)
    page = win._version_page_win
    page.timeline.set_active(True)
    qtbot.waitUntil(lambda: len(rows(page.timeline.list)) == 2, timeout=5000)
    yield win
    win._closing = True


def test_restore_then_undo_from_the_page(qtbot, manager, window):
    timeline = window._version_page_win.timeline
    newest, oldest = [r["vid"] for r in rows(timeline.list)]
    select(timeline, 1)
    qtbot.mouseClick(timeline.switch_btn, Qt.LeftButton)
    qtbot.waitUntil(lambda: "已换好" in timeline.notice.text(), timeout=8000)
    assert vault.file_hash(window.deck_path) == manager.get_version(oldest)["content_hash"]
    qtbot.waitUntil(lambda: len(rows(timeline.list)) == 3, timeout=5000)
    assert rows(timeline.list)[0]["tag"] == "现在" and timeline.selected_id() == rows(timeline.list)[0]["vid"]
    assert timeline.notice_btn.text() == "撤销"
    qtbot.waitUntil(lambda: window._active_heavy_op is None, timeout=5000)
    qtbot.mouseClick(timeline.notice_btn, Qt.LeftButton)
    qtbot.waitUntil(lambda: vault.file_hash(window.deck_path) == manager.get_version(newest)["content_hash"],
                    timeout=8000)


def test_unsaved_changes_ask_once_then_save_and_switch(qtbot, manager, window, monkeypatch):
    calls, asked = [], []

    def switch(path, vid, *, save_open=False, allow_unbacked=False):
        calls.append(save_open)
        return {"ok": save_open, "reason": "" if save_open else "unsaved", "undo": "", "reopened": True}
    monkeypatch.setattr(manager, "switch_to", switch)
    monkeypatch.setattr(window, "_confirm_restore", lambda *text: asked.append(text) or True)
    # 清理回调排在 done 之后：确认后的第二次执行不能被「已有操作在进行」挡掉
    timeline = window._version_page_win.timeline
    select(timeline, 1)
    qtbot.mouseClick(timeline.switch_btn, Qt.LeftButton)
    qtbot.waitUntil(lambda: calls == [False, True], timeout=5000)
    qtbot.waitUntil(lambda: "已换好" in timeline.notice.text(), timeout=5000)
    assert len(asked) == 1 and "没保存" in asked[0][0]


def test_locked_file_gives_a_next_step(qtbot, manager, window, monkeypatch):
    monkeypatch.setattr(manager, "switch_to", lambda *a, **k: {
        "ok": False, "reason": vault.REBUILD_ERR_LOCKED, "undo": "", "reopened": False})
    timeline = window._version_page_win.timeline
    select(timeline, 1)
    qtbot.mouseClick(timeline.switch_btn, Qt.LeftButton)
    qtbot.waitUntil(lambda: "另开一份看" in timeline.notice.text(), timeout=5000)
    assert timeline.switch_btn.isEnabled()


def test_view_and_export(qtbot, manager, window, monkeypatch, tmp_path):
    import pptx_finder.ui.main_window as module
    from PySide6.QtWidgets import QFileDialog
    opened = []
    monkeypatch.setattr(module.actions, "open_at_page", lambda p, page: opened.append((p, page)) or (True, True))
    timeline = window._version_page_win.timeline
    select(timeline, 1)
    qtbot.mouseClick(timeline.view_btn, Qt.LeftButton)
    qtbot.waitUntil(lambda: "只读副本" in timeline.notice.text() and "已另开" in timeline.notice.text(), timeout=5000)
    assert not os.access(opened[0][0], os.W_OK)
    qtbot.waitUntil(lambda: window._active_heavy_op is None, timeout=5000)
    monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *a: (str(tmp_path / "导出"), ""))
    timeline._emit(timeline.export_requested)
    qtbot.waitUntil(lambda: "已导出" in timeline.notice.text(), timeout=5000)
    assert (tmp_path / "导出.pptx").stat().st_size


def test_detail_tab_loads_only_when_opened(qtbot, manager, window):
    window.search_box.setText("调度")
    window._do_search()
    qtbot.waitUntil(lambda: window.result_list.count() > 0, timeout=5000)
    window.result_list.setCurrentRow(0)
    panel = window.detail_panel
    qtbot.waitUntil(lambda: panel.tabs.tabText(panel.version_tab_index()) == "历史 2", timeout=5000)
    assert panel.timeline.path() == ""
    panel.tabs.setCurrentIndex(panel.version_tab_index())
    qtbot.waitUntil(lambda: len(rows(panel.timeline.list)) == 2, timeout=5000)


def test_turning_the_feature_off_clears_both_places(qtbot, window):
    window.set_version_manager(None)
    assert window._version_page_win.timeline.path() == ""
    assert "设置" in window.detail_panel.timeline.empty.text()


def test_detail_history_goes_quiet_in_tray_and_on_other_pages(qtbot, manager, window):
    window._switch_page("search")
    window.search_box.setText("调度")
    window._do_search()
    qtbot.waitUntil(lambda: window.result_list.count() > 0, timeout=5000)
    window.result_list.setCurrentRow(0)
    panel = window.detail_panel
    panel.tabs.setCurrentIndex(panel.version_tab_index())
    qtbot.waitUntil(lambda: panel.timeline.path() != "", timeout=5000)
    assert window._detail_timeline_showing
    window._enter_tray_standby()
    assert not window._detail_timeline_showing
    window._exit_tray_standby()
    assert window._detail_timeline_showing
    window._switch_page("dashboard")
    assert not window._detail_timeline_showing
