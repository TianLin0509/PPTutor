"""07 详情面板：版本时间线 + 大纲 + 元信息。"""
from __future__ import annotations

import fixtures_gen as fx
import pptx_finder.ui.main_window as main_window_mod
from PySide6.QtWidgets import QLabel, QWidget
from test_ui import StubRender, _index

from pptx_finder import db, indexer
from pptx_finder.models import FileResult
from pptx_finder.ui import theme
from pptx_finder.ui.detail_panel import DetailPanel
from pptx_finder.ui.main_window import MainWindow


def _fr(path="C:/a.pptx", page_count=7, size=2 << 20):
    return FileResult(file_id=1, path=path, name="a.pptx", ext=".pptx", mtime=0,
                      size=size, page_count=page_count, status="ok", score=1, name_hit=False)


class StubVerMgr:
    def __init__(self, versions=None, managed=True):
        self._v = versions or []
        self._m = managed

    def list_versions_details(self, path):
        return self._v

    def is_managed(self, path):
        return self._m

    def restore_to(self, p, v, dest=None):
        return True

    def export(self, p, v, d):
        return True


def test_page_titles(tmp_path):
    docs = tmp_path / "d"
    docs.mkdir()
    fx.make_pptx(docs / "x.pptx", [{"body": "第一页标题\n内容"}, {"body": "第二页\n更多"}])
    conn = db.connect(tmp_path / "i.db")
    db.init_db(conn)
    indexer.update_index(conn, [str(docs)], workers=1)
    fid = conn.execute("SELECT id FROM files").fetchone()[0]
    titles = db.page_titles(conn, fid)
    assert len(titles) == 2
    assert titles[0][0] == 1


def test_detail_meta_shows_pages(qtbot):
    dp = DetailPanel(theme.tok("raycast"))
    qtbot.addWidget(dp)
    dp.update_for(_fr(page_count=12), versions=0)
    assert "12" in dp._meta_label.text()


def test_detail_slim_button_emits_selected_path(qtbot):
    dp = DetailPanel(theme.tok("raycast"))
    qtbot.addWidget(dp)
    fired = []
    dp.slim_requested.connect(lambda path: fired.append(path))
    dp.update_for(_fr(path="C:/deck-a.pptx"), versions=0)

    dp._slim_btn.click()

    assert fired == ["C:/deck-a.pptx"]
    dp.clear_selection()
    assert dp._slim_btn.isEnabled() is False


def test_detail_slim_button_follows_file_action_enabled(qtbot):
    dp = DetailPanel(theme.tok("raycast"))
    qtbot.addWidget(dp)
    fired = []
    dp.slim_requested.connect(lambda path: fired.append(path))
    dp.update_for(_fr(path="C:/deck-a.pptx"), versions=0)

    dp.set_file_actions_enabled(False)
    assert dp._slim_btn.isEnabled() is False
    dp._slim_btn.click()
    assert fired == []

    dp.set_file_actions_enabled(True)
    assert dp._slim_btn.isEnabled() is True
    dp._slim_btn.click()
    assert fired == ["C:/deck-a.pptx"]

    dp.update_for(_fr(path="C:/deck-a.pdf"), versions=0)
    dp.set_file_actions_enabled(True)
    assert dp._slim_btn.isEnabled() is False


def test_detail_outline_click_emits_page(qtbot):
    dp = DetailPanel(theme.tok("raycast"))
    qtbot.addWidget(dp)
    fired = []
    dp.page_requested.connect(lambda p: fired.append(p))
    dp.set_outline([(1, "封面"), (2, "目录"), (3, "正文")])
    dp._outline_box.itemAt(1).widget().click()
    assert fired == [2]


def test_mainwindow_detail_embedded_tabs_load_on_select(qtbot, tmp_path):
    """详情区常驻预览卡：四 Tab 顺序固定 预览/大纲/版本/详情，选中文件即加载，无需打开动作。"""
    win = MainWindow(conn=_index(tmp_path), render_worker=StubRender(), do_index=False)
    qtbot.addWidget(win)
    tabs = win.detail_panel.tabs
    assert tabs.objectName() == "detailTabs"
    assert [tabs.tabText(i) for i in range(tabs.count())] == ["预览", "大纲", "历史", "详情"]
    # 预览内容平移进 Tab1，objectName 与行为不变
    assert tabs.widget(0).findChild(QLabel, "previewImage") is win.image_label

    win.search_box.setText("昇腾")
    win._do_search()
    win.result_list.setCurrentRow(0)

    qtbot.waitUntil(lambda: "页" in win.detail_panel._meta_label.text(), timeout=1000)


def test_mainwindow_opens_slim_window(qtbot, tmp_path, monkeypatch):
    opened = []
    deck = tmp_path / "deck-a.pptx"
    fx.make_pptx(deck, [{"body": "瘦身入口"}])

    class FakeSlimWindow(QWidget):
        def __init__(self, tok, path, parent=None):
            super().__init__(parent)
            self._path = path
            self._closing = False
            opened.append(path)

        def show(self):
            super().show()

        def isVisible(self):
            return True

        def raise_(self):
            pass

        def activateWindow(self):
            pass

    import pptx_finder.ui.slim_window as slim_window_mod

    monkeypatch.setattr(slim_window_mod, "SlimWindow", FakeSlimWindow)
    win = MainWindow(conn=_index(tmp_path), render_worker=StubRender(), do_index=False)
    qtbot.addWidget(win)

    win._open_slim_window(str(deck))
    win._open_slim_window(str(deck))

    qtbot.waitUntil(lambda: len(opened) == 1, timeout=1500)
    assert opened == [str(deck)]
    assert len(win._slim_windows) == 1


def test_mainwindow_blocks_slim_window_when_source_missing(qtbot, tmp_path, monkeypatch):
    opened = []
    toasts = []

    class FakeSlimWindow(QWidget):
        def __init__(self, tok, path, parent=None):
            super().__init__(parent)
            opened.append(path)

    import pptx_finder.ui.slim_window as slim_window_mod

    monkeypatch.setattr(slim_window_mod, "SlimWindow", FakeSlimWindow)
    win = MainWindow(conn=_index(tmp_path), render_worker=StubRender(), do_index=False)
    qtbot.addWidget(win)
    win._toast = lambda msg, ms=1600: toasts.append(msg)

    win._open_slim_window(str(tmp_path / "missing.pptx"))

    qtbot.waitUntil(lambda: bool(toasts), timeout=1500)
    assert opened == []
    assert "无法瘦身" in toasts[-1]


def test_mainwindow_slim_path_probe_never_runs_on_ui_thread(qtbot, tmp_path, monkeypatch):
    probes = []
    tasks = []

    def slow_exists(path):
        probes.append(path)
        return False

    def fake_run_bg(fn, on_done=None, label=""):
        tasks.append((fn, on_done, label))
        return True

    win = MainWindow(conn=_index(tmp_path), render_worker=StubRender(), do_index=False)
    qtbot.addWidget(win)
    monkeypatch.setattr(main_window_mod.os.path, "exists", slow_exists)
    monkeypatch.setattr(win, "_run_bg", fake_run_bg)

    win._open_slim_window("Z:/offline/deck.pptx")

    assert main_window_mod.os.path.abspath("Z:/offline/deck.pptx") not in probes
    assert tasks and tasks[-1][2] == "ppt-slim-open"


def test_mainwindow_blocks_slim_window_during_pending_search(qtbot, tmp_path, monkeypatch):
    opened = []
    toasts = []
    deck = tmp_path / "deck-a.pptx"
    fx.make_pptx(deck, [{"body": "搜索 pending"}])

    class FakeSlimWindow(QWidget):
        def __init__(self, tok, path, parent=None):
            super().__init__(parent)
            opened.append(path)

    import pptx_finder.ui.slim_window as slim_window_mod

    monkeypatch.setattr(slim_window_mod, "SlimWindow", FakeSlimWindow)
    win = MainWindow(conn=_index(tmp_path), render_worker=StubRender(), do_index=False)
    qtbot.addWidget(win)
    win._toast = lambda msg, ms=1600: toasts.append(msg)
    win._search_pending_req = 1

    win._open_slim_window(str(deck))

    assert opened == []
    assert toasts and "搜索还在进行" in toasts[-1]


def test_mainwindow_treats_slim_create_as_heavy_shutdown_task(qtbot, tmp_path):
    class FakeTask:
        _label = "ppt-slim-create"

    win = MainWindow(conn=_index(tmp_path), render_worker=StubRender(), do_index=False)
    qtbot.addWidget(win)

    assert win._bg_task_shutdown_wait_ms(FakeTask()) == win._BG_HEAVY_SHUTDOWN_WAIT_MS


def test_mainwindow_select_updates_detail(qtbot, tmp_path):
    vm = StubVerMgr(versions=[{"version_id": "v1", "ts": 1000, "page_count": 5}], managed=True)
    win = MainWindow(conn=_index(tmp_path), render_worker=StubRender(), version_mgr=vm, do_index=False)
    qtbot.addWidget(win)
    win.search_box.setText("昇腾")
    win._do_search()
    win.result_list.setCurrentRow(0)
    qtbot.waitUntil(lambda: "页" in win.detail_panel._meta_label.text(), timeout=1000)


def test_mainwindow_detail_update_loads_versions_in_background(qtbot, tmp_path, monkeypatch):
    tasks = []
    calls = []

    class FakeSignal:
        def __init__(self):
            self.callbacks = []

        def connect(self, callback):
            self.callbacks.append(callback)

        def emit(self, value=None):
            for callback in list(self.callbacks):
                if value is None:
                    callback()
                else:
                    callback(value)

    class FakeTask:
        def __init__(self, fn, label="", parent=None):
            self.fn = fn
            self.label = label
            self.done = FakeSignal()
            self.finished = FakeSignal()

        def start(self):
            tasks.append(self)

    class CountingVersions:
        def list_versions_details(self, path):
            calls.append(("list_versions_details", path))
            return [{"version_id": "v1", "ts": 1000, "page_count": 5}]

    monkeypatch.setattr(main_window_mod, "BackgroundTask", FakeTask, raising=False)
    monkeypatch.setattr(
        main_window_mod.db,
        "page_titles",
        lambda _conn, file_id: calls.append(("page_titles", file_id)) or [(1, "封面")],
    )

    win = MainWindow(conn=_index(tmp_path), render_worker=StubRender(), version_mgr=CountingVersions(), do_index=False)
    qtbot.addWidget(win)
    win._cur = _fr(path="C:/deck-a.pptx")

    win._update_detail()

    assert calls == []
    assert tasks and tasks[-1].label == "detail-load"

    result = tasks[-1].fn()
    tasks[-1].done.emit(result)
    tasks[-1].finished.emit()

    assert calls == [("list_versions_details", "C:/deck-a.pptx"), ("page_titles", 1)]
    assert win.detail_panel.tabs.tabText(2) == "历史"


def test_mainwindow_detail_update_reuses_inflight_same_file(qtbot, tmp_path, monkeypatch):
    tasks = []
    calls = []

    class FakeSignal:
        def __init__(self):
            self.callbacks = []

        def connect(self, callback):
            self.callbacks.append(callback)

        def emit(self, value=None):
            for callback in list(self.callbacks):
                if value is None:
                    callback()
                else:
                    callback(value)

    class FakeTask:
        def __init__(self, fn, label="", parent=None):
            self.fn = fn
            self.label = label
            self.done = FakeSignal()
            self.finished = FakeSignal()

        def start(self):
            tasks.append(self)

    class CountingVersions:
        def list_versions_details(self, path):
            calls.append(("list_versions_details", path))
            return [{"version_id": "v1", "ts": 1000, "page_count": 5}]

    monkeypatch.setattr(main_window_mod, "BackgroundTask", FakeTask, raising=False)
    monkeypatch.setattr(
        main_window_mod.db,
        "page_titles",
        lambda _conn, file_id: calls.append(("page_titles", file_id)) or [(1, "封面")],
    )

    win = MainWindow(conn=_index(tmp_path), render_worker=StubRender(), version_mgr=CountingVersions(), do_index=False)
    qtbot.addWidget(win)
    win._cur = _fr(path="C:/deck-a.pptx")

    win._update_detail()
    win._update_detail()
    win._update_detail()

    detail_tasks = [task for task in tasks if task.label == "detail-load"]
    assert [task.label for task in detail_tasks] == ["detail-load"]

    result = detail_tasks[0].fn()
    detail_tasks[0].done.emit(result)
    detail_tasks[0].finished.emit()

    assert calls == [("list_versions_details", "C:/deck-a.pptx"), ("page_titles", 1)]

    win._update_detail()

    detail_tasks = [task for task in tasks if task.label == "detail-load"]
    assert [task.label for task in detail_tasks] == ["detail-load", "detail-load"]


def test_detail_reselect_same_file_starts_fresh_load_after_selection_cleared(qtbot, tmp_path, monkeypatch):
    tasks = []

    class FakeSignal:
        def __init__(self):
            self.callbacks = []

        def connect(self, callback):
            self.callbacks.append(callback)

        def emit(self, value=None):
            for callback in list(self.callbacks):
                if value is None:
                    callback()
                else:
                    callback(value)

    class FakeTask:
        def __init__(self, fn, label="", parent=None):
            self.fn = fn
            self.label = label
            self.done = FakeSignal()
            self.finished = FakeSignal()

        def start(self):
            tasks.append(self)

    monkeypatch.setattr(main_window_mod, "BackgroundTask", FakeTask, raising=False)

    win = MainWindow(conn=_index(tmp_path), render_worker=StubRender(), version_mgr=StubVerMgr(), do_index=False)
    qtbot.addWidget(win)
    current = _fr(path="C:/deck-a.pptx")
    win._cur = current

    win._update_detail()
    first_task = tasks[-1]
    win._on_select(None)
    win._cur = current
    win._update_detail()

    detail_tasks = [task for task in tasks if task.label == "detail-load"]
    assert len(detail_tasks) == 2
    assert detail_tasks[0] is first_task
    assert detail_tasks[1] is not first_task


def test_mainwindow_selection_clear_resets_detail_panel(qtbot, tmp_path):
    win = MainWindow(conn=_index(tmp_path), render_worker=StubRender(), version_mgr=StubVerMgr(), do_index=False)
    qtbot.addWidget(win)
    current = _fr(path="C:/deck-a.pptx", page_count=12)
    win._cur = current
    win.detail_panel.update_for(
        current,
        1,
    )
    win.detail_panel.set_outline([(1, "cover")])

    win._on_select(None)

    assert win._cur is None
    assert win.detail_panel._path is None
    assert win.detail_panel.timeline.path() == ""
    assert "12" not in win.detail_panel._meta_label.text()


def test_mainwindow_detail_update_allows_new_file_during_inflight(qtbot, tmp_path, monkeypatch):
    tasks = []

    class FakeSignal:
        def __init__(self):
            self.callbacks = []

        def connect(self, callback):
            self.callbacks.append(callback)

        def emit(self, value=None):
            for callback in list(self.callbacks):
                if value is None:
                    callback()
                else:
                    callback(value)

    class FakeTask:
        def __init__(self, fn, label="", parent=None):
            self.fn = fn
            self.label = label
            self.done = FakeSignal()
            self.finished = FakeSignal()

        def start(self):
            tasks.append(self)

    monkeypatch.setattr(main_window_mod, "BackgroundTask", FakeTask, raising=False)

    win = MainWindow(conn=_index(tmp_path), render_worker=StubRender(), version_mgr=StubVerMgr(), do_index=False)
    qtbot.addWidget(win)

    win._cur = _fr(path="C:/deck-a.pptx")
    win._update_detail()
    win._cur = _fr(path="C:/deck-b.pptx")
    win._update_detail()

    detail_tasks = [task for task in tasks if task.label == "detail-load"]
    assert [task.label for task in detail_tasks] == ["detail-load", "detail-load"]


def test_mainwindow_detail_update_force_supersedes_same_file_inflight(qtbot, tmp_path, monkeypatch):
    tasks = []

    class FakeSignal:
        def __init__(self):
            self.callbacks = []

        def connect(self, callback):
            self.callbacks.append(callback)

        def emit(self, value=None):
            for callback in list(self.callbacks):
                if value is None:
                    callback()
                else:
                    callback(value)

    class FakeTask:
        def __init__(self, fn, label="", parent=None):
            self.fn = fn
            self.label = label
            self.done = FakeSignal()
            self.finished = FakeSignal()

        def start(self):
            tasks.append(self)

    monkeypatch.setattr(main_window_mod, "BackgroundTask", FakeTask, raising=False)

    win = MainWindow(conn=_index(tmp_path), render_worker=StubRender(), version_mgr=StubVerMgr(), do_index=False)
    qtbot.addWidget(win)
    win._cur = _fr(path="C:/deck-a.pptx")

    win._update_detail()
    win._update_detail()
    win._update_detail(force=True)

    detail_tasks = [task for task in tasks if task.label == "detail-load"]
    assert [task.label for task in detail_tasks] == ["detail-load", "detail-load"]
