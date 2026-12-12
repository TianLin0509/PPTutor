"""Windows Qt regression cases for switching pages, hiding, and search recovery."""
from __future__ import annotations

import pytest
from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QPixmap

from test_ui import PendingRender, PendingSearchWorker, StubThumb, _index
from pptx_finder.ui.main_window import MainWindow


class DeferredRender(PendingRender):
    def __init__(self):
        super().__init__()
        self.queue = []
        self.clears = 0

    def prefetch(self, path, page, **kwargs):
        self.queue.append(page)

    def clear(self):
        self.queue.clear()
        self.clears += 1

    def stop(self):
        self.clear()

    def wait(self, _timeout):
        return True


@pytest.fixture
def window(qtbot, tmp_path, monkeypatch):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "data"))
    conn = _index(tmp_path)
    win = MainWindow(conn=conn, render_worker=DeferredRender(),
                     thumb_worker=StubThumb(), do_index=False)
    win.resize(1440, 850)
    win.show()
    qtbot.waitExposed(win)
    yield win
    win._owns_render = False
    win.close()
    win.deleteLater()
    conn.close()


def _image(tmp_path, page):
    path = tmp_path / f"render-{page}.png"
    pix = QPixmap(320, 180)
    pix.fill(QColor("red" if page == 1 else "blue"))
    assert pix.save(str(path))
    return str(path)


def _first_page(win):
    win.search_box.setText("第一页封面")
    win._do_search()
    win._cancel_auto_preview()
    win._request_preview()
    assert win._cur.page_count == 2 and win._view_page == 1
    assert win._render.calls[-1][-1] == 1
    return win._render.calls[-1][0]


@pytest.mark.parametrize("late", ["success", "failure"])
def test_reversing_wheel_rejects_late_second_page(window, tmp_path, late):
    win = window
    first = _first_page(win)
    win._render.rendered.emit(first, _image(tmp_path, 1))
    win._wheel_page(-120)
    second = win._render.calls[-1][0]
    assert win._spin_timer.isActive()
    win._wheel_page(120)
    assert win._view_page == 1
    win._render.rendered.emit(second, _image(tmp_path, 2) if late == "success" else "")
    assert win._cur_pixmap and win._cur_pixmap.toImage().pixelColor(0, 0) == QColor("red")
    assert win._last_preview_key[1] == 1
    assert win._inflight_preview_key is None and not win._spin_timer.isActive()
    assert len(win._render.calls) == 2  # use the loaded image for page 1


def test_waiting_for_page_does_not_paint_previous_page_on_resize(window, tmp_path):
    win = window
    win._render.rendered.emit(_first_page(win), _image(tmp_path, 1))
    win._wheel_page(-120)
    win._update_pixmap()
    assert "PowerPoint" in win.image_label.text()
    assert win.image_label.pixmap().isNull()
    win._toggle_zoom()
    win._zoom_by(1.25)
    assert win._zoom == 1.0  # the hidden, cached previous page must not zoom


def test_hide_cancels_auto_preview_and_resumes_once(window, qtbot):
    win = window
    win.search_box.setText("第一页封面")
    win._do_search()
    assert win._auto_preview_timer.isActive()
    win.hide()
    qtbot.wait(win._AUTO_PREVIEW_DELAY_MS + 80)
    assert win._render.calls == []
    win.show()
    qtbot.waitUntil(lambda: len(win._render.calls) == 1, timeout=2000)
    assert win._render.calls[0][2] == 1


def test_hide_rejects_late_page_and_stops_predictive_rendering(window, tmp_path, qtbot):
    win = window
    first = _first_page(win)
    win._owns_render = True  # exercise production prefetch with the recording worker
    win.hide()
    win._render.rendered.emit(first, _image(tmp_path, 1))
    assert not win._spin_timer.isActive()
    assert win._cur_pixmap is None and win._render.queue == []
    assert win._render.clears >= 1
    win.show()
    qtbot.waitUntil(lambda: len(win._render.calls) == 2, timeout=2000)
    win._render.rendered.emit(win._render.calls[-1][0], _image(tmp_path, 1))
    assert win._render.queue == [2]
    win.hide()
    assert win._render.queue == []


@pytest.mark.parametrize("error", ["OperationalError: database is locked", "OSError: test"])
def test_search_error_is_not_no_matches_and_retry_is_scoped(window, qtbot, error):
    win = window
    # The initial recent list can be ready before the first query.
    win.search_box.setText("noSuchPresentation19928542")
    win._do_search()
    assert not win.result_list.count()
    pending = PendingSearchWorker()
    win._search_worker = pending
    win.search_box.setText("第一页封面")
    win._do_search()
    req, query, _ = pending.requests[-1]
    win._on_search_done(req, query, [], 401.0, error)
    assert win.empty_hint.isVisible()
    assert "没找到" not in win._empty_query_label.text()
    assert "换个说法" not in win._empty_tip.text()
    assert error not in win.status_label.text()
    assert win._sugg_btns["retry"].isVisible()
    qtbot.mouseClick(win._sugg_btns["retry"], Qt.LeftButton)
    new_req, new_query, _ = pending.requests[-1]
    assert new_req > req and new_query == query
    assert win._search_pending_req == new_req and win.empty_hint.isHidden()
    win._on_search_done(req, query, [], 500.0, error)
    assert win._search_pending_req == new_req
    win._on_search_done(new_req, query, [], 10.0, None)
    assert "没找到" in win._empty_query_label.text()
    assert win._sugg_btns["retry"].isHidden()


def test_retained_results_allow_retry_without_losing_original_file(window, qtbot):
    win = window
    _first_page(win)
    kept = win._cur.path
    worker = PendingSearchWorker()
    win._search_worker = worker
    win.search_box.setText("新词")
    win._do_search()
    req, query, _ = worker.requests[-1]
    win._on_search_done(req, query, [], 400, "database is busy")
    assert win._cur.path == kept and win.open_btn.isEnabled()
    assert win._retry_search_btn.isVisible()
    qtbot.mouseClick(win._retry_search_btn, Qt.LeftButton)
    assert worker.requests[-1][0] > req and worker.requests[-1][1] == "新词"
    assert win._retry_search_btn.isHidden() and not win.open_btn.isEnabled()
    win._on_search_done(worker.requests[-1][0], query, [], 30, None)
    assert win._retry_search_btn.isHidden() and win._cur is None


def test_new_deck_refresh_not_postponed_by_continuous_saves(window, qtbot, monkeypatch):
    win = window
    win.search_box.setText("最新演示稿")
    win._do_search()
    win._last_user_input_ts = win._last_bg_research_ts = 0
    monkeypatch.setattr(win, "_LIVE_REFRESH_DEBOUNCE_MS", 300)
    refreshed = []
    monkeypatch.setattr(win, "_run_passive_search", lambda: refreshed.append(True))
    for i in range(8):
        win._on_live_indexed(f"刚保存的文档{i}.pptx")
        qtbot.wait(70)
    assert len(refreshed) == 1
    # No extra automatic searches during the regular 15s budget.
    assert win._live_refresh_pending
    win._live_refresh.stop()
    win._live_status_refresh.stop()
