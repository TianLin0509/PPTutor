"""The installed smoke route itself must run end to end with deterministic frames in CI."""
import json

import fixtures_gen as fx
from PySide6.QtCore import QTimer

from pptx_finder import preview_selftest
from pptx_finder.ui.main_window import MainWindow
from test_interactive_recovery import DeferredRender, _image


def test_packaged_workflow_route_without_office(qtbot, tmp_path, monkeypatch):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "test"))
    monkeypatch.setenv("PPTX_FINDER_OPENX", "0")
    frames = DeferredRender()
    calls = []
    original = MainWindow.__init__

    def init(self, **kwargs):
        original(self, render_worker=frames, **kwargs)

    def deliver(req_id, path, page_no, **kwargs):
        calls.append(page_no)
        QTimer.singleShot(10, lambda: frames.rendered.emit(req_id, _image(tmp_path, page_no)))

    monkeypatch.setattr(MainWindow, "__init__", init)
    monkeypatch.setattr(frames, "request", deliver)
    deck = tmp_path / "test file.pptx"
    fx.make_pptx(deck, [{"body": "封面内容"}, {"body": "第二页"}])
    report = tmp_path / "workflow.json"
    code = preview_selftest.run_preview_selftest(
        ["--preview-selftest", str(deck), str(report), "--check-workflow"])
    data = json.loads(report.read_text(encoding="utf8"))
    assert code == 0 and data["all_pass"], data
    assert data["results"][0]["recovered"] and calls[:2] == [1, 2]
