"""The installed smoke route itself must run end to end with deterministic frames in CI."""
import json
from pathlib import Path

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


def test_stress_requires_every_requested_deck_state_and_round(monkeypatch):
    monkeypatch.syspath_prepend(str(Path(__file__).resolve().parents[1] / "tools"))
    import green_preview_stress as stress

    version = "2.1.35"
    rows = [{"s": state, "d": deck, "r": i, "ok": True}
            for state in ("cold", "user", "stub", "user_stub", "dead_user")
            for deck in range(4) for i in range(1, 4)]
    result = dict(done=True, error=None, version_installed=version, decks=4, rows=rows,
                  runs=60, fails=0, lingered=0)
    assert stress.passed(result, version, 3, 4)
    assert not stress.passed(dict(result, runs=1, rows=rows[:1]), version, 3, 4)
    assert not stress.passed(dict(result, error="PowerPoint was busy"), version, 3, 4)
    assert not stress.passed(dict(result, rows=rows[:-1] + rows[:1]), version, 3, 4)
    assert not stress.passed(dict(result, lingered=1), version, 3, 4)
    assert not stress.passed(dict(result, done=False), version, 3, 4)
    assert not stress.passed(result, "2.1.36", 3, 4)
    assert not stress.passed(result, version, 3, 5)
    rows[0]["ok"] = False
    assert not stress.passed(result, version, 3, 4)
