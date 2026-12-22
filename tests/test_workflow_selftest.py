"""The installed smoke route itself must run end to end with deterministic frames in CI."""
import json
from pathlib import Path
from types import SimpleNamespace

import pytest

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

    from pptx_finder.versioning.manager import VersionManager

    monkeypatch.setattr(MainWindow, "__init__", init)
    monkeypatch.setattr(VersionManager, "version_preview",
                        lambda _self, _vid, page=1, long_edge=0: _image(tmp_path, page))
    monkeypatch.setattr(frames, "request", deliver)
    deck = tmp_path / "test file.pptx"
    fx.make_pptx(deck, [{"body": "封面内容"}, {"body": "第二页"}])
    report = tmp_path / "workflow.json"
    code = preview_selftest.run_preview_selftest(
        ["--preview-selftest", str(deck), str(report), "--check-workflow"])
    data = json.loads(report.read_text(encoding="utf8"))
    assert code == 0 and data["all_pass"], data
    assert data["results"][0]["recovered"] and calls[:2] == [1, 2]


@pytest.mark.parametrize(("before", "documents", "protected", "expected"), [
    (set(), 1, 0, ["frame"]),
    ({42}, 1, 0, ["copy"]),
    (set(), 2, 0, ["copy"]),
    (set(), 1, 1, ["copy"]),
])
def test_selftest_closes_only_the_proven_test_frame(
    tmp_path, monkeypatch, before, documents, protected, expected,
):
    import sys
    from pptx_finder import actions

    calls = []
    deck = str(tmp_path / "deck-open.pptx")
    pres = SimpleNamespace(FullName=deck, Saved=True, Close=lambda: calls.append("copy"))
    app = SimpleNamespace(Presentations=SimpleNamespace(Count=documents),
                          Windows=SimpleNamespace(Count=documents),
                          ProtectedViewWindows=SimpleNamespace(Count=protected))
    win = SimpleNamespace(Presentation=pres, Application=app)
    monkeypatch.setattr(actions, "_document_windows_with_frame", lambda path: [(11, win)])
    monkeypatch.setattr(actions, "_document_windows_via_accessibility", lambda path: [win])
    com = []
    monkeypatch.setitem(sys.modules, "pythoncom", SimpleNamespace(
        CoInitialize=lambda: com.append("active"), CoUninitialize=lambda: com.pop()))
    monkeypatch.setitem(sys.modules, "win32process", SimpleNamespace(
        GetWindowThreadProcessId=lambda hwnd: (1, 42)))
    monkeypatch.setitem(sys.modules, "win32con", SimpleNamespace(WM_CLOSE=16))

    def close(hwnd, msg, wparam, lparam):
        assert (hwnd, msg, wparam, lparam) == (11, 16, 0, 0)
        calls.append("frame")

    def still_open(hwnd):
        assert not com and hwnd == 11
        return not calls

    monkeypatch.setitem(sys.modules, "win32gui", SimpleNamespace(
        PostMessage=close, IsWindow=still_open))
    preview_selftest._close_opened_copy(deck, before)
    assert calls == expected
    assert not com


def test_open_check_cannot_assume_unknown_processes_are_its_own(monkeypatch, tmp_path):
    from pptx_finder import actions

    opened = []
    renderer = SimpleNamespace(shutdown=lambda: None, _powerpoint_process_ids=lambda: None,
                               wait_for_external_open_ready=lambda **kwargs: True)
    monkeypatch.setattr(actions, "open_at_page", lambda *a: opened.append(a) or (True, True))
    monkeypatch.setattr(preview_selftest, "_close_opened_copy", lambda *args: None)
    outcome = preview_selftest._open_at_page_check(renderer, str(tmp_path / "deck-open.pptx"))
    assert not outcome["ok"] and outcome["error"] and not opened


def test_selftest_reports_incomplete_cleanup_even_when_jump_succeeded(monkeypatch, tmp_path):
    from pptx_finder import actions

    def cannot_close(*args):
        raise RuntimeError("window changed")

    renderer = SimpleNamespace(shutdown=lambda: None, _powerpoint_process_ids=lambda: set(),
                               wait_for_external_open_ready=lambda **kwargs: True)
    monkeypatch.setattr(actions, "open_at_page", lambda *a: (True, True))
    monkeypatch.setattr(preview_selftest, "_close_opened_copy", cannot_close)
    outcome = preview_selftest._open_at_page_check(renderer, str(tmp_path / "deck-open.pptx"))
    assert not outcome["ok"] and "window changed" in outcome["error"]


@pytest.mark.parametrize("case", ["quitting", "another_deck", "pid_changed", "hwnd_missing", "unknown"])
def test_cold_jump_waits_for_visible_quitting_holder(monkeypatch, tmp_path, case):
    """PowerPoint may still have a visible frame after Quit() has returned."""
    import sys
    from pptx_finder import actions, renderer

    events = []
    state = {"closing": False, "com": False}
    deck = tmp_path / "deck.pptx"
    deck.write_bytes(b"fake")
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path))
    monkeypatch.setattr(preview_selftest, "time", SimpleNamespace(
        sleep=lambda *_: None, monotonic=preview_selftest.time.monotonic))
    monkeypatch.setattr(renderer, "shutdown", lambda: None)
    ids = iter([17, 99 if case == "pid_changed" else 17])
    def document_frames(target):
        assert target == actions._normalized_path(str(held_path[0]))
        if case != "unknown":
            yield 53, SimpleNamespace(Presentation=SimpleNamespace(FullName=held_path[0]))

    held_path = []
    monkeypatch.setattr(renderer, "_pid_for_app", lambda app: (
        None if case in {"hwnd_missing", "unknown"} else next(ids)))
    monkeypatch.setattr(actions, "_document_windows_with_frame", document_frames)
    monkeypatch.setitem(sys.modules, "win32process", SimpleNamespace(
        GetWindowThreadProcessId=lambda hwnd: (41, next(ids))))
    monkeypatch.setattr(preview_selftest, "_render_pages", lambda r, path, tag: events.append(tag) or [])

    def pids():
        if state["closing"]:
            assert not state["com"]
            events.append("still visible")
            state["closing"] = False
            return {17}
        return set()

    def check(*args):
        events.append("open")
        assert not state["closing"] and not state["com"]
        return {"ok": True}

    def quit_app():
        events.append("quit")
        state["closing"] = True

    def held(path, *args):
        held_path.append(path)
        return SimpleNamespace(FullName=path, Close=lambda: events.append("close"))

    app = SimpleNamespace(Presentations=SimpleNamespace(Open=held, Count=int(case == "another_deck")),
                          ProtectedViewWindows=SimpleNamespace(Count=0),
                          Windows=SimpleNamespace(Count=0), Quit=quit_app)
    monkeypatch.setattr(renderer, "_powerpoint_process_ids", pids)
    monkeypatch.setattr(preview_selftest, "_open_at_page_check", check)
    monkeypatch.setitem(sys.modules, "pythoncom", SimpleNamespace(
        CoInitialize=lambda: state.update(com=True), CoUninitialize=lambda: state.update(com=False)))
    client = SimpleNamespace(DispatchEx=lambda _: app)
    monkeypatch.setitem(sys.modules, "win32com", SimpleNamespace(client=client))
    monkeypatch.setitem(sys.modules, "win32com.client", client)
    if case not in {"quitting", "hwnd_missing"}:
        preview_selftest._render_with_holder(renderer, deck, deck)
        assert events == ["borrowed", "close"]
        assert not state["com"]
        return
    assert preview_selftest._run(str(deck))["all_pass"]
    assert events == ["cold", "borrowed", "close", "quit", "still visible", "open"]


def test_cold_start_never_continues_with_a_lingering_frame(monkeypatch):
    monkeypatch.setattr(preview_selftest, "_powerpoint_running", lambda: True)
    with pytest.raises(TimeoutError):
        preview_selftest._wait_for_cold_start(timeout_sec=0)


def test_failed_jump_keeps_original_cause_alongside_cleanup_error(monkeypatch, tmp_path):
    from pptx_finder import actions

    renderer = SimpleNamespace(shutdown=lambda: None, _powerpoint_process_ids=lambda: set(),
                               wait_for_external_open_ready=lambda **kwargs: True)
    monkeypatch.setattr(actions, "open_at_page", lambda *a: (True, False))

    def cannot_close(*args):
        raise RuntimeError("window changed")

    monkeypatch.setattr(preview_selftest, "_close_opened_copy", cannot_close)
    outcome = preview_selftest._open_at_page_check(renderer, str(tmp_path / "deck-open.pptx"))
    assert not outcome["ok"]
    assert "jumped=False" in outcome["error"] and "window changed" in outcome["error"]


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
