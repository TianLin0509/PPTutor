"""2026-12-09 公司电脑预览故障回归：只有无窗口、无自动化服务的残留 POWERPNT 进程时，
点击预览要自启本程序专属的 PowerPoint，而不是永久报「正忙或等待超时」。"""
from __future__ import annotations

import pytest

from pptx_finder import renderer


@pytest.fixture(autouse=True)
def _clean_state():
    for k in ("app", "app_mode", "app_owned_pid", "app_borrowed_pid"):
        setattr(renderer._state, k, None)
    yield
    for k in ("app", "app_mode", "app_owned_pid", "app_borrowed_pid"):
        setattr(renderer._state, k, None)


def _setup(monkeypatch, *, visible: bool):
    calls = {}
    monkeypatch.setattr(renderer, "_powerpoint_process_ids", lambda: {2448})

    def borrow():
        raise renderer.PowerPointServerUnavailable("the active PowerPoint COM server is unavailable")

    def get_app(*, foreign_pids=None):
        calls["foreign"] = foreign_pids
        return "OWNED-APP"

    monkeypatch.setattr(renderer, "_attach_borrowed_powerpoint", borrow)
    monkeypatch.setattr(renderer, "_get_app", get_app)
    monkeypatch.setattr(renderer, "_pid_has_visible_window", lambda pid: visible)
    return calls


def test_stale_windowless_powerpoint_falls_back_to_owned_instance(monkeypatch):
    calls = _setup(monkeypatch, visible=False)
    assert renderer._app_for_render(allow_borrowed_session=True) == "OWNED-APP"
    assert calls["foreign"] == {2448}


def test_visible_powerpoint_without_com_server_still_fails_closed(monkeypatch):
    calls = _setup(monkeypatch, visible=True)
    with pytest.raises(renderer.PowerPointSessionBusy):
        renderer._app_for_render(allow_borrowed_session=True)
    assert "foreign" not in calls


def test_background_work_never_starts_powerpoint_beside_stale_process(monkeypatch):
    calls = _setup(monkeypatch, visible=False)
    with pytest.raises(renderer.PowerPointSessionBusy):
        renderer._app_for_render(allow_borrowed_session=False)
    assert "foreign" not in calls


def test_get_app_only_tolerates_the_listed_foreign_processes(monkeypatch):
    monkeypatch.setattr(renderer, "_powerpoint_process_ids", lambda: {2448, 31337})
    with pytest.raises(renderer.PowerPointSessionBusy, match="already running"):
        renderer._get_app(foreign_pids={2448})
