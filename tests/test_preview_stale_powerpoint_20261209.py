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


def test_open_handoff_ignores_orphaned_windowless_leftover(monkeypatch):
    """2026-12-10 公司电脑：父进程已退出的无窗口 POWERPNT 残留，不能让「打开到当前页」永远等。"""
    rows = [(4, 0, "System"), (900, 4, "svchost.exe"),
            (2448, 26172, "POWERPNT.EXE")]                    # 父进程 26172 已不在
    monkeypatch.setattr(renderer, "_pid_has_visible_window", lambda pid: False)
    monkeypatch.setattr(renderer, "_process_command_line",
                        lambda pid: '"POWERPNT.EXE" "C:\Desktop\a.pptx" /ou ""')
    assert renderer._headless_powerpoint_pids_that_block_open(rows) == set()
    monkeypatch.setattr(renderer, "_process_snapshot", lambda: rows)
    assert renderer.wait_for_external_open_ready(timeout_sec=0.1) is True


def test_open_handoff_still_waits_for_live_headless_preview_instance(monkeypatch):
    rows = [(4, 0, "System"), (900, 4, "svchost.exe"),
            (5000, 900, "POWERPNT.EXE")]                      # COM 激活服务拉起、父进程在：预览实例
    monkeypatch.setattr(renderer, "_pid_has_visible_window", lambda pid: False)
    assert renderer._headless_powerpoint_pids_that_block_open(rows) == {5000}
    monkeypatch.setattr(renderer, "_process_snapshot", lambda: rows)
    assert renderer.wait_for_external_open_ready(timeout_sec=0.1) is False


def test_open_handoff_visible_user_powerpoint_is_fine(monkeypatch):
    rows = [(4, 0, "System"), (700, 4, "explorer.exe"), (6000, 700, "POWERPNT.EXE")]
    monkeypatch.setattr(renderer, "_pid_has_visible_window", lambda pid: True)
    assert renderer._headless_powerpoint_pids_that_block_open(rows) == set()


def test_open_navigation_matches_short_and_long_path_forms():
    """2026-12-10 绿区：TEMP 是 8.3 短名，PowerPoint 报长路径，两边必须归一成同一个。"""
    import ctypes
    import os
    import sys

    from pptx_finder import actions

    if sys.platform != "win32":
        pytest.skip("Windows only")
    long = os.environ.get("ProgramFiles", r"C:\Program Files")
    buf = ctypes.create_unicode_buffer(32768)
    n = ctypes.windll.kernel32.GetShortPathNameW(long, buf, len(buf))
    short = buf.value if n else long
    if "~" not in short:
        pytest.skip("8.3 short names disabled on the system volume")
    assert actions._normalized_path(short) == actions._normalized_path(long)
    assert actions._normalized_path(short + r"\missing~1.pptx").endswith("missing~1.pptx")


def test_borrow_picks_the_only_visible_powerpoint_when_hwnd_unknown(monkeypatch):
    """2026-12-10 公司电脑：用户的 PowerPoint 51208（有窗口）+ 死进程空壳 2448。拿不到 HWND 时
    只要恰好一个有可见窗口，就借它，而不是报「无法核实」。"""
    import types

    monkeypatch.setattr(renderer, "_powerpoint_process_ids", lambda: {2448, 51208})
    monkeypatch.setattr(renderer, "_pid_for_app", lambda app: None)
    monkeypatch.setattr(renderer, "_pid_has_visible_window", lambda pid: pid == 51208)
    monkeypatch.setattr(renderer, "_initialize_renderer_com", lambda: None)
    import win32com.client
    monkeypatch.setattr(win32com.client, "GetActiveObject", lambda prog: "USER-APP")
    monkeypatch.setattr(renderer, "_release_local_app_reference", lambda: None)
    assert renderer._attach_borrowed_powerpoint() == "USER-APP"
    assert renderer._state.app_borrowed_pid == 51208


def test_borrow_still_refuses_when_two_visible_powerpoints_are_ambiguous(monkeypatch):
    import sys
    import types

    monkeypatch.setattr(renderer, "_powerpoint_process_ids", lambda: {1, 2})
    monkeypatch.setattr(renderer, "_pid_for_app", lambda app: None)
    monkeypatch.setattr(renderer, "_pid_has_visible_window", lambda pid: True)
    monkeypatch.setattr(renderer, "_initialize_renderer_com", lambda: None)
    import win32com.client
    monkeypatch.setattr(win32com.client, "GetActiveObject", lambda prog: "APP")
    monkeypatch.setattr(renderer, "_release_local_app_reference", lambda: None)
    with pytest.raises(renderer.PowerPointSessionBusy, match="cannot audit"):
        renderer._attach_borrowed_powerpoint()


def test_process_snapshot_skips_zero_thread_dead_shells():
    """真实快照里不应出现 0 线程条目（死进程空壳）；本机当前进程必然在。"""
    import os
    import sys

    if sys.platform != "win32":
        pytest.skip("Windows only")
    rows = renderer._process_snapshot()
    assert rows and any(pid == os.getpid() for pid, _p, _n in rows)


def test_orphaned_but_com_activated_preview_instance_still_blocks_open(monkeypatch):
    """评审 r1 P2-1：渲染子进程崩溃后留下的预览实例（父进程没了，但命令行带 -Embedding）仍要等。"""
    rows = [(4, 0, "System"), (5000, 31337, "POWERPNT.EXE")]
    monkeypatch.setattr(renderer, "_pid_has_visible_window", lambda pid: False)
    monkeypatch.setattr(renderer, "_process_command_line",
                        lambda pid: '"POWERPNT.EXE" /AUTOMATION -Embedding')
    assert renderer._headless_powerpoint_pids_that_block_open(rows) == {5000}
    monkeypatch.setattr(renderer, "_process_command_line", lambda pid: None)   # 读不到：保守等待
    assert renderer._headless_powerpoint_pids_that_block_open(rows) == {5000}
    monkeypatch.setattr(renderer, "_process_command_line",
                        lambda pid: '"POWERPNT.EXE" "C:\\a.pptx" /ou ""')     # 用户打开留下的残留
    assert renderer._headless_powerpoint_pids_that_block_open(rows) == set()


def test_foreign_path_refuses_when_dispatch_attaches_to_existing_process(monkeypatch):
    """评审 r1 P2-2：残留进程旁自启时，DispatchEx 若连到已有进程，绝不靠轮询认领。"""
    import win32com.client

    monkeypatch.setattr(renderer, "_powerpoint_process_ids", lambda: {2448})
    monkeypatch.setattr(renderer, "_initialize_renderer_com", lambda: None)
    monkeypatch.setattr(win32com.client, "DispatchEx", lambda prog: "APP")
    monkeypatch.setattr(renderer, "_pid_for_app", lambda app: 2448)
    monkeypatch.setattr(renderer, "_release_local_app_reference", lambda: None)
    called = []
    monkeypatch.setattr(renderer, "_discover_owned_powerpoint_pid",
                        lambda *a, **k: called.append(1) or 7777)
    with pytest.raises(renderer.PowerPointSessionBusy, match="attached to an existing"):
        renderer._get_app(foreign_pids={2448})
    assert called == []


def test_protected_view_helper_of_user_powerpoint_does_not_block_open(monkeypatch):
    # 用户 PowerPoint 6000 开着一份受保护视图的稿 → 无窗口子进程 6100（/Embedding，父=6000）
    rows = [(4, 0, "System"), (700, 4, "explorer.exe"), (6000, 700, "POWERPNT.EXE"),
            (6100, 6000, "POWERPNT.EXE")]
    monkeypatch.setattr(renderer, "_pid_has_visible_window", lambda pid: pid == 6000)
    assert renderer._headless_powerpoint_pids_that_block_open(rows) == set()
    # 父进程是无窗口的 POWERPNT（不是用户会话）时照样等
    monkeypatch.setattr(renderer, "_pid_has_visible_window", lambda pid: False)
    assert renderer._headless_powerpoint_pids_that_block_open(rows) == {6000, 6100}


def test_open_navigation_gives_up_early_when_no_powerpoint_opened_the_file(monkeypatch):
    # .pptx 关联到 WPS：系统打开后根本没有 POWERPNT，不应空等满 20 秒（评审 r2 P2-2）
    import sys
    import types

    from pptx_finder import actions

    fake_pythoncom = types.SimpleNamespace(CoInitialize=lambda: None, CoUninitialize=lambda: None)
    def _no_app(_progid):
        raise RuntimeError("no PowerPoint")
    fake_client = types.SimpleNamespace(GetActiveObject=_no_app)
    monkeypatch.setitem(sys.modules, "pythoncom", fake_pythoncom)
    monkeypatch.setitem(sys.modules, "win32com", types.SimpleNamespace(client=fake_client))
    monkeypatch.setitem(sys.modules, "win32com.client", fake_client)
    monkeypatch.setattr(actions, "_document_windows_via_accessibility", lambda target: iter(()))
    monkeypatch.setattr(actions, "_any_powerpoint_process", lambda: False)
    monkeypatch.setattr(actions, "_OPEN_NO_POWERPOINT_GIVEUP_SEC", 0.2)
    t0 = __import__("time").monotonic()
    assert actions._goto_already_open_presentation(r"C:\x\deck.pptx", 2, timeout_sec=20) is False
    assert __import__("time").monotonic() - t0 < 3


def test_borrow_falls_back_to_document_window_when_not_in_rot(monkeypatch):
    """2026-12-11 绿区压测：PowerPoint 刚被打开、还没登记 ROT，GetActiveObject 失败；
    从可见文档窗口取 Application 借用，而不是报 COM server unavailable。"""
    import types

    from pptx_finder import actions

    class _App:
        pass

    user_app = _App()
    monkeypatch.setattr(renderer, "_powerpoint_process_ids", lambda: {7000})
    monkeypatch.setattr(renderer, "_initialize_renderer_com", lambda: None)
    monkeypatch.setattr(renderer, "_release_local_app_reference", lambda: None)
    monkeypatch.setattr(renderer, "_pid_has_visible_window", lambda pid: pid == 7000)
    monkeypatch.setattr(renderer, "_pid_for_app", lambda app: 7000 if app is user_app else None)

    def _no_rot(_prog):
        raise RuntimeError("MK_E_UNAVAILABLE")

    import win32com.client
    monkeypatch.setattr(win32com.client, "GetActiveObject", _no_rot)
    import win32process
    monkeypatch.setattr(win32process, "GetWindowThreadProcessId", lambda hwnd: (1, 7000 if hwnd == 99 else 1))
    monkeypatch.setattr(renderer, "_pid_for_app", lambda app: None)   # Application.HWND 取不到
    monkeypatch.setattr(actions, "_document_windows_with_frame",
                        lambda target: iter([(99, types.SimpleNamespace(Application=user_app))]))
    assert renderer._attach_borrowed_powerpoint() is user_app
    assert renderer._state.app_mode == "borrowed" and renderer._state.app_borrowed_pid == 7000

    # 窗口取不到时照旧报 ServerUnavailable（交给上层决定自启或失败）
    renderer._state.app = None
    monkeypatch.setattr(actions, "_document_windows_with_frame", lambda target: iter(()))
    with pytest.raises(renderer.PowerPointServerUnavailable):
        renderer._attach_borrowed_powerpoint()


def test_borrow_skips_a_disappearing_frame_without_leaking_its_pid(monkeypatch):
    import types
    import win32process
    from pptx_finder import actions

    class Closing:
        @property
        def Application(self):
            raise RuntimeError("document closing")

    app = object()
    monkeypatch.setattr(renderer._state, "app_window_pid", 77, raising=False)
    monkeypatch.setattr(renderer, "_pid_has_visible_window", lambda pid: True)
    monkeypatch.setattr(win32process, "GetWindowThreadProcessId", lambda frame: (1, frame))
    windows = [(101, Closing()), (102, types.SimpleNamespace(Application=app))]
    monkeypatch.setattr(actions, "_document_windows_with_frame", lambda _: iter(windows))
    assert renderer._visible_powerpoint_app_via_window({101, 102}) is app
    assert renderer._state.app_window_pid == 102
    assert renderer._visible_powerpoint_app_via_window({101}) is None
    assert renderer._state.app_window_pid is None
