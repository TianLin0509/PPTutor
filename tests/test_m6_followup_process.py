"""Process/resource regressions use owned stubs; never start Office or Edge."""
from __future__ import annotations

import ctypes
import threading
from types import SimpleNamespace

import pytest

from pptx_finder import openx_recorder, renderer


@pytest.mark.parametrize("failure", ["rejected", "closed", "send", "timeout"])
def test_cdp_initialization_failure_closes_socket(monkeypatch, failure):
    class Sock:
        closed = False
        def settimeout(self, value):
            pass
        def sendall(self, value):
            if failure == "send":
                raise OSError("socket refused send")
        def recv(self, size):
            if failure == "closed":
                return b""
            if failure == "timeout":
                raise TimeoutError("socket handshake timed out")
            return b"HTTP/1.1 403 Forbidden\r\n\r\n"
        def close(self):
            self.closed = True
    sock = Sock()
    monkeypatch.setattr(openx_recorder.socket, "create_connection", lambda *a, **kw: sock)
    with pytest.raises((OSError, ConnectionError, TimeoutError)):
        openx_recorder._CdpClient("ws://127.0.0.1:1234/devtools/test")
    assert sock.closed


@pytest.mark.parametrize("stage", ["port", "page"])
def test_edge_exit_during_startup_does_not_wait_for_deadline(monkeypatch, tmp_path, stage):
    class Process:
        pid = 987654
        polls = 0
        def poll(self):
            self.polls += 1
            if stage == "page" and self.polls == 1:
                return None
            return 17
    monkeypatch.setattr(openx_recorder, "find_edge", lambda env: "fake-edge.exe")
    monkeypatch.setattr(openx_recorder, "sweep_stale_temp_dirs", lambda: None)
    monkeypatch.setattr(openx_recorder, "copy_edge_login", lambda *a: None)
    monkeypatch.setattr(openx_recorder.tempfile, "mkdtemp", lambda **kw: str(tmp_path / "browser"))
    (tmp_path / "browser").mkdir()
    if stage == "page":
        (tmp_path / "browser" / "DevToolsActivePort").write_text("1234\n", "utf-8")
    monkeypatch.setattr(openx_recorder.subprocess, "Popen", lambda *a, **kw: Process())
    monkeypatch.setattr(openx_recorder, "_http_json", lambda *a, **kw: {})
    killed = []
    monkeypatch.setattr(openx_recorder, "_kill_pid_tree", killed.append)
    sleeps = []
    monkeypatch.setattr(openx_recorder.time, "sleep", lambda seconds: sleeps.append(seconds))
    lifecycle = []
    result = openx_recorder.default_run_session({"page_url": "http://openx.example/download"},
        process_callback=lambda proc, started: lifecycle.append((proc.pid, started)))
    assert result["ok"] is False
    assert sleeps == []
    assert killed == []  # Child already exited; its PID must not be targeted again.
    assert lifecycle == [(Process.pid, True), (Process.pid, False)]


def test_dispose_only_cancels_its_own_session_and_keeps_pending(tmp_path, monkeypatch):
    monkeypatch.setenv("PPTX_FINDER_OPENX_RECORD", "1")
    started = [threading.Event(), threading.Event()]
    release = threading.Event()
    count = iter(range(2))
    def session(target, *, process_callback, stop_event, **kwargs):
        i = next(count)
        proc = SimpleNamespace(pid=1000+i, poll=lambda: None)
        process_callback(proc, True)
        started[i].set()
        release.wait(3)
        process_callback(proc, False)
        return {"ok": False, "transient": True, "reason": "stopped"}
    monkeypatch.setattr(openx_recorder, "default_run_session", session)
    killed = []
    monkeypatch.setattr(openx_recorder, "_kill_pid_tree", killed.append)
    one = openx_recorder.OpenxDownloadRecorder(data_dir=tmp_path / "one")
    two = openx_recorder.OpenxDownloadRecorder(data_dir=tmp_path / "two")
    th1 = one.record(release_version="v-one", background=True)
    assert started[0].wait(2)
    th2 = two.record(release_version="v-two", background=True)
    try:
        assert started[1].wait(2)
        one.dispose()
        assert killed == [1000]
        assert one._stop_event.is_set()
        assert not two._stop_event.is_set()
    finally:
        release.set()
        th1.join(3)
        th2.join(3)
        two.dispose()
    assert one.diagnostics()["pending_count"] == 1


def test_process_spawn_after_dispose_is_reclaimed_by_its_owner(tmp_path, monkeypatch):
    rec = openx_recorder.OpenxDownloadRecorder(data_dir=tmp_path)
    killed = []
    monkeypatch.setattr(openx_recorder, "_kill_pid_tree", killed.append)
    rec.dispose()
    rec._track_process(SimpleNamespace(pid=4001, poll=lambda: None), True)
    assert killed == [4001]
    assert not rec._running_processes


def test_dispose_does_not_target_an_already_exited_child(tmp_path, monkeypatch):
    rec = openx_recorder.OpenxDownloadRecorder(data_dir=tmp_path)
    killed = []
    monkeypatch.setattr(openx_recorder, "_kill_pid_tree", killed.append)
    rec._track_process(SimpleNamespace(pid=4002, poll=lambda: 0), True)
    rec.dispose()
    assert killed == []


def test_update_shutdown_disposes_recorder(monkeypatch):
    from pptx_finder.ui.update_ui import UpdateController
    events = []
    fake = SimpleNamespace(remove_listener=lambda cb: events.append("remove"),
                           dispose=lambda: events.append("dispose"))
    monkeypatch.setattr(openx_recorder, "RECORDER", fake)
    obj = SimpleNamespace(_recorded_cb=object(), _dialog=None, _check=None, _dl=None)
    UpdateController.shutdown(obj)
    assert events == ["remove", "dispose"]


def test_dispose_cancels_delayed_resume_without_dropping_pending(tmp_path, monkeypatch):
    monkeypatch.setenv("PPTX_FINDER_OPENX_RECORD", "1")
    calls = []
    rec = openx_recorder.OpenxDownloadRecorder(data_dir=tmp_path,
        run_session=lambda target: calls.append(target) or {"ok": False, "transient": True})
    rec.record(release_version="pending", background=False)
    calls.clear()
    timer = rec.resume_pending(delay_sec=30)
    assert timer is not None
    rec.dispose()
    timer.join(1)
    assert not timer.is_alive() and not calls
    assert rec.diagnostics()["pending_count"] == 1


def _kernel(monkeypatch, *, fail=False):
    rows = [(41, 9, "POWERPNT.EXE"), (42, 10, "msedge.exe"), (43, 11, "powerpnt.exe")]
    state = SimpleNamespace(pos=0, snapshots=0, closes=[])
    class Function:
        def __init__(self, fn): self.fn = fn
        def __call__(self, *args): return self.fn(*args)
    def create(*args):
        state.snapshots += 1
        return 818
    def fill(ptr):
        pid, parent, exe = rows[state.pos]
        ptr._obj.th32ProcessID = pid
        ptr._obj.th32ParentProcessID = parent
        ptr._obj.cntThreads = 3          # 活进程至少 1 个线程（0 线程的死空壳会被快照过滤）
        ptr._obj.szExeFile = exe
        return True
    def first(handle, ptr):
        state.pos = 0
        return fill(ptr)
    def next_(handle, ptr):
        state.pos += 1
        if fail or state.pos == len(rows):
            ctypes.set_last_error(5 if fail else 18)
            return False
        return fill(ptr)
    kernel = SimpleNamespace(CreateToolhelp32Snapshot=Function(create),
        Process32FirstW=Function(first), Process32NextW=Function(next_),
        CloseHandle=Function(lambda handle: state.closes.append(handle) or True))
    monkeypatch.setattr(ctypes, "WinDLL", lambda *a, **kw: kernel)
    return state


@pytest.mark.skipif(renderer.os.name != "nt", reason="Windows process snapshot")
def test_powerpoint_pid_enumeration_uses_one_snapshot_and_closes_it(monkeypatch):
    import win32api
    import win32process
    monkeypatch.setattr(win32process, "EnumProcesses", lambda: [41,42,43])
    monkeypatch.setattr(win32api, "OpenProcess", lambda *a: pytest.fail("per-process open"))
    state = _kernel(monkeypatch)
    assert renderer._powerpoint_process_ids() == {41,43}
    assert state.snapshots == 1
    assert state.closes == [818]


@pytest.mark.skipif(renderer.os.name != "nt", reason="Windows process snapshot")
def test_process_snapshot_failure_does_not_report_audited_empty_set(monkeypatch):
    state = _kernel(monkeypatch, fail=True)
    assert renderer._powerpoint_process_ids() is None
    assert state.closes == [818]


@pytest.mark.skipif(renderer.os.name != "nt", reason="Windows process snapshot")
def test_parent_pid_reuses_snapshot_helper(monkeypatch):
    state = _kernel(monkeypatch)
    assert renderer._parent_pid_for_process(43) == 11
    assert state.snapshots == 1 and state.closes == [818]
