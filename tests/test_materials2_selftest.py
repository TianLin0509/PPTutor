"""只替换内源响应和 Office 边界，保留真实下载、安装、界面及卸载逻辑。"""
import hashlib
import io
import json
import runpy
import shutil
import sys
import urllib.request
import zipfile
from types import SimpleNamespace
from unittest.mock import Mock

import pytest

from materials_testkit import build_pack_dir, rows
from pptx_finder import config, imgtext_ocr, materials, materials2_selftest as smoke, netfetch, openx_source
from pptx_finder import ppt_transfer, team_materials as team


def _package(tmp_path, second):
    version = "1.0.0" if second else "1.2.0"
    out, _, _ = build_pack_dir(tmp_path, rows(3), version)
    meta = json.loads((out / "component.json").read_bytes())
    archive = out / "component.zip"
    if second:
        meta["pack"] = "phase2"
        with zipfile.ZipFile(archive) as z:
            files = {name: z.read(name) for name in z.namelist()}
        index = json.loads(files["index.json"])
        for item, score in zip(index["items"], (42, 99, 99)):
            item["score"] = score
        files["index.json"] = json.dumps(index).encode()
        with zipfile.ZipFile(archive, "w") as z:
            for name, data in files.items():
                z.writestr(name, data)
                meta["files"][name].update(hash=hashlib.sha256(data).hexdigest(), size=len(data))
        meta["archive"].update(hash=team.sha256_file(archive), size=archive.stat().st_size)
    return json.dumps(meta).encode(), archive.read_bytes()


def _invoke(monkeypatch, report):
    monkeypatch.setattr(sys, "argv", ["PPT-Doctor.exe", "--materials2-selftest", str(report)])
    with pytest.raises(SystemExit) as exit_info:
        runpy.run_module("pptx_finder.__main__", run_name="__main__")
    return exit_info.value.code, json.loads(report.read_bytes())


def test_hidden_workflow(monkeypatch, tmp_path, qapp):
    packs = {"openx:materials": _package(tmp_path, False),
             "openx:materials2": _package(tmp_path, True)}
    user = tmp_path / "user"
    user.mkdir()
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(user))
    monkeypatch.setenv("PPTX_FINDER_UPDATE_EXTERNAL", "1")
    monkeypatch.setattr(team, "_started", True)
    monkeypatch.setattr(team, "_started2", True)
    monkeypatch.setattr(smoke, "_FIRST_COUNT", 3)
    requests = []
    inserts = []
    roots = []

    def manifest(base, timeout):
        assert openx_source.INDEX.project_id == 8214
        roots.append(config.data_dir())
        return io.BytesIO(packs[base][0])

    def urlopen(url, timeout):
        requests.append(url)
        return io.BytesIO(packs[url][1])

    def insert(path, page, output):
        assert config.data_dir() in path.parents and output.parent == config.data_dir()
        inserts.append((output.stem, page))
        shutil.copyfile(path, output)
        return [1]

    monkeypatch.setattr(imgtext_ocr, "_open_manifest", manifest)
    monkeypatch.setattr(imgtext_ocr, "archive_url", lambda base, version, name: base)
    monkeypatch.setattr(urllib.request, "urlopen", urlopen)
    monkeypatch.setattr(smoke, "_insert", insert)
    original = netfetch.download_file
    index = openx_source.INDEX
    code, report = _invoke(monkeypatch, tmp_path / "check.json")
    assert code == 0 and report["all_pass"], report
    assert requests == ["openx:materials", "openx:materials2", "openx:materials2"]
    assert inserts == [("before", 1), ("second", 2), ("after", 1),
                       ("uninstalled", 1), ("favorite", 1)]
    assert netfetch.download_file is original and openx_source.INDEX is index
    assert team._started and team._started2
    assert config.data_dir() == user and not list(user.iterdir())
    assert roots and all(not root.exists() for root in roots)
    results = report["results"]
    assert all(r["ok"] and not r["error"] and r["sec"] >= 0 for r in results)
    assert results[1]["total"] / 2 <= results[1]["received"] < results[1]["total"]
    assert results[0]["order_sha256"] == results[3]["order_sha256"]


def test_failure_report(monkeypatch, tmp_path, qapp):
    def offline(*args):
        raise ConnectionRefusedError()

    monkeypatch.setattr(imgtext_ocr, "_open_manifest", offline)
    code, report = _invoke(monkeypatch, tmp_path / "check.json")
    assert code == 1 and not report["all_pass"]
    assert "服务器拒绝连接" in report["results"][0]["error"]
    assert not report["results"][0]["ok"]
    assert smoke.run_materials2_selftest(["--materials2-selftest"]) == 2


def test_fault_is_scoped_to_selftest(monkeypatch, tmp_path):
    payload = b"x" * 2048
    monkeypatch.setattr(urllib.request, "urlopen", lambda *a, **kw: io.BytesIO(payload))
    target = tmp_path / "bundle"

    def download():
        return netfetch.download_file("fixture", target, expect_size=len(payload),
                                      expect_sha256=hashlib.sha256(payload).hexdigest())

    with smoke._disconnect_halfway():
        with pytest.raises(ConnectionResetError):
            download()
    assert not target.exists()
    assert download() == len(payload)
    assert target.read_bytes() == payload


@pytest.mark.parametrize("saved_type", [1, 13])
def test_reopens_only_own_copy(tmp_path, monkeypatch, saved_type):
    from materials_testkit import make_pack

    path = make_pack(tmp_path / "pack.pptx", rows(1))
    output = tmp_path / "trial.pptx"
    opened, closed = [], []

    def deck(kind):
        shapes = SimpleNamespace(Count=1, Item=lambda i: SimpleNamespace(Type=kind),
                                 Range=lambda: None, Paste=lambda: SimpleNamespace(Count=1))
        slide = SimpleNamespace(Shapes=shapes)
        return SimpleNamespace(Slides=SimpleNamespace(Count=1, Item=lambda i: slide, Add=lambda *a: slide))

    def open_copy(file):
        opened.append(file)
        return deck(saved_type if file == output else 1)

    session = SimpleNamespace(open=open_copy, new=lambda: deck(1), close=closed.append)
    monkeypatch.setattr(ppt_transfer, "_copy_settled", lambda obj: 1)
    monkeypatch.setattr(ppt_transfer, "_native_ready", lambda seq: True)
    monkeypatch.setattr(ppt_transfer, "flush_clipboard", lambda: None)
    monkeypatch.setattr(materials, "_save_deck", lambda pres, file: shutil.copyfile(path, file))
    if saved_type == 1:
        assert smoke._paste_and_read(session, path, 1, output) == [1]
    else:
        with pytest.raises(RuntimeError, match="形状类型"):
            smoke._paste_and_read(session, path, 1, output)
    assert len(closed) == 3
    assert opened == [tmp_path / "trial-source.pptx", output]


def test_normal_launch_does_not_import_selftest(monkeypatch):
    import builtins

    original_import = builtins.__import__

    def guarded(name, *args, **kwargs):
        assert "materials2_selftest" not in name
        return original_import(name, *args, **kwargs)

    monkeypatch.setattr(builtins, "__import__", guarded)
    monkeypatch.setitem(sys.modules, "pptx_finder.app", SimpleNamespace(main=lambda: 0))
    monkeypatch.setattr(sys, "argv", ["PPT-Doctor.exe"])
    with pytest.raises(SystemExit) as result:
        runpy.run_module("pptx_finder.__main__", run_name="__main__")
    assert result.value.code == 0


def test_borrowed_session_leaves_existing_decks_alone(monkeypatch, tmp_path):
    from pptx_finder import renderer

    app, existing = Mock(), Mock()
    app.Presentations.Count = 1
    app.Presentations.Item.return_value = existing
    monkeypatch.setitem(sys.modules, "pythoncom", Mock())
    monkeypatch.setattr(ppt_transfer, "_find_app", lambda: app)
    monkeypatch.setattr(renderer, "_request_owned_powerpoint_exit", Mock())
    monkeypatch.setattr(smoke, "_wait_owned_exit", Mock())
    monkeypatch.setattr(smoke, "_paste_and_read", lambda session, *a: [1])
    (tmp_path / "pack.pptx").touch()
    assert smoke._insert(tmp_path / "pack.pptx", 1, tmp_path / "out.pptx") == [1]
    assert not existing.mock_calls and not app.mock_calls
    renderer._request_owned_powerpoint_exit.assert_not_called()
    smoke._wait_owned_exit.assert_not_called()


def test_cleanup_timeout(monkeypatch):
    from pptx_finder import renderer

    worker = Mock()
    worker.is_alive.return_value = True
    center, tab = Mock(), Mock()
    center._threads = {"materials2": worker}
    with pytest.raises(RuntimeError, match="下载线程收尾超时"):
        smoke._stop(center, tab)
    worker.join.assert_called_once_with(timeout=10)
    tab.shutdown.assert_called_once()

    monkeypatch.setattr(renderer, "_powerpoint_process_ids", lambda: {42, 43})
    clock = iter([0, 11])
    monkeypatch.setattr(smoke, "time", SimpleNamespace(monotonic=lambda: next(clock)))
    with pytest.raises(RuntimeError, match="未退出"):
        smoke._wait_owned_exit(42)


def test_insert_timeout_is_reported(monkeypatch, tmp_path):
    def timeout(fn, *, timeout):
        assert timeout == 90
        raise ppt_transfer.MaterialTransferError("timeout")

    def exercise(root, scenario):
        with scenario("first_before"):
            (root / "source.pptx").touch()
            smoke._insert(root / "source.pptx", 1, root / "target.pptx")

    monkeypatch.setattr(ppt_transfer, "call_with_timeout", timeout)
    monkeypatch.setattr(smoke, "_exercise", exercise)
    report = tmp_path / "timeout.json"
    assert smoke.run_materials2_selftest(["--materials2-selftest", str(report)]) == 1
    data = json.loads(report.read_bytes())
    assert not data["all_pass"] and "超时" in data["results"][0]["error"]


def test_missing_uninstall_source_stops_before_powerpoint(tmp_path, monkeypatch):
    session = Mock()
    monkeypatch.setattr(ppt_transfer, "temporary_presentations", session)
    with pytest.raises(RuntimeError, match="uninstalled 插入源文件不存在"):
        smoke._insert(tmp_path / "missing.pptx", 1, tmp_path / "uninstalled.pptx")
    session.assert_not_called()
