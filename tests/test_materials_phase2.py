"""第二期素材包离线验收。"""
import io
import json
import ssl
import zipfile

import pytest

from materials_testkit import build_pack_dir, make_pack, rows
from pptx_finder import components, imgtext_ocr, materials, openx_source, team_materials as tm
from pptx_finder.ui.component_center import ComponentCenter
from pptx_finder.ui.material_tab import MaterialTabWidget

SECOND = "materials2"


@pytest.fixture(autouse=True)
def isolated(monkeypatch, tmp_path):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "data"))
    monkeypatch.setattr(tm, "_started", False)
    monkeypatch.setattr(tm, "_started2", False)


def pack(tmp_path, version):
    out, _, _ = build_pack_dir(tmp_path, rows(3), version)
    folder = tmp_path / version
    with zipfile.ZipFile(out / "component.zip") as z:
        z.extractall(folder)
    if version.startswith("1.0."):
        path = folder / "index.json"
        index = json.loads(path.read_bytes())
        index["pack"] = "phase2"
        for item, score in zip(index["items"], (60, 90, 90)):
            item.update(score=score, role="流程箭头", grade="A", origin="原创补充")
        path.write_text(json.dumps(index), encoding="utf-8")
    return folder


def test_separate_rollback_uninstall(tmp_path):
    for key, version in (("materials", "1.2.0"), (SECOND, "1.0.0")):
        tm.activate(pack(tmp_path, version), version, kind=key)
    imported = tm.root() / "imported" / "saved"
    imported.mkdir(parents=True)
    for key, version in ((SECOND, "1.0.1"), ("materials", "1.2.1")):
        tm.activate(pack(tmp_path, version), version, kind=key)
        state = tm.read_state(key)
        state["current"]["dir"] = "bad"
        tm._write_state(state, key)
        assert tm.startup_check(kind=key, force=True) == "rolled_back"
        assert tm.installed_version() == "1.2.0"
        assert components.installed_version(SECOND) == "1.0.0"
    reader = tm.current_reader(SECOND)
    assert reader.thumbnail(reader.items[0])
    assert components.uninstall(SECOND) > 0
    reader.close()
    assert imported.exists() and tm.is_installed() and not tm.is_installed(SECOND)
    tm.activate(pack(tmp_path, "1.0.2"), "1.0.2", kind=SECOND)
    components.uninstall("materials")
    assert imported.exists() and tm.is_installed(SECOND)


def test_extra_file(tmp_path):
    out, _, _ = build_pack_dir(tmp_path, rows(3))
    path = out / "component.zip"
    with zipfile.ZipFile(path, "a") as z:
        z.writestr("extra.txt", b"extra")
    manifest = json.loads((out / "component.json").read_bytes())
    manifest.update(pack="phase2")
    manifest["archive"].update(hash=tm.sha256_file(path), size=path.stat().st_size)
    (out / "component.json").write_text(json.dumps(manifest), encoding="utf-8")
    with pytest.raises(imgtext_ocr.OcrUnavailable, match="extra.txt"):
        tm.install_from_file(path)
    assert not tm.read_state(SECOND) and not tm.read_state()


def test_discovery(monkeypatch):
    monkeypatch.setenv("PPTX_FINDER_OPENX", "1")
    assert tm.sources(SECOND) == [("openx", "openx:materials2")]
    index = openx_source.OpenxIndex(project_id=8214)
    versions = ["ppt-doctor-materials-1.2.0", "ppt-doctor-materials2-1.0.0"]
    monkeypatch.setattr(index, "releases", lambda timeout: [{"version": v} for v in versions])
    monkeypatch.setattr(index, "files_of", lambda r, timeout: {"component.json": r["version"]})
    for key, v in zip(("materials", SECOND), versions):
        assert openx_source._PD_VERSION.fullmatch(v)
        assert openx_source.component_manifest_url(key, index=index) == v


def test_tab(qtbot, tmp_path, monkeypatch):
    center = ComponentCenter()
    monkeypatch.setattr(center, "check_latest", lambda key: None)
    monkeypatch.setattr(center, "start", lambda key: center._apply(key, {"phase": "checking"}))
    _, core, _ = build_pack_dir(tmp_path, rows(12), "1.2.0", core=True)
    monkeypatch.setattr(materials, "builtin_core_dir", lambda: core)
    tm.install_from_file(make_pack(tmp_path / "import.pptx", rows(1)))
    tab = MaterialTabWidget(component_center=center, library=materials.MaterialLibrary(tmp_path / "lib"))
    qtbot.addWidget(tab)
    tab.resize(1440, 850)
    tab.show()
    qtbot.waitUntil(lambda: tab._loaded)
    button = tab.phase2_btn

    original = [e.key for e in tab._view]
    assert original and all(e.item.score == 0 for e in tab._view)
    assert button.text() == "获取第二期（可选）"
    button.click()
    assert not button.isEnabled() and "连接" in button.text()
    assert tab.second_bar.maximum() == 0
    center._apply("materials", dict(phase="error", error="网络中断"))
    assert tab.notice_retry.isVisible() and tab.notice_import.isVisible()
    cancelled = []
    monkeypatch.setattr(center, "cancel", cancelled.append)
    tab.second_cancel.click()
    assert cancelled == [SECOND]
    center._apply(SECOND, dict(phase="cancelled"))
    assert button.isEnabled()
    button.click()
    center._apply(SECOND, dict(phase="downloading", status=dict(received=1048576, total=3145728)))
    assert "第二期 1.0 / 3.0 MB" in tab.second_text.text()
    center._apply(SECOND, dict(phase="error", error="网络连接中断"))
    assert button.text() == "重试获取第二期" and button.isEnabled()
    assert "现有素材照常可用" in tab.second_text.text()
    button.click()
    center._apply(SECOND, dict(phase="installing", error=""))
    assert "校验" in button.text()
    tm.activate(pack(tmp_path, "1.0.0"), "1.0.0", kind=SECOND)
    center._apply(SECOND, dict(phase="done", version="1.0.0"))
    assert not button.isEnabled() and "已装" in button.text()
    qtbot.waitUntil(lambda: tab._phase2_reader is not None)
    assert button.text() == "第二期 v1.0.0 已装" and not button.isEnabled()
    assert [e.key for e in tab._view[3:]] == original
    assert len({e.key for e in tab._view}) == len(tab._view)
    tab.src_buttons["team"].click()
    assert {e.source for e in tab._view} == {"builtin", "imported"}
    assert [e.key for e in tab._view] == original
    tab.src_buttons["phase2"].click()
    assert [e.item.page for e in tab._view] == [2, 3, 1]
    assert tab.det_source.text() == "第二期 v1.0.0（只读）"
    assert tm.verify_pack_dir(tab._phase2_reader.folder) == 3
    center._apply(SECOND, dict(latest="1.0.1"))
    assert button.text() == "更新第二期（v1.0.1）" and button.isEnabled()
    tab.set_header_compact(True)
    qtbot.waitUntil(lambda: tab.minimumWidth() <= 1178)
    tab.resize(1178, 520)
    qtbot.wait(50)
    assert tab.minimumSizeHint().height() <= 520 and tab.width() == 1178
    assert tab.preview.height() < 216 and not tab.caption.isVisible()
    for widget in (button, tab.insert_btn, tab.copy_btn, tab.src_buttons["phase2"]):
        assert widget.isVisible() and tab.rect().contains(widget.mapTo(tab, widget.rect().bottomRight()))
    state = tm.read_state(SECOND)
    state["current"]["verified"] = False
    tm._write_state(state, SECOND)
    center._apply(SECOND, dict(latest="1.0.0"))
    assert button.text() == "更新第二期（v1.0.0）"
    components.uninstall(SECOND)
    center._apply(SECOND, dict(phase="idle", version=""))
    assert button.isEnabled() and "已装" not in button.text()
    qtbot.waitUntil(lambda: tab._phase2_reader is None)
    assert tab.src_buttons["all"].isChecked()
    messages = []
    monkeypatch.setattr(tab, "_toast", lambda message, level: messages.append(message))
    monkeypatch.setattr(tm, "install_from_file", lambda path: dict(kind="phase2", items=3))
    tab.import_material_file("component.zip")
    qtbot.waitUntil(lambda: bool(messages))
    assert "团队素材库·第二期" in messages[-1]
    assert button.text() == "获取第二期（可选）"
    assert [e.key for e in tab._view] == original


def test_manifest_and_hash_checks(tmp_path, monkeypatch):
    out, _, _ = build_pack_dir(tmp_path, rows(3))
    path = out / "component.zip"
    meta = out / "component.json"
    manifest = json.loads(meta.read_bytes())
    manifest.update(pack="phase2")
    monkeypatch.setattr(imgtext_ocr, "component_sources", lambda *a: [])
    with pytest.raises(imgtext_ocr.OcrUnavailable, match="内源已关闭"):
        components.fetch_manifest(SECOND)
    with pytest.raises(ValueError, match="仅从公司内源"):
        components.install(SECOND, manifest)
    for files in ([], dict(manifest["files"], extra={})):
        bad = dict(manifest, files=files)
        meta.write_text(json.dumps(bad), encoding="utf-8")
        with pytest.raises(ValueError):
            tm.install_from_file(path)
        with pytest.raises(ValueError):
            components.install(SECOND, bad)
    for value in ("bad", {"size": True}):
        bad = dict(manifest, files={**manifest["files"], "index.json": value})
        with pytest.raises(ValueError, match="文件项无效"):
            tm._validate_manifest(bad, SECOND)
    with pytest.raises(ValueError, match="大小无效"):
        tm._validate_manifest(dict(manifest, archive={"size": True}), SECOND)
    for entry in (manifest["archive"], manifest["files"]["index.json"]):
        original = entry["hash"]
        entry["hash"] = "0" * 64
        meta.write_text(json.dumps(manifest), encoding="utf-8")
        with pytest.raises((ValueError, imgtext_ocr.OcrUnavailable), match="校验失败"):
            tm.install_from_file(path)
        assert not tm.read_state(SECOND)
        entry["hash"] = original
    meta.write_text(json.dumps(manifest), encoding="utf-8")
    assert tm.install_from_file(path)["kind"] == "phase2"
    before = tm.read_state(SECOND)

    def occupied(*args):
        raise PermissionError()

    monkeypatch.setattr(tm.os, "replace", occupied)
    with pytest.raises(OSError, match="正在使用，请稍后再卸载"):
        components.uninstall(SECOND)
    assert tm.read_state(SECOND) == before and tm.verify_entry(before["current"], SECOND)


@pytest.mark.parametrize("failure, reason", [
    (None, "组件清单无效"),
    (ConnectionRefusedError(), "服务器拒绝连接"),
    (OSError("要求登录"), "要求登录"),
    (ssl.SSLError("CERTIFICATE_VERIFY_FAILED"), "证书校验失败"),
])
def test_manifest_error_reason(monkeypatch, failure, reason):
    def open_manifest(*args):
        if failure:
            raise failure
        return io.BytesIO(b"{")

    monkeypatch.setenv("PPTX_FINDER_OPENX", "1")
    monkeypatch.setattr(imgtext_ocr, "_open_manifest", open_manifest)
    with pytest.raises(imgtext_ocr.OcrUnavailable, match=reason) as error:
        components.fetch_manifest(SECOND)
    assert "外网" not in str(error.value)
    assert reason in error.value.checks[0]["reason"]


def test_only_internal_source(monkeypatch, qtbot):
    from pptx_finder.ui.component_center import ComponentDialog

    monkeypatch.setenv("PPTX_FINDER_OPENX", "1")
    monkeypatch.setattr(imgtext_ocr, "_open_manifest", lambda *a: (_ for _ in ()).throw(OSError("离线")))
    with pytest.raises(imgtext_ocr.OcrUnavailable, match="团队素材库·第二期") as error:
        components.fetch_manifest(SECOND)
    assert "外网" not in str(error.value)
    center = ComponentCenter()
    dialog = ComponentDialog(center, SECOND)
    qtbot.addWidget(dialog)
    assert dialog.where.text() == "仅从公司内源获取"


def test_uninstall_prompt(qtbot, monkeypatch):
    from PySide6.QtWidgets import QMessageBox
    from pptx_finder.ui.settings_dialog import SettingsDialog
    from pptx_finder.versioning.manager import VersionManager

    monkeypatch.setattr(ComponentCenter, "check_latest", lambda *a, **k: None)
    dlg = SettingsDialog(VersionManager())
    qtbot.addWidget(dlg)
    prompts = []
    monkeypatch.setattr(QMessageBox, "exec", lambda box: prompts.append(box.text()))
    assert not dlg._confirm_component_uninstall(SECOND)
    assert prompts == ["卸载第二期素材？第一期素材和收藏不受影响。"]


def test_over_limit(tmp_path):
    make_pack(tmp_path / tm.PACK_FILE, rows(501))
    with pytest.raises(ValueError, match="500"):
        tm.activate(tmp_path, "1.0.0", kind=SECOND)
    assert not tm.read_state(SECOND)


def test_invalid_scores(tmp_path):
    folder = pack(tmp_path, "1.0.0")
    path = folder / "index.json"
    data = json.loads(path.read_bytes())
    for row, score in zip(data["items"], ("bad", -1, 101)):
        row["score"] = score
    path.write_text(json.dumps(data), encoding="utf-8")
    assert [x.score for x in materials.PackReader(folder).items] == [0, 0, 0]
