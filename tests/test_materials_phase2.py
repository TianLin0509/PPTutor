"""第二期素材包离线验收。"""
import json
import os
from pathlib import Path
import zipfile

import pytest

from materials_testkit import build_pack_dir, rows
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
    tab = MaterialTabWidget(component_center=center, library=materials.MaterialLibrary(tmp_path / "lib"))
    qtbot.addWidget(tab)
    tab.resize(1440, 850)
    tab.show()
    qtbot.waitUntil(lambda: tab._loaded)
    button = tab.phase2_btn

    def shot(state):
        if os.environ.get("P2_SHOTS"):
            qtbot.wait(200)
            assert tab.width() == 1440
            from PySide6.QtGui import QColor, QPainter, QPixmap
            image = QPixmap(tab.size())
            image.fill(QColor("#F1F3F5"))
            painter = QPainter(image)
            painter.drawPixmap(0, 0, tab.grab())
            painter.end()
            assert image.save(str(Path(os.environ["P2_SHOTS"]) / f"20261213-P2-{state}-codex.png"))

    original = [e.key for e in tab._view]
    assert original and all(e.item.score == 0 for e in tab._view)
    assert button.text() == "获取第二期（可选）"
    shot("idle")
    button.click()
    assert not button.isEnabled() and "连接" in button.text()
    center._apply(SECOND, dict(phase="downloading", status=dict(received=1048576, total=3145728)))
    assert "第二期 1.0 / 3.0 MB" in tab.notice_text.text()
    shot("progress")
    center._apply(SECOND, dict(phase="error", error="网络连接中断"))
    assert button.text() == "重试获取第二期" and button.isEnabled()
    assert "现有素材照常可用" in tab.notice_text.text()
    shot("retry")
    button.click()
    center._apply(SECOND, dict(phase="installing", error=""))
    assert "校验" in button.text()
    tm.activate(pack(tmp_path, "1.0.0"), "1.0.0", kind=SECOND)
    center._apply(SECOND, dict(phase="done", version="1.0.0"))
    qtbot.waitUntil(lambda: tab._phase2_reader is not None)
    assert button.text() == "第二期 v1.0.0 已装" and not button.isEnabled()
    shot("installed")
    assert [e.key for e in tab._view[3:]] == original
    assert len({e.key for e in tab._view}) == len(tab._view)
    tab.src_buttons["phase2"].click()
    assert [e.item.page for e in tab._view] == [2, 3, 1]
    assert tab.det_source.text() == "第二期 v1.0.0（只读）"
    assert tm.verify_pack_dir(tab._phase2_reader.folder) == 3
    center._apply(SECOND, dict(latest="1.0.1"))
    assert button.text() == "更新第二期（v1.0.1）" and button.isEnabled()
    tab.resize(1280, 672)
    qtbot.wait(50)
    assert tab.width() == 1280 and tab.height() == 672
    components.uninstall(SECOND)
    center._apply(SECOND, dict(phase="idle", version=""))
    qtbot.waitUntil(lambda: tab._phase2_reader is None)
    assert button.text() == "获取第二期（可选）"
    assert [e.key for e in tab._view] == original
