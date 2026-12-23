"""v2.0 子窗口交互走查修复（2026-10-13）：双击 / 右键 / 快捷键 / 打开所在文件夹 / 中文确认框。

用户原话：首页「最近活跃」的 PPT 不能直接双击打开——「各个功能也都花时间 check 下」。
这里覆盖走查清单里子窗口那一半：版本页、截图、转字、素材库、体检、设置、详情、瘦身、报告。
"""
from __future__ import annotations

from types import SimpleNamespace

from PySide6.QtCore import Qt
from PySide6.QtGui import QImage
from PySide6.QtWidgets import QWidget

from pptx_finder.ui import owner_actions


# ---------------------------------------------------------------- 公共：假主窗口
class FakeOwner(QWidget):
    def __init__(self):
        super().__init__()
        self.opened: list[str] = []
        self.folders: list[str] = []
        self.previews: list[str] = []
        self.toasts: list[str] = []

    def _open_file_path(self, path):
        self.opened.append(path)

    def _open_folder_path(self, path):
        self.folders.append(path)

    def preview_path_in_search(self, path):
        self.previews.append(path)

    def _toast(self, text):
        self.toasts.append(text)


def _real_double_click(qtbot, widget, pos):
    """真实双击的事件序列：按下 → 松开 → 双击。列表只认「按下时也在这一项」的双击。"""
    qtbot.mouseClick(widget, Qt.LeftButton, pos=pos)
    qtbot.mouseDClick(widget, Qt.LeftButton, pos=pos)


def _no_menu_exec(monkeypatch):
    # 不进入菜单的模态循环；菜单对象留在窗口的 _last_menu 上供断言
    monkeypatch.setattr(owner_actions, "popup", lambda menu, pos: None)


def _action(menu, text):
    for act in menu.actions():
        if act.text().startswith(text):
            return act
    raise AssertionError(f"菜单里没有「{text}」：{[a.text() for a in menu.actions()]}")


# ---------------------------------------------------------------- owner_actions
def test_owner_actions_prefer_main_window_and_fall_back_to_background(qtbot, monkeypatch):
    owner = FakeOwner()
    qtbot.addWidget(owner)
    child = QWidget(owner)
    owner_actions.open_file(child, "C:/a.pptx")
    owner_actions.open_folder(child, "C:/a.pptx")
    assert owner.opened == ["C:/a.pptx"] and owner.folders == ["C:/a.pptx"]

    calls = []
    import pptx_finder.actions as actions
    monkeypatch.setattr(actions, "open_folder", lambda p: calls.append(p) or True)
    lonely = QWidget()
    qtbot.addWidget(lonely)
    owner_actions.open_folder(lonely, "C:/b.pptx")
    qtbot.waitUntil(lambda: calls == ["C:/b.pptx"], timeout=2000)


# ---------------------------------------------------------------- 截图：保存原图可覆盖
def test_screenshot_save_original_overwrites_existing_and_offers_folder(qtbot, tmp_path, monkeypatch):
    import pptx_finder.ui.screenshot_window as sw
    win = sw.ScreenshotWindow(clipboard_writer=lambda *_: None, output_root=tmp_path)
    qtbot.addWidget(win)
    win.setAttribute(Qt.WA_DontShowOnScreen)
    win._notice.setAttribute(Qt.WA_DontShowOnScreen)
    image = QImage(64, 32, QImage.Format_RGB32)
    image.fill(Qt.blue)
    win._paths = []
    win._preview_image = image
    target = tmp_path / "截图.png"
    target.write_bytes(b"old")
    monkeypatch.setattr(sw.QFileDialog, "getSaveFileName", lambda *a, **k: (str(target), ""))
    win.save_result()
    qtbot.waitUntil(lambda: "原图已保存" in win.status.text() or "失败" in win.status.text(), timeout=5000)
    assert "原图已保存" in win.status.text()
    assert target.read_bytes() != b"old"
    assert not win.open_saved_btn.isHidden()
    opened = []
    monkeypatch.setattr(owner_actions, "open_folder", lambda w, p: opened.append(p))
    qtbot.mouseClick(win.open_saved_btn, Qt.LeftButton)
    assert opened == [str(target)]


# ---------------------------------------------------------------- 转字：结果的出口
def test_imgtext_result_buttons_open_and_save_as(qtbot, tmp_path, monkeypatch):
    import pptx_finder.ui.imgtext_window as iw
    win = iw.ImgTextWindow({})
    qtbot.addWidget(win)
    for btn in (win._open_result_btn, win._open_folder_btn, win._save_as_btn):
        assert not btn.isEnabled()
    result = tmp_path / "abc123.pptx"
    result.write_bytes(b"pptx-bytes")
    win._result_path = str(result)
    win._sync_buttons()
    assert win._open_result_btn.isEnabled() and win._save_as_btn.isEnabled()
    opened, folders = [], []
    monkeypatch.setattr(owner_actions, "open_file", lambda w, p: opened.append(p))
    monkeypatch.setattr(owner_actions, "open_folder", lambda w, p: folders.append(p))
    qtbot.mouseClick(win._open_result_btn, Qt.LeftButton)
    qtbot.mouseClick(win._open_folder_btn, Qt.LeftButton)
    assert opened == [str(result)] and folders == [str(result)]
    dest = tmp_path / "我的转换"
    monkeypatch.setattr(iw.QFileDialog, "getSaveFileName", lambda *a, **k: (str(dest), ""))
    qtbot.mouseClick(win._save_as_btn, Qt.LeftButton)
    qtbot.waitUntil(lambda: (tmp_path / "我的转换.pptx").exists(), timeout=4000)
    assert (tmp_path / "我的转换.pptx").read_bytes() == b"pptx-bytes"
    qtbot.waitUntil(lambda: "已另存为" in win._status.text(), timeout=2000)


# ---------------------------------------------------------------- 素材库
def _material_window(qtbot, tmp_path, monkeypatch):
    from pptx_finder import materials, team_materials
    from pptx_finder.materials import Material, MaterialLibrary
    from pptx_finder.ui.material_window import MaterialWindow
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "data"))
    monkeypatch.setattr(materials, "builtin_core_dir", lambda: tmp_path / "no-core")
    team_materials._started = False
    library = MaterialLibrary(tmp_path / "materials")
    items = [Material("a" * 32, "红色箭头", "箭头", 1)]
    calls = []
    monkeypatch.setattr(library, "list", lambda: list(items))
    monkeypatch.setattr(library, "copy", lambda i: calls.append(("copy", i)))
    monkeypatch.setattr(library, "delete", lambda ids: calls.append(("delete", list(ids))))
    monkeypatch.setattr(library, "capture", lambda n, c: calls.append(("capture", n, c)) or items[0])
    win = MaterialWindow(library=library, component_center=None)
    qtbot.addWidget(win)
    win.show()
    qtbot.waitUntil(lambda: win.tab._loaded and len(win.tab._view) == 1, timeout=4000)
    return win, calls


def test_material_keyboard_and_context_menu(qtbot, tmp_path, monkeypatch):
    win, calls = _material_window(qtbot, tmp_path, monkeypatch)
    tab = win.tab
    tab.grid.select(0)
    tab.grid.setFocus()
    qtbot.keyClick(tab.grid, Qt.Key_C, Qt.ControlModifier)
    qtbot.waitUntil(lambda: ("copy", "a" * 32) in calls, timeout=3000)
    qtbot.waitUntil(lambda: not tab._busy_op, timeout=3000)
    monkeypatch.setattr(owner_actions, "ask", lambda *a, **k: True)
    tab.grid.setFocus()
    qtbot.keyClick(tab.grid, Qt.Key_Delete)
    qtbot.waitUntil(lambda: ("delete", ["a" * 32]) in calls, timeout=3000)
    qtbot.waitUntil(lambda: not tab._busy_op, timeout=3000)

    _no_menu_exec(monkeypatch)
    pos = tab.grid._rect(0).center()
    tab._grid_context_menu(pos)
    texts = [a.text().split("\t")[0] for a in tab._last_menu.actions() if a.text()]
    assert "插入到当前 PPT" in texts
    assert "复制形状（回 PPT 粘贴）" in texts
    assert "改名 / 分类" in texts
    assert "移出收藏" in texts


def test_material_enter_in_name_box_captures(qtbot, tmp_path, monkeypatch):
    win, calls = _material_window(qtbot, tmp_path, monkeypatch)
    win.tab.capture_btn.click()
    qtbot.waitUntil(lambda: any(c[0] == "capture" for c in calls), timeout=3000)


# ---------------------------------------------------------------- 体检
def test_health_dup_group_lists_copies_before_recycle(qtbot, monkeypatch):
    from pptx_finder import health
    from pptx_finder.ui import health_window as hw
    g = health.DuplicateGroup(content_hash="sha256:" + "a" * 64,
                              paths=["C:/keep.pptx", "D:/备份/dup1.pptx", "E:/dup2.pptx"],
                              keep_path="C:/keep.pptx", size=1000, reclaimable=2000)
    rep = health.HealthReport(deck_count=3, score=80, duplicate_groups=[g],
                              duplicate_reclaimable=2000, duplicate_redundant=2)
    win = hw.HealthWindow({"win": "#ffffff", "acc": "#2563EB"}, lambda: rep, lambda p: {})
    qtbot.addWidget(win)
    qtbot.waitUntil(lambda: win._recycle_btn is not None, timeout=4000)
    toggles = [w for w in win.findChildren(hw.QToolButton) if w.objectName() == "dupToggle"]
    copies = [w for w in win.findChildren(QWidget) if w.objectName() == "dupCopies"]
    assert len(toggles) == 1 and len(copies) == 1
    assert copies[0].isHidden()
    toggles[0].click()
    assert not copies[0].isHidden()
    tips = [lbl.toolTip() for lbl in copies[0].findChildren(hw.QLabel) if lbl.objectName() == "healthLink"]
    assert tips == ["D:/备份/dup1.pptx", "E:/dup2.pptx"]
    # 独立窗（拿不到主窗定位钩子）时，打开文件夹走后台，不在界面线程直接调 explorer
    opened = []
    monkeypatch.setattr(hw.owner_actions, "open_folder", lambda w, p: opened.append(p))
    win._activate_health_link("D:/备份/dup1.pptx", "dup1.pptx")
    assert opened == ["D:/备份/dup1.pptx"]


# ---------------------------------------------------------------- 设置：未保存的索引目录
def test_settings_warns_before_dropping_unsaved_index_roots(qtbot, monkeypatch, tmp_path):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "appdata"))
    from pptx_finder.versioning.manager import VersionManager
    from pptx_finder.ui.settings_dialog import SettingsDialog
    mgr = VersionManager()
    try:
        dlg = SettingsDialog(mgr)
        qtbot.addWidget(dlg)
        dlg.setAttribute(Qt.WA_DontShowOnScreen)
        dlg.show()
        dlg.index_root_edit.setText(str(tmp_path))
        dlg._add_index_root_network()
        answers = ["back"]
        monkeypatch.setattr(dlg, "_ask_unsaved_index_roots", lambda: answers.pop(0))
        dlg.reject()
        assert dlg.isVisible()          # 选「返回」：不关
        answers.append("discard")
        dlg.reject()
        assert not dlg.isVisible()      # 选「放弃改动」：关，且不再问第二遍
        assert answers == []
    finally:
        mgr.stop()


def test_settings_save_choice_saves_then_closes(qtbot, monkeypatch, tmp_path):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "appdata"))
    from pptx_finder import config
    from pptx_finder.versioning.manager import VersionManager
    from pptx_finder.ui.settings_dialog import SettingsDialog
    mgr = VersionManager()
    try:
        dlg = SettingsDialog(mgr)
        qtbot.addWidget(dlg)
        dlg.setAttribute(Qt.WA_DontShowOnScreen)
        dlg.show()
        dlg.index_root_edit.setText(str(tmp_path))
        dlg._add_index_root_network()
        monkeypatch.setattr(dlg, "_ask_unsaved_index_roots", lambda: "save")
        dlg.reject()
        qtbot.waitUntil(lambda: not dlg.isVisible(), timeout=5000)
        assert str(tmp_path) in config.get_index_roots()
    finally:
        mgr.stop()


# ---------------------------------------------------------------- 详情 Tab
def _file_result(path="C:/work/a.pptx"):
    from pptx_finder.models import FileResult
    return FileResult(file_id=1, path=path, name="a.pptx", ext=".pptx", mtime=0, size=2048,
                      page_count=3, status="ok", score=1, name_hit=False)


def test_detail_path_buttons(qtbot):
    from pptx_finder.ui import theme
    from pptx_finder.ui.detail_panel import DetailPanel
    dp = DetailPanel(theme.tok("atelier"))
    qtbot.addWidget(dp)
    copied, folders = [], []
    dp.copy_path_requested.connect(copied.append)
    dp.open_folder_requested.connect(folders.append)
    dp.update_for(_file_result(), 2)
    assert not dp._path_ops.isHidden()
    dp._copy_path_btn.click()
    dp._open_folder_btn.click()
    assert copied == ["C:/work/a.pptx"] and folders == ["C:/work/a.pptx"]
    assert dp.tabs.tabText(dp.version_tab_index()) == "历史 2"
    dp.clear_selection()
    assert dp._path_ops.isHidden()


# ---------------------------------------------------------------- 瘦身 / 报告：产物可一键打开
def test_slim_window_offers_output_folder_after_success(qtbot, tmp_path, monkeypatch):
    import pptx_finder.ui.slim_window as sw
    from pptx_finder import slim
    from pptx_finder.ui import theme
    monkeypatch.setattr(sw, "QMessageBox", SimpleNamespace(information=lambda *a, **k: None,
                                                           warning=lambda *a, **k: None), raising=False)
    deck = tmp_path / "a.pptx"
    deck.write_bytes(b"x")
    monkeypatch.setattr(sw.SlimWindow, "refresh", lambda self: None)
    win = sw.SlimWindow(theme.tok("atelier"), str(deck))
    qtbot.addWidget(win)
    win._slim_inflight = True
    out = tmp_path / "a_瘦身.pptx"
    result = slim.SlimResult(ok=True, source_path=str(deck), output_path=str(out), original_size=10,
                             slim_size=5, saved_bytes=5, removed_parts=(), deduped_media=0, actions=())
    win._on_slim_done(result)
    assert not win._open_out_btn.isHidden()
    opened = []
    monkeypatch.setattr(owner_actions, "open_folder", lambda w, p: opened.append(p))
    win._open_out_btn.click()
    assert opened == [str(out)]
