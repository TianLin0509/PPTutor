"""第二轮流畅度：切进健康页 / 素材页不再无条件重扫、重解码；结果卡选中悬停不再整棵重套样式；
极光底图缓存复用。每条都钉住「省掉的那次工作」和「该做时仍然做」两面。"""
from __future__ import annotations

import json
import math
import time
import uuid

import pytest

from PySide6.QtGui import QImage
from PySide6.QtWidgets import QLabel, QVBoxLayout, QWidget

from pptx_finder import health
from pptx_finder.materials import MaterialLibrary
from pptx_finder.models import FileResult
from pptx_finder.ui import health_window as hw
from pptx_finder.ui import main_window as mw
from pptx_finder.ui import material_tab as mt
from pptx_finder.ui import theme
from pptx_finder.ui.aurora_bg import AuroraCentral


# ---------------------------------------------------------------- 健康页
class _Scanner:
    def __init__(self):
        self.calls = 0
        self.fp = ("v1",)
        self.fail = False

    def scan(self):
        self.calls += 1
        if self.fail:
            raise RuntimeError("boom")
        return health.HealthReport(deck_count=5, score=90 - self.calls)

    def fingerprint(self):
        return self.fp


def _health(qtbot, scanner):
    win = hw.HealthWindow({"win": "#ffffff"}, scanner.scan, lambda p: {"ok": True},
                          embedded=True, fingerprint_fn=scanner.fingerprint)
    qtbot.addWidget(win)
    qtbot.waitUntil(lambda: win._report is not None and not win._scan_inflight, timeout=4000)
    texts = []
    orig = win._summary.setText
    win._summary.setText = lambda t: (texts.append(t), orig(t))[1]
    return win, texts


def _settle(qtbot, win):
    qtbot.waitUntil(lambda: not win._scan_inflight and not win._scan_tasks, timeout=4000)


def test_health_reentry_with_unchanged_library_reuses_report(qtbot):
    scanner = _Scanner()
    win, texts = _health(qtbot, scanner)
    report = win._report
    for _ in range(5):
        win.refresh_if_stale()
        _settle(qtbot, win)
    assert scanner.calls == 1, "库没变，切页不该重扫"
    assert "正在体检…" not in texts, "不该再闪「正在体检…」"
    assert win._report is report and win._refresh_btn.isEnabled()


def test_health_reentry_after_library_change_rescans_quietly(qtbot):
    scanner = _Scanner()
    win, texts = _health(qtbot, scanner)
    scanner.fp = ("v2",)
    disabled = []
    orig = win._set_controls_enabled
    win._set_controls_enabled = lambda on: (disabled.append(on), orig(on))[1]
    win.refresh_if_stale()
    _settle(qtbot, win)
    assert scanner.calls == 2
    assert win._report.score == 88, "新结果要换上"
    assert "正在体检…" not in texts and False not in disabled, "静默重扫不闪、不锁按钮"


def test_health_reentry_rescans_when_result_is_old(qtbot, monkeypatch):
    scanner = _Scanner()
    win, _ = _health(qtbot, scanner)
    win._report_at = time.monotonic() - win.REUSE_SEC - 1
    win.refresh_if_stale()
    _settle(qtbot, win)
    assert scanner.calls == 2


def test_health_manual_refresh_always_rescans_visibly(qtbot):
    scanner = _Scanner()
    win, texts = _health(qtbot, scanner)
    win._refresh_btn.click()
    _settle(qtbot, win)
    assert scanner.calls == 2 and "正在体检…" in texts


def test_health_quiet_rescan_failure_keeps_previous_report(qtbot):
    scanner = _Scanner()
    win, texts = _health(qtbot, scanner)
    report = win._report
    scanner.fp, scanner.fail = ("v2",), True
    win.refresh_if_stale()
    _settle(qtbot, win)
    assert win._report is report
    assert not any("体检失败" in t for t in texts)
    scanner.fail = False
    win.refresh_if_stale()             # 失败那次没记新指纹：下次仍会重扫
    _settle(qtbot, win)
    assert win._report is not report


def test_health_window_without_fingerprint_still_scans_on_construct(qtbot):
    rep = health.HealthReport(deck_count=1, score=100)
    win = hw.HealthWindow({}, lambda: rep, lambda p: {"ok": True})
    qtbot.addWidget(win)
    qtbot.waitUntil(lambda: win._report is rep, timeout=4000)


# ---------------------------------------------------------------- 素材页
def _seed_mine(root, n=6):
    img = QImage(96, 54, QImage.Format_RGB32)
    img.fill(0xff3478f6)
    ids = []
    for i in range(n):
        mid = uuid.uuid4().hex
        d = root / mid
        d.mkdir(parents=True)
        (d / "item.json").write_text(json.dumps(
            {"id": mid, "name": f"素材{i}", "category": "图标", "created": 1000.0 - i}), "utf-8")
        img.save(str(d / "preview.png"))
        ids.append(mid)
    return ids


def _material_tab(qtbot, tmp_path, monkeypatch):
    monkeypatch.setattr(mt.MaterialTabWidget, "_default_center", staticmethod(lambda: None))
    monkeypatch.setattr(mt.team_materials, "team_reader", lambda: None)
    monkeypatch.setattr(mt.team_materials, "imported_readers", lambda: [])
    root = tmp_path / "lib"
    root.mkdir()
    ids = _seed_mine(root)
    tab = mt.MaterialTabWidget(library=MaterialLibrary(root))
    qtbot.addWidget(tab)
    tab.resize(1100, 700)
    tab.show()
    qtbot.waitUntil(lambda: tab._loaded and not tab._tasks, timeout=5000)
    tab._set_source("mine")
    qtbot.waitUntil(lambda: not tab._tasks, timeout=5000)
    return tab, root, ids


def test_material_reentry_with_unchanged_library_keeps_decoded_thumbs(qtbot, tmp_path, monkeypatch):
    tab, _, _ = _material_tab(qtbot, tmp_path, monkeypatch)
    assert tab.cache._images, "首屏缩略图应已解码"
    decoded = []
    orig = tab.cache.decode
    tab.cache.decode = lambda entries: (decoded.extend(entries), orig(entries))[1]
    rebuilt = []
    orig_bc = tab._build_categories
    tab._build_categories = lambda: (rebuilt.append(1), orig_bc())[1]
    images = dict(tab.cache._images)
    entries = tab._all
    for _ in range(5):
        tab.refresh_library()
        qtbot.waitUntil(lambda: not tab._tasks, timeout=5000)
    assert decoded == [] and rebuilt == []
    assert tab._all is entries and dict(tab.cache._images) == images


def test_material_reload_after_change_refreshes(qtbot, tmp_path, monkeypatch):
    tab, root, ids = _material_tab(qtbot, tmp_path, monkeypatch)
    gen = tab._load_gen
    item = root / ids[0] / "item.json"
    data = json.loads(item.read_text("utf-8"))
    data["name"] = "改过名的素材"
    item.write_text(json.dumps(data), "utf-8")
    tab.refresh_library()
    qtbot.waitUntil(lambda: not tab._tasks, timeout=5000)
    assert tab._load_gen == gen + 1
    assert any(e.name == "改过名的素材" for e in tab._all)


def test_material_preview_replaced_in_place_is_detected(qtbot, tmp_path, monkeypatch):
    tab, root, ids = _material_tab(qtbot, tmp_path, monkeypatch)
    gen = tab._load_gen
    img = QImage(200, 100, QImage.Format_RGB32)
    img.fill(0xffff0000)
    img.save(str(root / ids[0] / "preview.png"))
    tab.refresh_library()
    qtbot.waitUntil(lambda: not tab._tasks, timeout=5000)
    assert tab._load_gen == gen + 1, "预览图换了要重新解码"


# ---------------------------------------------------------------- 结果卡
def _result():
    return FileResult(file_id=1, path="C:/a/AI 平台.pptx", name="AI 平台.pptx", ext=".pptx",
                      mtime=time.time(), size=100, page_count=3, status="ok", score=1.0, name_hit=True)


def _legacy_sheet(item, state, active):
    bg, bar = item._state_colors(state, active)
    return f"ResultItem{{background:{bg};border-radius:12px;border:1px solid {bar};}}"


def test_result_item_state_switch_does_not_reset_stylesheet(qtbot, monkeypatch):
    item = mw.ResultItem(_result(), theme.tok(theme.DEFAULT_THEME), "")
    qtbot.addWidget(item)
    calls = []
    orig = mw.ResultItem.setStyleSheet
    monkeypatch.setattr(mw.ResultItem, "setStyleSheet",
                        lambda self, s: (calls.append(s), orig(self, s))[1])
    for _ in range(5):
        item.enterEvent(None)
        item.leaveEvent(None)
        item.set_selected(True, True)
        item.set_selected(True, False)
        item.set_selected(False)
    assert calls == [], "四种状态的样式应在构造时一次写好"


def test_result_item_pixels_match_legacy_stylesheet(qtbot):
    """新旧两种写法逐像素一致（普通 / 悬停 / 选中 / 失焦选中）。"""
    tok = theme.tok(theme.DEFAULT_THEME)
    states = (("normal", True), ("hover", True), ("sel", True), ("sel", False))
    grabs = []
    for legacy in (False, True):
        host = QWidget()
        host.setStyleSheet("background:#ffffff;")
        lay = QVBoxLayout(host)
        for state, active in states:
            it = mw.ResultItem(_result(), tok, "")
            lay.addWidget(it)
            if legacy:
                it.setStyleSheet(_legacy_sheet(it, state, active))
            else:
                it._apply(state, active)
        qtbot.addWidget(host)
        host.resize(600, 400)
        host.show()
        qtbot.waitExposed(host)
        qtbot.wait(50)
        grabs.append(host.grab().toImage())
        host.close()
    assert grabs[0] == grabs[1]


# ---------------------------------------------------------------- 极光底
class _Win:
    def __init__(self, tok):
        self._tok = tok


def test_aurora_background_is_rendered_once_and_reused(qtbot):
    owner = _Win(theme.tok(theme.DEFAULT_THEME))
    w = AuroraCentral(owner)
    qtbot.addWidget(w)
    w.resize(400, 300)
    w.grab()                      # grab 同步走一遍 paintEvent
    first = w._cache.cacheKey()
    for _ in range(5):
        w.grab()
    assert w._cache.cacheKey() == first, "同尺寸同主题反复重绘只画一次底图"
    w.resize(420, 300)
    w.grab()
    resized = w._cache.cacheKey()
    assert resized != first, "尺寸变了要重画"
    other = next(name for name, _ in theme.THEMES if name != theme.DEFAULT_THEME)
    owner._tok = theme.tok(other)
    w.grab()
    assert w._cache.cacheKey() != resized, "换主题要重画"


def test_aurora_cached_pixels_match_direct_paint(qtbot):
    from PySide6.QtCore import QRectF
    from PySide6.QtGui import QPainter, QPixmap
    from pptx_finder.ui.aurora_bg import paint_aurora
    tok = theme.tok(theme.DEFAULT_THEME)
    w = AuroraCentral(_Win(tok))
    qtbot.addWidget(w)
    w.resize(400, 300)
    w.show()
    qtbot.waitExposed(w)
    cached = w.grab().toImage()
    dpr = w.devicePixelRatioF()
    ref = QPixmap(round(400 * dpr), round(300 * dpr))
    ref.setDevicePixelRatio(dpr)
    p = QPainter(ref)
    p.setRenderHint(QPainter.Antialiasing)
    paint_aurora(p, QRectF(0, 0, 400, 300), tok)
    p.end()
    assert cached.convertToFormat(QImage.Format_RGB32) == ref.toImage().convertToFormat(QImage.Format_RGB32)


def test_health_theme_switch_reuses_vault_probe(qtbot, monkeypatch):
    probes = []
    monkeypatch.setattr(hw, "_vault_health_off_ui", lambda: (probes.append(1), {"available": False})[1])
    scanner = _Scanner()
    win, _ = _health(qtbot, scanner)
    qtbot.waitUntil(lambda: getattr(win, "_vault_payload", None) is not None and not win._scan_tasks,
                    timeout=4000)
    assert len(probes) == 1
    win.set_theme({"win": "#000000"})
    win.set_theme({"win": "#ffffff"})
    qtbot.wait(100)
    assert len(probes) == 1, "换肤不该再遍历版本库"
    win._refresh_btn.click()           # 重新体检仍会重新统计
    qtbot.waitUntil(lambda: len(probes) == 2, timeout=4000)


def test_health_index_diagnostics_load_off_ui_thread(qtbot, tmp_path, monkeypatch):
    from pptx_finder import db
    conn = db.connect(tmp_path / "i.db")
    db.init_db(conn)

    from PySide6.QtCore import QObject, Signal

    class StubRender(QObject):
        rendered = Signal(int, str)

        def request(self, *a, **k):
            pass
    win = mw.MainWindow(conn=conn, render_worker=StubRender(), do_index=False)
    qtbot.addWidget(win)
    seen = []
    monkeypatch.setattr(mw.db, "stats", lambda c, exts=None: (seen.append(c), {"file_count": 7, "page_count": 70})[1])
    win._switch_page("health")
    hwin = win._health_page_win
    got = []
    orig = hwin.set_diagnostics
    hwin.set_diagnostics = lambda items, **kw: (got.append(items[0][2]), orig(items, **kw))[1]
    win._switch_page("search")
    win._switch_page("health")
    qtbot.waitUntil(lambda: any("7 份 PPT" in t for t in got), timeout=4000)
    assert all(c is not win._conn for c in seen), "统计走后台自己的连接，不占界面线程的主连接"
    n = len(got)
    win._switch_page("search")
    win._switch_page("health")
    qtbot.waitUntil(lambda: not getattr(win, "_health_stats_inflight", False), timeout=4000)
    assert "7 份 PPT" in got[n], "再次进入先用上次的数字，不闪「正在统计」"


# ---------------------------------------------------------------- 审查补丁（r2 交叉审查 P2 ×3）

@pytest.mark.parametrize("dpr", [1.25, 1.5, 2.25])
def test_aurora_partial_repaint_matches_full_paint_at_fractional_dpr(qtbot, dpr):
    """125% / 150% / 225% 缩放：缓存贴图的局部重绘与直接整窗绘制逐像素一致（不能有取整偏移）。"""
    from PySide6.QtCore import QRect, QRectF
    from PySide6.QtGui import QColor, QPainter, QPixmap
    from pptx_finder.ui.aurora_bg import paint_aurora
    tok = theme.tok("aurora")
    w = AuroraCentral(_Win(tok))
    qtbot.addWidget(w)
    w.resize(401, 303)
    size = (math.ceil(401 * dpr), math.ceil(303 * dpr))

    def blank():
        pm = QPixmap(*size)
        pm.setDevicePixelRatio(dpr)
        pm.fill(QColor("#ff00ff"))
        return pm
    ref = blank()
    p = QPainter(ref)
    p.setRenderHint(QPainter.Antialiasing)
    paint_aurora(p, QRectF(0, 0, 401, 303), tok)
    p.end()
    ref_img = ref.toImage()
    full = blank()
    p = QPainter(full)
    w._paint_cached(p, tok)                          # 第一次：按目标像素比建缓存
    p.end()
    assert w._cache.devicePixelRatio() == dpr
    # 逻辑边界落在半个物理像素上时，最后一列/行只被部分覆盖，属于窗口边缘之外，不比
    inner_w, inner_h = math.floor(401 * dpr), math.floor(303 * dpr)
    full_img = full.toImage()
    assert sum(1 for yy in range(0, inner_h, 3) for xx in range(0, inner_w, 3)
               if full_img.pixel(xx, yy) != ref_img.pixel(xx, yy)) == 0
    for x, y, rw, rh in ((37, 41, 123, 97), (1, 1, 7, 5), (200, 150, 201, 153)):
        part = blank()
        p = QPainter(part)
        p.setClipRect(QRect(x, y, rw, rh))           # 模拟脏区重绘
        w._paint_cached(p, tok)
        p.end()
        img = part.toImage()
        x0, y0 = math.ceil(x * dpr), math.ceil(y * dpr)
        x1, y1 = math.floor((x + rw) * dpr), math.floor((y + rh) * dpr)
        bad = sum(1 for yy in range(y0, y1) for xx in range(x0, x1)
                  if img.pixel(xx, yy) != ref_img.pixel(xx, yy))
        assert bad == 0, f"局部 {x},{y},{rw},{rh} 有 {bad} 个像素与整窗绘制不同"


def test_health_vault_card_redraw_is_idempotent(qtbot, monkeypatch):
    """换肤复用旧统计后，在途统计又回来：卡片里只留一组（新的）数字。"""
    monkeypatch.setattr(hw, "_vault_health_off_ui", lambda: {"available": False})
    win, _ = _health(qtbot, _Scanner())
    qtbot.waitUntil(lambda: getattr(win, "_vault_payload", None) is not None and not win._scan_tasks,
                    timeout=4000)
    old = {"available": True, "vault_bytes": 1024, "docs": 2}
    new = {"available": True, "vault_bytes": 4096, "docs": 3}
    from PySide6.QtWidgets import QApplication
    win._vault_payload = old
    win.set_theme({"win": "#000000"})       # 复用旧统计
    QApplication.processEvents()            # 占位标签已被 deleteLater 真正销毁
    win._on_vault_probed(new)               # 在途统计到达，必须换成新数字
    QApplication.processEvents()
    win._on_vault_probed(new)               # 重复到达
    QApplication.processEvents()
    qtbot.wait(50)
    texts = [lbl.text() for lbl in win.findChildren(QLabel) if "版本库当前占用" in lbl.text()]
    assert len(texts) == 1 and "受管文档 3 份" in texts[0], texts
    assert not any("正在统计版本库占用" in lbl.text() for lbl in win.findChildren(QLabel)
                   if lbl.parent() is not None and lbl.isVisibleTo(win))


def test_material_signature_covers_legacy_per_item_previews(tmp_path):
    """旧格式团队包的缩略图来自每条素材各自的 preview.png：换图必须让签名变化。"""
    from types import SimpleNamespace
    lib = MaterialLibrary(tmp_path / "lib")
    item = SimpleNamespace(id="p1")
    folder = lib.folder(mt.mat.pack_item_id(mt.team_materials.PACK, "p1"))
    folder.mkdir(parents=True)
    (folder / "preview.png").write_bytes(b"a" * 10)
    reader = SimpleNamespace(folder=tmp_path / "pack", source="team", version="1", items=[item],
                             pptx=tmp_path / "none.pptx", _thumbs_path=tmp_path / "none.zip", _library=lib)
    before = mt.MaterialTabWidget._reader_sig(reader)
    assert before == mt.MaterialTabWidget._reader_sig(reader)
    (folder / "preview.png").write_bytes(b"b" * 20)
    assert mt.MaterialTabWidget._reader_sig(reader) != before
