"""Green machine smoke path. Use only the disposable two-slide smoke deck."""
from __future__ import annotations

import os
import shutil
import time
import zipfile
from pathlib import Path


def _wait(app, condition, stage: str, timeout: int) -> None:
    until = time.monotonic() + timeout
    while time.monotonic() < until:
        app.processEvents()
        if condition():
            return
        time.sleep(0.02)
    raise TimeoutError(f"{stage} 等待超过 {timeout} 秒")


def _parts(deck: Path):
    with zipfile.ZipFile(deck) as z:
        return sorted((i.filename, z.read(i)) for i in z.infolist())


def exercise(src: Path, sandbox: Path) -> dict:
    """Run the application widgets, live index and version backend on fixture copies."""
    if Path(os.environ["PPTX_FINDER_DATA_DIR"]).resolve() != (sandbox / "data").resolve():
        raise RuntimeError("自检数据目录未隔离")
    from PySide6.QtCore import Qt
    from PySide6.QtWidgets import QApplication
    from . import db
    from .ui import bg_task
    from .ui.live_indexer import LiveIndexer
    from .ui.main_window import MainWindow
    from .ui.search_worker import SearchWorker
    from .versioning.manager import VersionManager
    from .versioning.watcher import VaultWatcher

    app = QApplication.instance() or QApplication(["PPT-Doctor-workflow"])
    folder = sandbox / "incoming"
    folder.mkdir()
    deck = folder / "MorningReport.pptx"
    path = str(deck)
    index = str(sandbox / "workflow.db")
    conn = db.connect(index)
    versions = VersionManager()
    win = MainWindow(conn=conn, version_mgr=versions, roots=[str(folder)], do_index=False)
    win.setAttribute(Qt.WA_DontShowOnScreen)
    win.resize(1440, 850)
    watcher = None
    try:
        if win._search_worker is None:
            win._search_worker = SearchWorker(index)
            win._search_worker.searched.connect(win._on_search_done)
            win._search_worker.start()
        if win._live is None:
            win._live = LiveIndexer(index)
            win._live.indexed.connect(win._on_live_indexed)
            win._live.start()
        watcher = VaultWatcher([str(folder)], win._live.submit)
        watcher.start()
        win.show()
        win.search_box.setText("MorningReport")
        win.search_btn.click()
        _wait(app, lambda: win._search_pending_req is None, "首次搜索", 15)
        if win.result_list.count():
            raise RuntimeError("隔离目录应当没有旧的搜索结果")
        saved = time.monotonic()
        shutil.copy2(src, deck)
        versions.snapshot_now(path, notify=False)
        _wait(app, lambda: win._cur is not None and Path(win._cur.path) == deck,
              "保存新文件后自动出现", 30)
        found = round(time.monotonic() - saved, 3)
        if win._cur.page_count != 2:
            raise RuntimeError("新稿页数不符")

        def loaded(page):
            return (win._cur_pixmap is not None and not win._cur_pixmap.isNull()
                    and win._last_preview_key is not None and win._last_preview_key[1] == page
                    and win._inflight_preview_key is None and win._view_page == page)

        _wait(app, lambda: loaded(1), "首页预览", 60)
        first_image = win._cur_pixmap.toImage()
        win.hide()
        _wait(app, lambda: win._tray_standby, "进入托盘待机", 5)
        win.show()
        _wait(app, lambda: not win._tray_standby and loaded(1), "唤起首页", 15)
        win._wheel_page(-120)
        _wait(app, lambda: loaded(2), "翻到第二页", 60)
        if first_image == win._cur_pixmap.toImage():
            raise RuntimeError("冒烟稿两页预览意外相同")
        win._wheel_page(120)
        _wait(app, lambda: loaded(1), "回翻首页", 30)
        timeline = win.detail_panel.timeline
        win.detail_panel.tabs.setCurrentIndex(win.detail_panel.version_tab_index())
        _wait(app, lambda: bool(timeline.selected_id()), "历史版本列表", 15)
        first = timeline.selected_id()
        with zipfile.ZipFile(deck, "a") as package:      # 当作用户又改了一次并保存
            package.writestr("docProps/smoke-edit.txt", "edited")
        second = _parts(deck)
        versions.snapshot_now(path, notify=False)
        timeline.show_document(path)
        _wait(app, lambda: timeline.selected_id() not in ("", first), "第二版出现", 15)
        rows = [timeline.list.item(i) for i in range(timeline.list.count())]
        timeline.list.setCurrentItem(
            next(row for row in rows if (row.data(Qt.UserRole) or {}).get("vid") == first))
        _wait(app, lambda: timeline._shown is not None and timeline._shown[0] == first, "历史预览", 60)
        timeline.switch_btn.click()
        _wait(app, lambda: not timeline._busy and "已换好" in timeline.notice.text(), "恢复成第一版", 40)
        if _parts(src) != _parts(deck):
            raise RuntimeError("恢复后的内容与初稿不符")
        _wait(app, lambda: win._active_heavy_op is None, "恢复收尾", 10)
        timeline.notice_btn.click()
        _wait(app, lambda: win._active_heavy_op is None and "已换好" in timeline.notice.text()
              and _parts(deck) == second, "撤销恢复", 40)
        return {"scenario": "workflow", "ok": True, "new_file_sec": found,
                "pages": [1, 2, 1], "tray_resumed": True, "recovered": True}
    finally:
        if watcher is not None:
            watcher.stop()
        win.close()
        try:
            _wait(app, lambda: win._closing and not any(t.isRunning() for t in list(bg_task._running)),
                  "关闭工作线程", 20)
        finally:
            versions.stop()
            conn.close()
            win.deleteLater()
            app.processEvents()
