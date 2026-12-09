"""R3（2026-12-07）托盘双态、内存热层、隐藏瘦身、礼让与冷启动延迟导入。

背景：PPT Doctor 99% 的时间躺在托盘里没人搜，但热层每 1 秒落盘、增量层每 15 秒
整份重写（20 万条 25 MB），黄区一轮 1.2 秒 CPU。这里钉住：
  · 进托盘后落盘与对账改低频，但刚记账的新文件照样立刻搜得到（内存热层）；
  · 内存热层与落盘热层逐条同口径；
  · 隐藏 90 秒后主动放掉预览大图、名称索引映射与只读连接；
  · PowerPoint 放映 / 用户正在操作时增量层对账让路，但最多推 2 分钟；
  · 冷启动不再导入 updater（urllib/http/email）与 ppt_transfer。
"""
from __future__ import annotations

import os
import subprocess
import sys
import time
from pathlib import Path

from pptx_finder import db, hot_names, namestore, search
from pptx_finder.ui import search_worker as sw_mod


def _disk_hot_store(paths, dest: Path):
    builder = namestore.NameStoreBuilder()
    try:
        for p, size, mtime, is_dir in sw_mod._hot_entries(paths):
            if is_dir:
                builder.add_dir(p, mtime)
            else:
                builder.add(p, size, mtime)
        return namestore.NameStore(builder.write(dest))
    finally:
        builder.close()


def _make_files(root: Path) -> list[str]:
    names = ["20261207-季度汇报.pptx", "Résumé Final.DOCX", "資料彙整.xlsx",
             "notes.txt", "MixedCase_Report.PDF", "~$临时锁.pptx"]
    paths = []
    for n in names:
        f = root / n
        f.write_bytes(b"x" * (len(n) + 3))
        paths.append(str(f))
    d = root / "新建文件夹 2026"
    d.mkdir()
    paths.append(str(d))
    paths.append(str(root / "已经删掉.txt"))      # 不存在：两边都不该收
    return paths


# ---------------------------------------------------------------- 内存热层口径


def test_memory_hot_store_matches_disk_hot_layer_entry_by_entry(tmp_path, monkeypatch):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "data"))
    root = tmp_path / "src"
    root.mkdir()
    paths = _make_files(root)
    mem = sw_mod.build_memory_hot_store(paths)
    disk = _disk_hot_store(paths, tmp_path / "disk-hot.idx")
    try:
        assert mem.count == disk.count
        assert [mem.entry(i) for i in range(mem.count)] == [
            disk.entry(i) for i in range(disk.count)]
        assert [mem.norm_name(i) for i in range(mem.count)] == [
            disk.norm_name(i) for i in range(disk.count)]
        cases = [
            ("季度汇报", {}), ("资料汇整", {}), ("resume", {}), ("report", {}),
            ("Report", {"case_sensitive": True}), ("*.txt", {}), ("新建文件夹", {}),
            ("ext:pptx", {}), ("notes", {"exts": (".txt",)}), ("2026", {"sort_keys": ("name",)}),
            ("已经删掉", {}),
        ]
        for query, kw in cases:
            got = [(r.path, r.name, r.size) for r in search.search_names([mem], query, **kw)]
            want = [(r.path, r.name, r.size) for r in search.search_names([disk], query, **kw)]
            assert got == want, query
        assert search.search_names([mem], "已经删掉") == []
    finally:
        mem.close()
        disk.close()


def test_memory_hot_store_ranks_like_disk_hot_when_layered_over_main(tmp_path, monkeypatch):
    """叠在全量层之上时，排序、去重、同路径覆盖与落盘热层完全一致。"""
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "data"))
    root = tmp_path / "src"
    root.mkdir()
    old = root / "季度汇报-旧.pptx"
    old.write_bytes(b"1")
    main_builder = namestore.NameStoreBuilder()
    main_builder.add(str(old), 1, old.stat().st_mtime)
    main_builder.write(kind=namestore.MAIN)
    main_builder.close()
    old.write_bytes(b"123456")                 # 热层记的是更新后的大小
    fresh = root / "季度汇报-新.pptx"
    fresh.write_bytes(b"xy")
    paths = [str(old), str(fresh)]
    main = namestore.open_store(namestore.MAIN)
    mem = sw_mod.build_memory_hot_store(paths)
    disk = _disk_hot_store(paths, tmp_path / "disk-hot.idx")
    try:
        got = [(r.path, r.size) for r in search.search_names([main, mem], "季度汇报")]
        want = [(r.path, r.size) for r in search.search_names([main, disk], "季度汇报")]
        assert got == want
        assert sorted(got) == sorted([(str(old), 6), (str(fresh), 2)])
    finally:
        main.close()
        mem.close()
        disk.close()


def test_memory_hot_store_falls_back_when_namestore_layout_changes(tmp_path, monkeypatch):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "data"))
    f = tmp_path / "兜底路径.txt"
    f.write_text("x", encoding="utf-8")

    def boom(_builder):
        raise AttributeError("layout changed")

    monkeypatch.setattr(sw_mod, "_serialize_builder", boom)
    mem = sw_mod.build_memory_hot_store([str(f)])
    try:
        assert [r.path for r in search.search_names([mem], "兜底路径")] == [str(f)]
    finally:
        mem.close()
    # 不碰正式指针
    assert namestore.current_data_path(namestore.HOT) is None


# ---------------------------------------------------------------- SearchWorker 直通


def _wait_result(qtbot, worker, req_id, query, mode="any_filename"):
    got = {}

    def on_done(rid, q, results, elapsed, error):
        if rid == req_id:
            got["results"] = results
            got["elapsed"] = elapsed
            got["error"] = error

    worker.searched.connect(on_done)
    worker.request(req_id, query, mode)
    qtbot.waitUntil(lambda: "results" in got, timeout=5000)
    worker.searched.disconnect(on_done)
    return got


def test_search_worker_hits_unpublished_hot_path_immediately(qtbot, tmp_path, monkeypatch):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "data"))
    worker = sw_mod.SearchWorker(str(tmp_path / "x.db"))
    worker.start()
    try:
        hits = 0
        for i in range(20):
            f = tmp_path / f"刚建的文件{i:02d}.md"
            f.write_text("x", encoding="utf-8")
            worker.set_hot_overlay([str(f)])
            got = _wait_result(qtbot, worker, i + 1, f"刚建的文件{i:02d}")
            assert got["error"] is None
            hits += [r.path for r in got["results"]] == [str(f)]
        assert hits == 20
        # 一次都没写盘
        assert namestore.current_data_path(namestore.HOT) is None
        worker.set_hot_overlay(())
        got = _wait_result(qtbot, worker, 99, "刚建的文件")
        assert got["results"] == []
    finally:
        worker.stop()
        worker.wait(3000)


def test_search_worker_release_idle_resources_closes_store_and_connection(
        qtbot, tmp_path, monkeypatch):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "data"))
    conn = db.connect(tmp_path / "ui.db")
    db.init_db(conn)
    conn.close()
    f = tmp_path / "映射释放.txt"
    f.write_text("x", encoding="utf-8")
    b = namestore.NameStoreBuilder()
    b.add(str(f), 1, f.stat().st_mtime)
    b.write(kind=namestore.MAIN)
    b.close()
    worker = sw_mod.SearchWorker(str(tmp_path / "ui.db"))
    worker.start()
    try:
        assert _wait_result(qtbot, worker, 1, "映射释放")["results"]
        assert _wait_result(qtbot, worker, 2, "映射释放", mode="all")["error"] is None
        assert worker._name_store_obj
        worker.release_idle_resources()
        qtbot.waitUntil(lambda: worker._name_store_obj is None
                        and not worker._release_conn_requested, timeout=3000)
        # 释放后照常能搜（懒开）
        assert _wait_result(qtbot, worker, 3, "映射释放")["results"]
        assert _wait_result(qtbot, worker, 4, "映射释放", mode="all")["error"] is None
    finally:
        worker.stop()
        worker.wait(3000)


# ---------------------------------------------------------------- 主窗托盘双态


def _window(qtbot, tmp_path, monkeypatch):
    from pptx_finder.ui import theme
    from pptx_finder.ui.main_window import MainWindow

    monkeypatch.setattr(theme, "apply_to_app", lambda *a, **k: None)
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "appdata"))
    conn = db.connect(tmp_path / "ui.db")
    db.init_db(conn)
    win = MainWindow(conn=conn, do_index=False, index_all_files_enabled=True)
    qtbot.addWidget(win)
    return win, conn


class _FakeWorker:
    def __init__(self):
        self.overlay = ()
        self.released = 0

    def set_hot_overlay(self, paths):
        self.overlay = tuple(paths)

    def release_idle_resources(self):
        self.released += 1

    def invalidate_name_store(self):
        pass


def test_tray_standby_defers_disk_write_but_name_is_searchable_at_once(qtbot, tmp_path, monkeypatch):
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    fake = _FakeWorker()
    win._search_worker = fake
    try:
        win.show()
        qtbot.waitExposed(win)
        win.hide()
        assert win._tray_standby
        assert win._inventory_reconcile_timer.interval() == win._STANDBY_RECONCILE_INTERVAL_MS
        f = tmp_path / "托盘里新建.txt"
        f.write_text("x", encoding="utf-8")
        win.note_names_changed([str(f)])
        # 内存热层立刻拿到；落盘推到待机窗口
        assert fake.overlay == (str(f),)
        assert win._hot_write_timer.remainingTime() > 60_000
        qtbot.wait(1500)
        assert namestore.current_data_path(namestore.HOT) is None
        assert not win._hot_write_inflight
        # 唤起：前台节拍恢复；首搜窗口里不换索引（内存热层兜着），稍后异步落一次盘
        win.show()
        qtbot.waitExposed(win)
        assert not win._tray_standby
        assert win._inventory_reconcile_timer.interval() == win._INVENTORY_RECONCILE_INTERVAL_MS
        assert 1000 < win._hot_write_timer.remainingTime() <= win._STANDBY_WAKE_HOT_WRITE_MS
        assert fake.overlay == (str(f),)
        win._hot_write_timer.stop()
        win._write_hot_layer()               # 把「稍后」快进到现在
        assert win._hot_write_timer.interval() == win._HOT_WRITE_DEBOUNCE_MS   # 长间隔不残留
        qtbot.waitUntil(lambda: namestore.current_data_path(namestore.HOT) is not None
                        and not win._hot_write_inflight, timeout=5000)
        qtbot.waitUntil(lambda: fake.overlay == (), timeout=3000)
        assert win._hot_names.unpublished_paths() == ()
    finally:
        win._search_worker = None
        conn.close()


def test_deleted_name_leaves_memory_layer_without_being_recorded_as_new(qtbot, tmp_path, monkeypatch):
    """R4：流水账报删除时，只撤热层里还记着的条目，不把别的路径当新文件记进来。"""
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    fake = _FakeWorker()
    win._search_worker = fake
    try:
        f = tmp_path / "刚建就删.txt"
        f.write_text("x", encoding="utf-8")
        win.note_names_changed([str(f)])
        assert fake.overlay == (str(f),)
        f.unlink()
        win.note_names_deleted([str(f), str(tmp_path / "早已并入增量层.txt")])
        assert fake.overlay == ()
        assert len(win._hot_names) == 0
    finally:
        win._search_worker = None
        conn.close()


def test_never_shown_window_keeps_one_second_cadence(qtbot, tmp_path, monkeypatch):
    """构造后没进过托盘（测试、启动早期）：节拍与旧版一致。"""
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    try:
        assert not win._tray_standby
        f = tmp_path / "前台新建.txt"
        f.write_text("x", encoding="utf-8")
        win.note_names_changed([str(f)])
        assert win._hot_write_timer.remainingTime() <= win._HOT_WRITE_DEBOUNCE_MS
        qtbot.waitUntil(lambda: namestore.current_data_path(namestore.HOT) is not None,
                        timeout=5000)
    finally:
        conn.close()


def test_standby_pending_cap_forces_prompt_write(qtbot, tmp_path, monkeypatch):
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    monkeypatch.setattr(type(win), "_STANDBY_HOT_PENDING_MAX", 3)
    try:
        win._enter_tray_standby()
        files = []
        for i in range(3):
            f = tmp_path / f"攒满{i}.txt"
            f.write_text("x", encoding="utf-8")
            files.append(str(f))
        win.note_names_changed(files[:2])
        assert win._hot_write_timer.remainingTime() > 60_000
        win.note_names_changed(files[2:])
        assert win._hot_write_timer.remainingTime() <= 5000
    finally:
        conn.close()


def test_failed_hot_write_keeps_memory_overlay(qtbot, tmp_path, monkeypatch):
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    fake = _FakeWorker()
    win._search_worker = fake
    monkeypatch.setattr(hot_names, "refresh_hot_layer",
                        lambda snap: (_ for _ in ()).throw(OSError("disk full")))
    try:
        f = tmp_path / "写盘失败.txt"
        f.write_text("x", encoding="utf-8")
        win.note_names_changed([str(f)])
        qtbot.waitUntil(lambda: win._hot_write_failures >= 1 and not win._hot_write_inflight,
                        timeout=5000)
        assert fake.overlay == (str(f),)   # 没落成盘：内存热层继续兜着
    finally:
        win._hot_write_timer.stop()
        win._search_worker = None
        conn.close()


def test_fold_into_overlay_drops_memory_overlay(qtbot, tmp_path, monkeypatch):
    from pptx_finder.ui.main_window import MainWindow

    win, conn = _window(qtbot, tmp_path, monkeypatch)
    fake = _FakeWorker()
    win._search_worker = fake
    try:
        win._enter_tray_standby()
        f = tmp_path / "并入增量层.txt"
        f.write_text("x", encoding="utf-8")
        win.note_names_changed([str(f)])
        assert fake.overlay == (str(f),)
        res = MainWindow._reconcile_inventory_dirs_sync((), win._hot_names.snapshot())
        win._on_inventory_reconciled(res)
        assert fake.overlay == ()
        assert win._hot_names.unpublished_paths() == ()
    finally:
        win._hot_write_timer.stop()
        win._search_worker = None
        conn.close()


def test_hidden_idle_slim_releases_preview_and_name_store(qtbot, tmp_path, monkeypatch):
    from PySide6.QtGui import QPixmap

    win, conn = _window(qtbot, tmp_path, monkeypatch)
    fake = _FakeWorker()
    win._search_worker = fake
    requested = []
    monkeypatch.setattr(win, "_request_preview", lambda: requested.append(1))
    try:
        win.show()
        qtbot.waitExposed(win)
        win._cur = object()
        win._cur_pixmap = QPixmap(2560, 1440)
        win.hide()
        assert win._standby_slim_timer.isActive()
        assert win._standby_slim_timer.interval() == win._STANDBY_SLIM_DELAY_MS
        win._standby_slim_timer.stop()
        win._slim_hidden_memory()
        assert win._cur_pixmap is None
        assert fake.released == 1
        assert win.standby_diagnostics()["slimmed"] == 1
        win.show()
        qtbot.waitExposed(win)
        qtbot.waitUntil(lambda: requested == [1], timeout=2000)   # 唤起即按磁盘缓存重建预览
    finally:
        win._cur = None
        win._search_worker = None
        conn.close()


def test_show_before_slim_cancels_it(qtbot, tmp_path, monkeypatch):
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    try:
        win.show()
        qtbot.waitExposed(win)
        win.hide()
        assert win._standby_slim_timer.isActive()
        win.show()
        qtbot.waitExposed(win)
        assert not win._standby_slim_timer.isActive()
    finally:
        conn.close()


# ---------------------------------------------------------------- 礼让


def _queue_dirty(win, tmp_path):
    d = tmp_path / "脏目录"
    d.mkdir(exist_ok=True)
    (d / "a.txt").write_text("x", encoding="utf-8")
    win.note_inventory_dir_dirty(str(d))


def test_reconcile_yields_while_powerpoint_slideshow_runs(qtbot, tmp_path, monkeypatch):
    from pptx_finder.ui import main_window as mw

    win, conn = _window(qtbot, tmp_path, monkeypatch)
    try:
        _queue_dirty(win, tmp_path)
        monkeypatch.setattr(mw, "_presentation_running", lambda: True)
        win._run_inventory_reconcile()
        assert not win._inventory_reconcile_inflight
        assert win._dirty_inventory_dirs              # 一个都没拿走
        assert win.standby_diagnostics()["deferred_reconciles"] == 1
        # 最多推 2 分钟：到点照跑
        win._reconcile_deferred_since = time.monotonic() - win._RECONCILE_MAX_DEFER_SEC - 1
        win._run_inventory_reconcile()
        assert win._inventory_reconcile_inflight
        qtbot.waitUntil(lambda: not win._inventory_reconcile_inflight, timeout=5000)
    finally:
        conn.close()


def test_reconcile_yields_after_recent_user_input(qtbot, tmp_path, monkeypatch):
    from PySide6.QtCore import Qt
    from pptx_finder.ui import main_window as mw

    win, conn = _window(qtbot, tmp_path, monkeypatch)
    monkeypatch.setattr(mw, "_presentation_running", lambda: False)
    try:
        _queue_dirty(win, tmp_path)
        win.show()
        qtbot.waitExposed(win)
        qtbot.keyClick(win.search_box, Qt.Key_A)
        assert win._last_interaction_ts > 0
        win._run_inventory_reconcile()
        assert not win._inventory_reconcile_inflight
        win._last_interaction_ts = time.monotonic() - win._INTERACTION_QUIET_SEC - 1
        win._run_inventory_reconcile()
        assert win._inventory_reconcile_inflight
        qtbot.waitUntil(lambda: not win._inventory_reconcile_inflight, timeout=5000)
    finally:
        win._debounce.stop()        # 按键启动的搜索防抖不能在库关掉后才触发
        win.close()
        conn.close()


def test_presentation_probe_is_cheap_and_safe():
    from pptx_finder.ui import main_window as mw

    started = time.perf_counter()
    for _ in range(2000):
        assert mw._presentation_running() in (True, False)
    per_call_ms = (time.perf_counter() - started) * 1000 / 2000
    assert per_call_ms < 0.5


# ---------------------------------------------------------------- 冷启动 / 小缺陷


def test_main_window_import_does_not_pull_updater_or_transfer():
    code = (
        "import sys; import pptx_finder.app; "
        "print(','.join(m for m in ('pptx_finder.updater', 'pptx_finder.ppt_transfer', "
        "'urllib.request', 'http.client', 'pptx_finder.report_insights', "
        "'pptx_finder.ui.update_ui') if m in sys.modules))"
    )
    out = subprocess.run(
        [sys.executable, "-c", code], capture_output=True, text=True, timeout=120,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    )
    assert out.returncode == 0, out.stderr[-2000:]
    assert out.stdout.strip() == ""


def test_lazy_modules_stay_monkeypatchable(monkeypatch):
    from pptx_finder import ppt_transfer, updater
    from pptx_finder.ui import main_window as mw

    assert mw.updater is updater
    assert mw.ppt_transfer is ppt_transfer
    sentinel = object()
    monkeypatch.setattr(mw.ppt_transfer, "list_presentations", sentinel)
    assert mw._lazy_module("ppt_transfer").list_presentations is sentinel

    class FakeUpdater:
        @staticmethod
        def is_frozen():
            return True

    monkeypatch.setattr(mw, "updater", FakeUpdater)
    assert mw._is_frozen() is True
    assert mw.UpdateController.__name__ == "UpdateController"


def test_main_window_source_has_no_mojibake_and_group_header_uses_middle_dot(qtbot, tmp_path, monkeypatch):
    src = Path(__import__("pptx_finder.ui.main_window", fromlist=["x"]).__file__).read_text(
        encoding="utf-8")
    for bad in ("璋㈠箷", "閿洏", "鎮簬鐘舵", " 路 "):
        assert bad not in src
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    try:
        from pptx_finder.models import FileResult

        now = time.time()
        results = [FileResult(file_id=i, path=str(tmp_path / f"f{i}.pptx"), name=f"f{i}.pptx",
                              ext=".pptx", mtime=now - i, size=1, page_count=1, status="ok",
                              score=1.0, name_hit=True)
                   for i in range(3)]
        monkeypatch.setattr(win, "_should_group_by_time", lambda: True)
        plan = win._build_render_plan(results)
        heads = [p[1] for p in plan if p[0] == "h"]
        assert heads and all(" · " in h for h in heads)
    finally:
        conn.close()



# ---------------------------------------------------------------- 与 m1 后端的对接点（2026-12-07 接力补齐）


def _fake_reconcile(calls):
    def fake(dirs, hot=(), *, index_roots=None, max_entries=0,
             baseline_max_records=0, full_dir_max=0):
        calls.append({"dirs": tuple(dirs), "hot": tuple(hot), "index_roots": index_roots,
                      "max_entries": max_entries, "baseline": baseline_max_records,
                      "full_dir_max": full_dir_max})
        return {"added": 0, "dirs": len(tuple(dirs)), "entries": 0,
                "overflowed": False, "hot_folded": [], "unchanged": True}
    return fake


def test_reconcile_sync_delegates_to_inventory_overlay_when_available(monkeypatch):
    from pptx_finder import inventory_overlay
    from pptx_finder.ui.main_window import MainWindow

    calls = []
    monkeypatch.setattr(inventory_overlay, "reconcile_overlay", _fake_reconcile(calls),
                        raising=False)
    out = MainWindow._reconcile_inventory_dirs_sync(("D:/a",), (), index_roots=("D:/",))
    assert out["unchanged"] is True
    assert calls == [{"dirs": ("D:/a",), "hot": (), "index_roots": ("D:/",),
                      "max_entries": MainWindow._OVERLAY_MAX_ENTRIES,
                      "baseline": MainWindow._OVERLAY_BASELINE_MAX_RECORDS,
                      "full_dir_max": MainWindow._OVERLAY_FULL_DIR_MAX}]


def test_production_reconcile_passes_index_roots(qtbot, tmp_path, monkeypatch):
    from pptx_finder import inventory_overlay

    calls = []
    monkeypatch.setattr(inventory_overlay, "reconcile_overlay", _fake_reconcile(calls),
                        raising=False)
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    try:
        _queue_dirty(win, tmp_path)
        win._run_inventory_reconcile()
        assert win._inventory_reconcile_inflight
        qtbot.waitUntil(lambda: not win._inventory_reconcile_inflight, timeout=5000)
        assert len(calls) == 1
        assert calls[0]["index_roots"] == tuple(win._index_roots)
        assert len(calls[0]["dirs"]) == 1
    finally:
        conn.close()


def test_overlay_purge_is_serialized_with_reconcile_and_retries_once(qtbot, tmp_path, monkeypatch):
    from pptx_finder import inventory_overlay
    from pptx_finder.ui import main_window as mw

    calls = []
    monkeypatch.setattr(inventory_overlay, "reconcile_overlay", _fake_reconcile(calls),
                        raising=False)
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    later = []
    monkeypatch.setattr(mw.QTimer, "singleShot",
                        staticmethod(lambda ms, fn: later.append((ms, fn))))
    try:
        assert win._overlay_purge_supported()
        win._inventory_reconcile_inflight = True        # 常规对账在途
        win._run_overlay_purge()
        assert calls == [] and len(later) == 1           # 不并发，顺延一次
        win._run_overlay_purge()
        assert len(later) == 1                           # 只顺延一次
        win._inventory_reconcile_inflight = False
        win._run_overlay_purge()
        assert win._inventory_reconcile_inflight         # 占住同一在途标记
        _queue_dirty(win, tmp_path)
        win._run_inventory_reconcile()                   # 常规对账此时让开
        assert win._dirty_inventory_dirs
        qtbot.waitUntil(lambda: not win._inventory_reconcile_inflight, timeout=5000)
        assert calls == [{"dirs": (), "hot": (), "index_roots": tuple(win._index_roots),
                          "max_entries": win._OVERLAY_MAX_ENTRIES,
                          "baseline": win._OVERLAY_BASELINE_MAX_RECORDS,
                          "full_dir_max": win._OVERLAY_FULL_DIR_MAX}]
    finally:
        conn.close()


def test_hot_restore_passes_index_roots_and_rewrites_when_cleaned(qtbot, tmp_path, monkeypatch):
    from pptx_finder.ui import theme
    from pptx_finder.ui.main_window import MainWindow

    seen = []

    def restore(self, *, index_roots=None):
        seen.append(list(index_roots or ()))
        self.needs_disk_cleanup = True
        return 0

    monkeypatch.setattr(theme, "apply_to_app", lambda *a, **k: None)
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "appdata"))
    monkeypatch.setattr(hot_names.HotNames, "restore_from_disk", restore)
    conn = db.connect(tmp_path / "ui.db")
    db.init_db(conn)
    win = MainWindow(conn=conn, do_index=False, roots=[str(tmp_path)], index_all_files_enabled=True)
    qtbot.addWidget(win)
    try:
        assert seen == [list(win._index_roots)]
        assert win._hot_write_timer.isActive()
    finally:
        win.close()
        conn.close()


def test_hot_restore_falls_back_to_old_signature(qtbot, tmp_path, monkeypatch):
    from pptx_finder.ui import theme
    from pptx_finder.ui.main_window import MainWindow

    seen = []
    monkeypatch.setattr(theme, "apply_to_app", lambda *a, **k: None)
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "appdata"))
    monkeypatch.setattr(hot_names.HotNames, "restore_from_disk",
                        lambda self: seen.append("old") or 0)
    conn = db.connect(tmp_path / "ui.db")
    db.init_db(conn)
    win = MainWindow(conn=conn, do_index=False, roots=[str(tmp_path)], index_all_files_enabled=True)
    qtbot.addWidget(win)
    try:
        assert seen == ["old"]
        assert not win._hot_write_timer.isActive()
    finally:
        win.close()
        conn.close()


def test_journal_gap_in_cooldown_marks_overflow_for_later_full_scan(qtbot, tmp_path, monkeypatch):
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    scans = []
    monkeypatch.setattr(win, "_schedule_known_index_reconcile", lambda token: None)
    monkeypatch.setattr(win, "_schedule_full_coverage_scan", lambda roots, why: scans.append(why))
    try:
        win._startup_index_check_decision = "reconcile_known"
        win._last_full_scan_wall = time.time()           # 刚全扫过：冷却期内
        win._inventory_dirs_overflowed = False
        win.on_journal_gap("D:\\", "journal_wrapped")
        assert scans == [] and win._inventory_dirs_overflowed
        win._last_full_scan_wall = time.time() - win._OVERFLOW_RESCAN_MIN_SEC - 1
        win._run_inventory_reconcile()                   # 冷却期满：补跑全量校准
        assert scans == ["inventory_live_overflow"]
        assert not win._inventory_dirs_overflowed
    finally:
        conn.close()


def test_runtime_names_pending_is_deduped_and_bounded(monkeypatch):
    from pptx_finder import app as app_mod

    gaps, batches = [], []

    class _Bridge:
        def emit_names_changed(self, batch):
            batches.append(list(batch))

        def emit_journal_gap(self, root, reason):
            gaps.append(reason)

    class _Win:
        def set_version_manager(self, _m):
            pass

    class _Manager:
        def stop(self):
            pass

    runtime = app_mod._FeatureRuntime(_Win(), _Manager(), _Bridge())
    monkeypatch.setattr(runtime, "_NAMES_PENDING_MAX", 3)
    runtime._names_thread = object()            # 不起批量线程，手动 flush
    a1, a2 = "C:\\Dir\\A.txt", "c:\\dir\\a.TXT"
    b1, b2 = "C:\\Dir\\B.txt", "C:\\DIR\\b.txt"
    c1 = "C:\\Dir\\C.txt"
    runtime._on_name_changed(a1)
    runtime._on_name_changed(a2)                # 同一文件：只保留最新写法
    runtime._on_name_changed(b1)
    runtime._on_name_changed(c1)
    runtime._on_name_changed("C:\\Dir\\D.txt")  # 超限：丢弃并报一次断档
    runtime._on_name_changed("C:\\Dir\\E.txt")
    runtime._on_name_changed(b2)                # 已在批里：仍可更新
    assert gaps == ["names_pending_overflow"]
    runtime._flush_names()
    assert batches == [[a2, b2, c1]]
    runtime._on_name_changed("C:\\Dir\\F.txt")
    runtime._flush_names()
    assert batches[-1] == ["C:\\Dir\\F.txt"] and gaps == ["names_pending_overflow"]
    runtime._names_thread = None


def test_exit_standby_warms_name_store_only_when_index_all_files(qtbot, tmp_path, monkeypatch):
    win, conn = _window(qtbot, tmp_path, monkeypatch)

    class _Warm(_FakeWorker):
        warmed = 0

        def warmup_name_store(self):
            self.warmed += 1

    fake = _Warm()
    win._search_worker = fake
    try:
        win._exit_tray_standby()
        assert fake.warmed == 0                           # 没进过待机：不是真唤起
        win.show()
        qtbot.waitExposed(win)
        win.hide()
        win.show()
        qtbot.waitExposed(win)
        assert fake.warmed == 1
        win._index_all_files_enabled = False
        win.hide()
        win.show()
        qtbot.waitExposed(win)
        assert fake.warmed == 1
    finally:
        win._search_worker = None
        conn.close()


def test_search_worker_warmup_opens_store_and_yields_to_queries(qtbot, tmp_path, monkeypatch):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "data"))
    conn = db.connect(tmp_path / "ui.db")
    db.init_db(conn)
    conn.close()
    worker = sw_mod.SearchWorker(str(tmp_path / "ui.db"))
    worker.start()
    try:
        worker.warmup_name_store()                        # 无索引文件：静默无操作
        qtbot.waitUntil(lambda: not worker._warmup_names, timeout=3000)
        qtbot.wait(100)
        assert worker._warmup_count == 0 and worker._name_store_obj is None
        for kind, name in ((namestore.MAIN, "预热主层.txt"), (namestore.OVERLAY, "预热增量.txt")):
            f = tmp_path / name
            f.write_text("x", encoding="utf-8")
            b = namestore.NameStoreBuilder()
            b.add(str(f), 1, f.stat().st_mtime)
            b.write(kind=kind)
            b.close()
        worker.warmup_name_store()
        qtbot.waitUntil(lambda: worker._warmup_count == 1, timeout=3000)
        assert worker._name_store_obj and len(worker._name_store_obj) == 2
        assert _wait_result(qtbot, worker, 1, "预热增量")["results"]
    finally:
        worker.stop()
        worker.wait(3000)
