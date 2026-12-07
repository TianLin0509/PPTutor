"""R4（2026-12-07）托盘生命周期与有界队列。

钉住：
  · 托盘待机时任何后台刷新都不重搜、不刷概览、不查库刷状态栏，瘦身放掉的名称索引映射
    在整个隐藏期间保持关闭；唤起瞬间自动补刷一次并能搜到隐藏期间新建的文件；
  · 从未显示过（没进过托盘）的无界面窗口保持原有被动刷新行为；
  · LiveIndexer 待解析队列有上限，溢出同一波只回调一次，回调经信号切回主线程；
  · 断档风暴下已知文件对账严格「最多 1 在途 + 1 尾随」，自动全扫倒计时不被反复推迟；
  · 自动全扫失败按 5/10/20/40/60 分钟指数退避，手动重扫不受限并清零；
  · 原生线程命名与按需内存诊断。
"""
from __future__ import annotations

import os
import threading
import time
from pathlib import Path

from PySide6.QtCore import QObject, Signal

from pptx_finder import db, namestore, thread_diag
from pptx_finder.ui import main_window as main_window_mod
from pptx_finder.ui import search_worker as sw_mod
from pptx_finder.ui.live_indexer import LiveIndexer
from pptx_finder.ui.main_window import ALL_FILES_SCOPE_LABEL, MainWindow


def _window(qtbot, tmp_path, monkeypatch):
    from pptx_finder.ui import theme

    monkeypatch.setattr(theme, "apply_to_app", lambda *a, **k: None)
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "appdata"))
    conn = db.connect(tmp_path / "ui.db")
    db.init_db(conn)
    win = MainWindow(conn=conn, do_index=False, index_all_files_enabled=True)
    qtbot.addWidget(win)
    return win, conn


def _attach_counting_worker(win, db_path: Path):
    worker = sw_mod.SearchWorker(str(db_path), win)
    calls = []
    original = worker.request

    def counting_request(*args, **kwargs):
        calls.append(args[1] if len(args) > 1 else kwargs.get("query"))
        return original(*args, **kwargs)

    worker.request = counting_request
    worker.searched.connect(win._on_search_done)
    worker.start()
    win._search_worker = worker
    return worker, calls


def _stop_worker(win, worker):
    win._search_worker = None
    worker.stop()
    worker.wait(3000)


def _result_paths(win) -> set[str]:
    return {os.path.normcase(r.path) for r in (win._results_raw or [])}


# ---------------------------------------------------------------- 1. 托盘待机零重搜


def test_tray_hidden_blocks_passive_research_and_keeps_name_store_closed(
        qtbot, tmp_path, monkeypatch):
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    files_dir = tmp_path / "docs"
    files_dir.mkdir()
    old = files_dir / "AI 旧方案.txt"
    old.write_text("x", encoding="utf-8")
    builder = namestore.NameStoreBuilder()
    builder.add(str(old), 1, old.stat().st_mtime)
    builder.write(kind=namestore.MAIN)
    builder.close()
    worker, calls = _attach_counting_worker(win, tmp_path / "ui.db")
    try:
        win.type_filter.setCurrentText(ALL_FILES_SCOPE_LABEL)
        assert win._all_files_scope()
        win.show()
        qtbot.waitExposed(win)
        win.search_box.setText("AI")
        win._do_search()
        qtbot.waitUntil(lambda: os.path.normcase(str(old)) in _result_paths(win), timeout=5000)
        assert worker._name_store_obj

        win.hide()
        assert win._tray_standby
        win._slim_hidden_memory()
        qtbot.waitUntil(lambda: worker._name_store_obj is None, timeout=3000)
        calls.clear()

        # 隐藏期间：新文件 + 热层落盘 + 增量层对账 + LiveIndexer 完成 + 状态刷新，全来一遍
        new = files_dir / "AI 隐藏期间新建.txt"
        new.write_text("x", encoding="utf-8")
        win.note_names_changed([str(new)])
        win._hot_write_timer.stop()
        win._write_hot_layer()
        qtbot.waitUntil(lambda: not win._hot_write_inflight, timeout=5000)
        win._on_inventory_reconciled({"added": 1, "dirs": 1, "entries": 1})
        win._on_live_indexed(str(new))
        win._after_name_index_update()
        win._do_live_refresh()
        win._refresh_search_passive()
        win._refresh_status()
        qtbot.wait(400)

        assert calls == []                              # 隐藏期间零次搜索请求
        assert worker._name_store_obj is None           # 名称索引映射始终没被重新打开
        assert not win._live_refresh.isActive()
        assert not win._live_status_refresh.isActive()
        assert win._search_stale and win._status_stale

        win.show()
        qtbot.waitExposed(win)
        assert not win._tray_standby
        assert calls == ["AI"]                          # 唤起瞬间自动补刷一次
        assert not win._search_stale and not win._status_stale
        qtbot.waitUntil(lambda: os.path.normcase(str(new)) in _result_paths(win), timeout=5000)
    finally:
        _stop_worker(win, worker)
        win._hot_write_timer.stop()
        conn.close()


def test_enter_standby_stops_pending_live_timers_and_marks_stale(qtbot, tmp_path, monkeypatch):
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    try:
        win.show()
        qtbot.waitExposed(win)
        win._switch_page("search")
        win.search_box.blockSignals(True)
        win.search_box.setText("AI")
        win.search_box.blockSignals(False)
        win._after_live_index()
        assert win._live_refresh.isActive() and win._live_status_refresh.isActive()
        win.hide()
        assert win._tray_standby
        assert not win._live_refresh.isActive()
        assert not win._live_status_refresh.isActive()
        assert win._search_stale and win._status_stale
        assert win._live_refresh_pending is False
    finally:
        conn.close()


def test_dashboard_refresh_is_deferred_while_hidden_and_replayed_on_wake(
        qtbot, tmp_path, monkeypatch):
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    recent_calls = []
    try:
        win.show()
        qtbot.waitExposed(win)
        win._show_recent()
        assert win._showing_recent
        win.hide()
        monkeypatch.setattr(win, "_show_recent",
                            lambda **kw: recent_calls.append(kw))
        win._after_live_index()
        win._do_live_refresh()
        assert recent_calls == []
        assert win._dashboard_stale
        win.show()
        qtbot.waitExposed(win)
        if win._current_page_key() in ("", "dashboard"):
            assert recent_calls and recent_calls[-1].get("dashboard_force_refresh")
            assert not win._dashboard_stale
    finally:
        conn.close()


def test_never_shown_window_keeps_original_passive_behavior(qtbot, tmp_path, monkeypatch):
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    requested = []
    try:
        assert win._tray_standby is False
        win._switch_page("search")
        win.search_box.blockSignals(True)
        win.search_box.setText("AI")
        win.search_box.blockSignals(False)
        win._after_live_index()
        assert win._live_refresh.isActive()
        assert win._live_status_refresh.isActive()
        win._live_refresh.stop()
        win._live_status_refresh.stop()
        monkeypatch.setattr(win, "_run_passive_search", lambda: requested.append(1))
        win._refresh_search_passive()
        assert requested == [1]
        assert win._status_stale is False
    finally:
        conn.close()


# ---------------------------------------------------------------- 2. LiveIndexer 有界队列


def test_live_indexer_caps_queue_and_fires_overflow_once_per_wave(tmp_path):
    fired = []
    live = LiveIndexer(str(tmp_path / "x.db"), max_pending=8,
                       on_overflow=lambda: fired.append(threading.current_thread().name))
    for i in range(20):
        live.submit(f"C:/nope/{i}.pptx")
    assert live.pending_count() == 8
    assert len(fired) == 1
    live.submit("C:/nope/3.pptx")              # 已排队的去重，不算溢出
    assert live.overflow_stats()["dropped"] == 12
    # 消费线程消化到一半以下才重置门闩
    for _ in range(4):
        item = live._q.get_nowait()
        with live._lock:
            live._queued.discard(item)
            if live._overflow_latched and len(live._queued) <= live._max_pending // 2:
                live._overflow_latched = False
    assert live.overflow_stats()["latched"] is False
    for i in range(100, 120):
        live.submit(f"C:/nope/{i}.pptx")
    assert len(fired) == 2
    assert live.pending_count() == 8


def test_live_indexer_consumer_drains_and_resets_overflow_latch(qtbot, tmp_path):
    conn = db.connect(tmp_path / "live.db")
    db.init_db(conn)
    conn.close()
    fired = []
    live = LiveIndexer(str(tmp_path / "live.db"), max_pending=16, on_overflow=lambda: fired.append(1))
    for i in range(40):
        live.submit(str(tmp_path / f"missing-{i}.pptx"))
    assert len(fired) == 1
    live.start()
    try:
        qtbot.waitUntil(lambda: live.pending_count() == 0, timeout=10000)
        assert live.overflow_stats()["latched"] is False
        for i in range(40):
            live.submit(str(tmp_path / f"again-{i}.pptx"))
        assert len(fired) == 2
    finally:
        live.stop()
        live.wait(3000)


def test_live_indexer_default_cap_is_thread_safe_under_concurrent_submit(tmp_path):
    fired = []
    live = LiveIndexer(str(tmp_path / "x.db"), on_overflow=lambda: fired.append(1))
    assert live._max_pending == 4096

    def burst(k):
        for i in range(2000):
            live.submit(f"C:/burst/{k}/{i}.pptx")

    threads = [threading.Thread(target=burst, args=(k,)) for k in range(8)]
    for t in threads:
        t.start()
    for t in threads:
        t.join()
    assert live.pending_count() == 4096
    assert live._q.qsize() == 4096
    assert fired == [1]


def test_overflow_signal_from_worker_thread_runs_reconcile_on_main_thread(
        qtbot, tmp_path, monkeypatch):
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    seen = []
    try:
        monkeypatch.setattr(win, "_schedule_known_index_reconcile",
                            lambda token: seen.append(threading.current_thread()))
        t = threading.Thread(target=win._live_overflow_signal.emit)
        t.start()
        t.join()
        qtbot.waitUntil(lambda: bool(seen), timeout=3000)
        assert seen == [threading.main_thread()]
    finally:
        conn.close()


def test_live_indexer_overflow_recovers_brand_new_directory_on_drain(
        qtbot, tmp_path, monkeypatch):
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    burst_dir = tmp_path / "brand_new_burst"
    burst_dir.mkdir()
    files = []
    for i in range(25):
        p = burst_dir / f"deck-{i:02d}.txt"
        p.write_text(f"unique-overflow-token-{i:02d}", encoding="utf-8")
        files.append(p)
    live = LiveIndexer(
        str(tmp_path / "ui.db"),
        win,
        allowed_exts_provider=lambda: (".txt",),
        index_all_files_provider=lambda: True,
        max_pending=6,
        on_overflow=win._live_overflow_signal.emit,
        on_overflow_drained=win._live_overflow_signal.emit,
    )
    win._live = live
    monkeypatch.setattr(win, "_enabled_index_exts", lambda: (".txt",))
    for p in files:
        live.submit(str(p))
    assert live.pending_count() == 6
    assert live.overflow_stats()["dropped"] == 19
    live.start()
    try:
        qtbot.waitUntil(
            lambda: conn.execute("SELECT COUNT(*) FROM files").fetchone()[0] == 25,
            timeout=15000,
        )
    finally:
        win._live = None
        live.stop()
        live.wait(3000)
        conn.close()


# ---------------------------------------------------------------- 3. 断档单飞 + 全扫退避


def test_twelve_journal_gaps_collapse_to_one_inflight_plus_one_trailing(
        qtbot, tmp_path, monkeypatch):
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    started = []
    gate = threading.Event()

    def slow_scan(conn_path, supported_exts=None):
        started.append(time.monotonic())
        gate.wait(5)
        return {"paths": [], "pending_paths": [], "checked": 0, "remaining": 0}

    monkeypatch.setattr(main_window_mod, "_scan_known_index_changes", slow_scan)
    try:
        win._startup_index_check_decision = "use_existing"
        win._last_full_scan_wall = 0.0
        win.on_journal_gap("C:\\", "gap-0")
        assert win._coverage_scan_timer.isActive()
        first_remaining = win._coverage_scan_timer.remainingTime()
        qtbot.wait(300)
        for i in range(1, 12):
            win.on_journal_gap("C:\\", f"gap-{i}")
        # 倒计时没有被重复断档往后推
        assert win._coverage_scan_timer.remainingTime() <= first_remaining - 200
        qtbot.waitUntil(lambda: len(started) == 1, timeout=3000)
        assert win._known_reconcile_inflight and win._known_reconcile_pending
        tasks = [t for t in win._bg_tasks
                 if getattr(t, "objectName", lambda: "")() == "startup-known-file-reconcile"]
        assert len(tasks) <= 1
        gate.set()
        qtbot.waitUntil(lambda: len(started) == 2 and not win._known_reconcile_inflight,
                        timeout=5000)
        qtbot.wait(200)
        assert len(started) == 2                        # 1 在途 + 1 尾随
        assert not win._known_reconcile_pending
    finally:
        gate.set()
        win._coverage_scan_timer.stop()
        conn.close()


def test_full_scan_failures_back_off_exponentially_and_manual_rescan_is_exempt(
        qtbot, tmp_path, monkeypatch):
    created = []

    class _FakeWorker(QObject):
        progress = Signal(int, int, str)
        finished_index = Signal(dict)
        finished = Signal()

        def __init__(self, *a, **k):
            super().__init__()
            created.append(self)

        def isRunning(self):
            return False

        def start(self):
            pass

        def stop(self):
            pass

        def wait(self, _timeout=0):
            return True

        def note_user_activity(self):
            pass

    monkeypatch.setattr(main_window_mod, "IndexWorker", _FakeWorker)
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    try:
        win._startup_index_check_decision = "use_existing"
        expected = [300, 600, 1200, 2400, 3600, 3600]
        for n, sec in enumerate(expected, start=1):
            before = time.time()
            win._on_index_done({"error": "disk gone"} if n % 2 else {"cancelled": 1})
            assert win._full_scan_failures == n
            assert abs(win._full_scan_backoff_until - (before + sec)) < 5
        assert win._last_full_scan_wall == 0.0

        # 退避期内：断档与溢出对账都不自动排全扫
        win._last_full_scan_wall = 0.0
        win.on_journal_gap("C:\\", "gap")
        assert not win._coverage_scan_timer.isActive()
        assert win._inventory_dirs_overflowed
        win._run_inventory_reconcile()
        assert not win._coverage_scan_timer.isActive()
        assert win._inventory_dirs_overflowed

        # 自动全扫入口本身也走同一退避（期满后照常排）
        win._full_scan_backoff_until = time.time() - 1
        win._run_inventory_reconcile()
        assert win._coverage_scan_timer.isActive()
        win._coverage_scan_timer.stop()
        win._coverage_scan_reason = ""

        # 手动重扫：不受退避限制，并清零
        win._full_scan_failures = 3
        win._full_scan_backoff_until = time.time() + 1200
        assert win._request_full_rescan() is True
        assert created
        assert win._full_scan_failures == 0 and win._full_scan_backoff_until == 0.0

        # 成功完成清零
        win._full_scan_failures = 2
        win._full_scan_backoff_until = time.time() + 600
        win._on_index_done({"files": 1})
        assert win._full_scan_failures == 0 and win._full_scan_backoff_until == 0.0
        assert win._last_full_scan_wall > 0
    finally:
        win._coverage_scan_timer.stop()
        conn.close()


def test_automatic_coverage_scan_does_not_clear_backoff(qtbot, tmp_path, monkeypatch):
    class _FakeWorker(QObject):
        progress = Signal(int, int, str)
        finished_index = Signal(dict)
        finished = Signal()

        def __init__(self, *a, **k):
            super().__init__()

        def isRunning(self):
            return False

        def start(self):
            pass

        def stop(self):
            pass

        def wait(self, _timeout=0):
            return True

        def note_user_activity(self):
            pass

    monkeypatch.setattr(main_window_mod, "IndexWorker", _FakeWorker)
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    try:
        win._full_scan_failures = 2
        win._full_scan_backoff_until = time.time() + 600
        win._coverage_scan_reason = "journal_gap"
        win._coverage_scan_roots = None
        win._run_scheduled_coverage_scan()
        # 退避期内包括 journal_gap 在内的自动补扫统一顺延，不提前抢跑
        assert win._current_scan_automatic is False
        assert win._coverage_scan_timer.isActive() is True
        assert win._coverage_scan_reason == "journal_gap"

        # 退避窗口到期后自动补扫正常启动，且不提前清零失败计数 _full_scan_failures
        win._coverage_scan_timer.stop()
        win._full_scan_backoff_until = time.time() - 1.0
        win._run_scheduled_coverage_scan()
        assert win._current_scan_automatic is True
        assert win._full_scan_failures == 2
    finally:
        win._coverage_scan_timer.stop()
        conn.close()


# ---------------------------------------------------------------- 5. 线程命名 + 内存诊断


def test_set_current_thread_name_sets_python_and_native_names():
    out = {}

    def body():
        thread_diag.set_current_thread_name("PptDoctor-UnitProbe")
        out["py"] = threading.current_thread().name
        out["native"] = thread_diag.get_native_thread_name()

    t = threading.Thread(target=body)
    t.start()
    t.join()
    assert out["py"] == "PptDoctor-UnitProbe"
    if os.name == "nt":
        assert out["native"] == "PptDoctor-UnitProbe"


def test_search_worker_thread_carries_native_name(qtbot, tmp_path, monkeypatch):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "data"))
    conn = db.connect(tmp_path / "ui.db")
    db.init_db(conn)
    conn.close()
    worker = sw_mod.SearchWorker(str(tmp_path / "ui.db"))
    worker.start()
    try:
        qtbot.waitUntil(lambda: any(t.name == "PptDoctor-SearchWorker"
                                    for t in threading.enumerate()), timeout=3000)
    finally:
        worker.stop()
        worker.wait(3000)


def test_collect_memory_diagnostics_reads_private_bytes_and_stays_small(monkeypatch):
    data = thread_diag.collect_memory_diagnostics()
    assert data["threads"] >= 1
    assert len(data["gc_count"]) == 3
    assert 0 < len(data["top_objects"]) <= 8
    if os.name == "nt":
        assert data["private_bytes_mb"] > 0
        assert data["working_set_mb"] > 0
        assert data["peak_working_set_mb"] >= data["working_set_mb"]
    text = thread_diag.format_memory_diagnostics(data)
    assert text.startswith("memory: ")
    assert "tracemalloc_top" not in text            # 默认不开
    assert len(text.encode("utf-8")) < 12 * 1024


def test_tracemalloc_only_when_env_enabled(monkeypatch):
    import tracemalloc

    monkeypatch.delenv(thread_diag.TRACEMALLOC_ENV, raising=False)
    assert thread_diag.maybe_start_tracemalloc() is False
    was_tracing = tracemalloc.is_tracing()
    monkeypatch.setenv(thread_diag.TRACEMALLOC_ENV, "1")
    try:
        assert thread_diag.maybe_start_tracemalloc() is True
        junk = [bytearray(1024) for _ in range(200)]
        text = thread_diag.format_memory_diagnostics()
        assert "tracemalloc_top" in text
        assert len(text.encode("utf-8")) < 12 * 1024
        del junk
    finally:
        if not was_tracing:
            tracemalloc.stop()


def test_overlay_baseline_cap_matches_backend_default():
    # 显式传参不得覆盖后端按目录编号快速过滤后的新默认上限
    assert MainWindow._OVERLAY_BASELINE_MAX_RECORDS == 15_000_000


def test_live_indexer_overflow_deletes_missing_indexed_file_and_seeds_empty_queue(
        qtbot, tmp_path, monkeypatch):
    from pptx_finder import indexer

    win, conn = _window(qtbot, tmp_path, monkeypatch)
    monkeypatch.setattr(win, "_enabled_index_exts", lambda: (".txt",))
    burst_dir = tmp_path / "overflow_del"
    burst_dir.mkdir()
    doomed = burst_dir / "doomedunique.txt"
    doomed.write_text("doomeduniqueward", encoding="utf-8")
    assert indexer.index_single(conn, str(doomed), supported_exts=(".txt",), index_all_files=True)
    assert conn.execute(
        "SELECT COUNT(*) FROM file_names_fts WHERE file_names_fts MATCH 'doomedunique'"
    ).fetchone()[0] == 1

    live = LiveIndexer(
        str(tmp_path / "ui.db"),
        win,
        allowed_exts_provider=lambda: (".txt",),
        index_all_files_provider=lambda: True,
        max_pending=4,
        on_overflow=win._live_overflow_signal.emit,
        on_overflow_drained=win._live_overflow_signal.emit,
    )
    win._live = live
    # Fill queue to capacity (4), then delete doomedunique.txt and submit delete while full!
    for i in range(4):
        p = burst_dir / f"keep-{i}.txt"
        p.write_text(f"keepword{i}", encoding="utf-8")
        live.submit(str(p))
    doomed.unlink()
    live.submit(str(doomed))  # dropped at cap=4!
    assert live.overflow_stats()["dropped"] == 1
    live.start()
    try:
        qtbot.waitUntil(
            lambda: (
                conn.execute("SELECT COUNT(*) FROM files").fetchone()[0] == 4
                and conn.execute(
                    "SELECT COUNT(*) FROM file_names_fts WHERE file_names_fts MATCH 'doomedunique'"
                ).fetchone()[0] == 0
            ),
            timeout=15000,
        )
        # Queue is now empty (pending == 0): seeding an overflow dir must wake reconcile immediately.
        late = burst_dir / "lateseededdoc.txt"
        late.write_text("lateseededword", encoding="utf-8")
        qtbot.waitUntil(lambda: live.pending_count() == 0, timeout=5000)
        live.seed_overflow_dirs((str(burst_dir),))
        qtbot.waitUntil(
            lambda: conn.execute(
                "SELECT COUNT(*) FROM file_names_fts WHERE file_names_fts MATCH 'lateseededdoc'"
            ).fetchone()[0] == 1,
            timeout=15000,
        )
    finally:
        win._live = None
        live.stop()
        live.wait(3000)
        conn.close()


def test_standby_defers_index_done_and_preserves_dashboard_stale_across_other_pages(
        qtbot, tmp_path, monkeypatch):
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    status_calls = []
    recent_calls = []
    try:
        win.show()
        qtbot.waitExposed(win)
        win._switch_page("health")
        win.hide()
        assert win._tray_standby
        monkeypatch.setattr(win, "_refresh_status", lambda *a, **k: status_calls.append((a, k)))
        monkeypatch.setattr(win, "_show_recent", lambda **k: recent_calls.append(k))

        # Automatic coverage scan failing must re-arm _inventory_dirs_overflowed for post-backoff retry.
        win._current_scan_automatic = True
        win._inventory_dirs_overflowed = False
        win._on_index_done({"error": "transient io"})
        assert win._inventory_dirs_overflowed is True

        # Standby index completion must not query DB while hidden.
        win._current_scan_automatic = False
        win._on_index_done({"files": 5})
        assert status_calls == []
        assert recent_calls == []
        assert win._status_stale and win._dashboard_stale

        # Waking onto "health" page refreshes status once, preserves _dashboard_stale until switching to dashboard.
        win.show()
        qtbot.waitExposed(win)
        assert len(status_calls) == 1
        assert win._dashboard_stale is True
        win._switch_page("dashboard")
        assert win._dashboard_stale is False
        assert recent_calls and recent_calls[-1].get("dashboard_force_refresh") is True
    finally:
        win._coverage_scan_timer.stop()
        conn.close()


def test_live_overflow_reconcile_recovers_from_transient_sqlite_busy_and_skips_excluded_build_dir(
        qtbot, tmp_path, monkeypatch):
    import sqlite3
    from pptx_finder import indexer

    win, conn = _window(qtbot, tmp_path, monkeypatch)
    monkeypatch.setattr(win, "_enabled_index_exts", lambda: (".txt",))

    # aaa_proj/build has 4,200 excluded build outputs sorting BEFORE zzz_docs/real.txt
    proj = tmp_path / "aaa_proj"
    build = proj / "build"
    build.mkdir(parents=True)
    (proj / "package.json").write_text("{}", encoding="utf-8")
    for i in range(4200):
        (build / f"gen-{i:04d}.txt").write_text("noise", encoding="utf-8")

    docs = tmp_path / "zzz_docs"
    docs.mkdir()
    doomed = docs / "doomedbusy.txt"
    doomed.write_text("doomedbusy", encoding="utf-8")
    assert indexer.index_single(conn, str(doomed), supported_exts=(".txt",), index_all_files=True)

    real_new = docs / "realvaliddeck.txt"
    real_new.write_text("realvaliddeck", encoding="utf-8")

    real_scan = main_window_mod._scan_known_index_changes
    attempts = {"n": 0}

    def flaky_scan(*args, **kwargs):
        attempts["n"] += 1
        if attempts["n"] <= 2:
            raise sqlite3.OperationalError("database is locked")
        return real_scan(*args, **kwargs)

    monkeypatch.setattr(main_window_mod, "_scan_known_index_changes", flaky_scan)

    live = LiveIndexer(
        str(tmp_path / "ui.db"),
        win,
        allowed_exts_provider=lambda: (".txt",),
        index_all_files_provider=lambda: True,
        max_pending=2,
        on_overflow=win._live_overflow_signal.emit,
        on_overflow_drained=win._live_overflow_signal.emit,
    )
    win._live = live
    for i in range(2):
        p = docs / f"fill-{i}.txt"
        p.write_text("fill", encoding="utf-8")
        live.submit(str(p))
    # While full at cap=2, drop events from excluded build dir, deleted file, and valid new file!
    live.submit(str(build / "gen-0001.txt"))
    doomed.unlink()
    live.submit(str(doomed))
    live.submit(str(real_new))
    live.start()
    try:
        qtbot.waitUntil(
            lambda: (
                attempts["n"] >= 3
                and conn.execute(
                    "SELECT COUNT(*) FROM file_names_fts WHERE file_names_fts MATCH 'doomedbusy'"
                ).fetchone()[0] == 0
                and conn.execute(
                    "SELECT COUNT(*) FROM file_names_fts WHERE file_names_fts MATCH 'realvaliddeck'"
                ).fetchone()[0] == 1
            ),
            timeout=15000,
        )
    finally:
        win._live = None
        live.stop()
        live.wait(3000)
        conn.close()


def test_live_overflow_survives_consumer_sqlite_busy_and_above_half_refill_race(
        qtbot, tmp_path, monkeypatch):
    import sqlite3
    from pptx_finder import indexer

    win, conn = _window(qtbot, tmp_path, monkeypatch)
    monkeypatch.setattr(win, "_enabled_index_exts", lambda: (".txt",))
    docs = tmp_path / "docs"
    docs.mkdir()
    extra = tmp_path / "extra_new"
    extra.mkdir()

    doomed = docs / "doomedconsumerbusy.txt"
    doomed.write_text("doomedconsumerbusy", encoding="utf-8")
    assert indexer.index_single(conn, str(doomed), supported_exts=(".txt",), index_all_files=True)

    dropped_new = extra / "droppednewafterrefill.txt"
    dropped_new.write_text("droppednewafterrefill", encoding="utf-8")

    live = LiveIndexer(
        str(tmp_path / "ui.db"),
        win,
        allowed_exts_provider=lambda: (".txt",),
        index_all_files_provider=lambda: True,
        max_pending=6,
        on_overflow=win._live_overflow_signal.emit,
        on_overflow_drained=win._live_overflow_signal.emit,
    )
    win._live = live

    real_index_single = indexer.index_single
    del_busy = {"n": 0}
    gate = threading.Event()

    def gated_flaky_index_single(c, path, *a, **kw):
        if "refill-" in str(path):
            gate.wait(0.35)
        if os.path.normcase(str(path)) == os.path.normcase(str(doomed)) and del_busy["n"] < 2:
            del_busy["n"] += 1
            raise sqlite3.OperationalError("database is locked")
        return real_index_single(c, path, *a, **kw)

    monkeypatch.setattr(indexer, "index_single", gated_flaky_index_single)

    real_scan = main_window_mod._scan_known_index_changes
    scan_busy = {"n": 0}

    def flaky_scan(*a, **kw):
        scan_busy["n"] += 1
        if scan_busy["n"] == 1:
            for k in range(5):
                rf = docs / f"refill-{k}.txt"
                rf.write_text("rf", encoding="utf-8")
                live.submit(str(rf))
            raise sqlite3.OperationalError("database is locked")
        return real_scan(*a, **kw)

    monkeypatch.setattr(main_window_mod, "_scan_known_index_changes", flaky_scan)

    for i in range(6):
        p = docs / f"initial-{i}.txt"
        p.write_text("init", encoding="utf-8")
        live.submit(str(p))
    doomed.unlink()
    live.submit(str(doomed))       # dropped at cap=6
    live.submit(str(dropped_new))  # dropped at cap=6
    live.start()
    try:
        qtbot.waitUntil(
            lambda: (
                del_busy["n"] == 2
                and conn.execute(
                    "SELECT COUNT(*) FROM file_names_fts WHERE file_names_fts MATCH 'doomedconsumerbusy'"
                ).fetchone()[0] == 0
                and conn.execute(
                    "SELECT COUNT(*) FROM file_names_fts WHERE file_names_fts MATCH 'droppednewafterrefill'"
                ).fetchone()[0] == 1
            ),
            timeout=20000,
        )
    finally:
        gate.set()
        win._live = None
        live.stop()
        live.wait(3000)
        conn.close()


def test_live_half_water_busy_requeue_preserves_drain_wakeup(qtbot, tmp_path, monkeypatch):
    from PySide6.QtWidgets import QApplication
    from pptx_finder import indexer

    win, conn = _window(qtbot, tmp_path, monkeypatch)
    monkeypatch.setattr(win, "_enabled_index_exts", lambda: (".txt",))
    docs = tmp_path / "half_water_docs"
    xdir = tmp_path / "half_water_overflow"
    docs.mkdir()
    xdir.mkdir()
    doomed = xdir / "halfwaterdoomed.txt"
    doomed.write_text("halfwaterdoomed", encoding="utf-8")
    assert indexer.index_single(conn, str(doomed), supported_exts=(".txt",), index_all_files=True)
    doomed.unlink()

    live = LiveIndexer(
        str(tmp_path / "ui.db"),
        win,
        allowed_exts_provider=lambda: (".txt",),
        index_all_files_provider=lambda: True,
        max_pending=6,
        on_overflow=win._live_overflow_signal.emit,
        on_overflow_drained=win._live_overflow_signal.emit,
    )
    win._live = live

    real_index_single = indexer.index_single
    popped = {"n": 0, "busy_fired": False}

    def half_water_busy_index_single(c, path, *a, **kw):
        popped["n"] += 1
        # 第 3 个出队项正好把 6 项队列拉到半水位 3：在此处注入 1 次 SQLITE_BUSY 回队
        if popped["n"] == 3 and not popped["busy_fired"]:
            popped["busy_fired"] = True
            raise sqlite3.OperationalError("database is locked")
        return real_index_single(c, path, *a, **kw)

    monkeypatch.setattr(indexer, "index_single", half_water_busy_index_single)

    for i in range(6):
        p = docs / f"hw-{i}.txt"
        p.write_text("hw", encoding="utf-8")
        live.submit(str(p))
    dropped_new = xdir / "halfwaterdroppednew.txt"
    dropped_new.write_text("halfwaterdroppednew", encoding="utf-8")
    live.submit(str(dropped_new))  # dropped at cap=6 -> triggers initial _on_live_overflow while pending=6>3
    # Let initial _on_live_overflow + non-drain reconcile finish while queue is still 6 > 3,
    # leaving latched=False, armed=True, and extra_dirs={xdir} waiting strictly on _drain_armed!
    QApplication.processEvents()
    qtbot.waitUntil(lambda: not getattr(win, "_known_reconcile_inflight", False), timeout=5000)
    live._overflow_latched = False
    assert live.overflow_stats()["armed"] is True
    assert bool(win._live_overflow_extra_dirs) is True
    live.start()
    try:
        qtbot.waitUntil(
            lambda: (
                popped["busy_fired"] is True
                and conn.execute(
                    "SELECT COUNT(*) FROM file_names_fts WHERE file_names_fts MATCH 'halfwaterdroppednew'"
                ).fetchone()[0] == 1
                and conn.execute(
                    "SELECT COUNT(*) FROM file_names_fts WHERE file_names_fts MATCH 'halfwaterdoomed'"
                ).fetchone()[0] == 0
                and not win._live_overflow_extra_dirs
                and not win._live_overflow_check_missing
            ),
            timeout=15000,
        )
    finally:
        win._live = None
        live.stop()
        live.wait(3000)
        conn.close()


def test_live_overflow_exceeding_dir_cap_recovers_docs_when_index_all_files_disabled(
    qtbot, tmp_path, monkeypatch
):
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    win._index_all_files_enabled = False
    win._inventory_reconcile_timer.stop()
    monkeypatch.setattr(win, "_enabled_index_exts", lambda: (".ppt",))

    q_dir = tmp_path / "q_seed"
    cap_root = tmp_path / "capped_burst"
    q_dir.mkdir()
    cap_root.mkdir()

    live = LiveIndexer(
        str(tmp_path / "ui.db"),
        win,
        allowed_exts_provider=lambda: (".ppt",),
        index_all_files_provider=lambda: False,
        max_pending=4,
        max_overflow_dirs=2,
        on_overflow=win._live_overflow_signal.emit,
        on_overflow_drained=win._live_overflow_signal.emit,
    )
    win._live = live
    for i in range(4):
        f = q_dir / f"seed-{i}.ppt"
        f.write_bytes(b"ppt")
        live.submit(str(f))

    # 超出 max_overflow_dirs=2：提交 5 个不同新目录，第 1 个（槽内）与第 5 个（封顶外）各有真实 .ppt
    first_ppt = cap_root / "d0" / "uncappedfirstppt.ppt"
    last_ppt = cap_root / "d4" / "cappedfifthppt.ppt"
    for idx in range(5):
        sub = cap_root / f"d{idx}"
        sub.mkdir()
        if idx == 0:
            first_ppt.write_bytes(b"ppt")
            live.submit(str(first_ppt))
        elif idx == 4:
            last_ppt.write_bytes(b"ppt")
            live.submit(str(last_ppt))
        else:
            live.submit(str(sub / f"phantom-{idx}.ppt"))

    live.start()
    try:
        qtbot.waitUntil(
            lambda: (
                conn.execute(
                    "SELECT COUNT(*) FROM file_names_fts WHERE file_names_fts MATCH 'uncappedfirstppt'"
                ).fetchone()[0] == 1
                and conn.execute(
                    "SELECT COUNT(*) FROM file_names_fts WHERE file_names_fts MATCH 'cappedfifthppt'"
                ).fetchone()[0] == 1
            ),
            timeout=15000,
        )
    finally:
        win._live = None
        live.stop()
        live.wait(3000)
        conn.close()


def test_capped_overflow_respects_custom_index_roots_and_preserves_roots_on_truncated_backoff(
    qtbot, tmp_path, monkeypatch
):
    from pptx_finder.ui import main_window as main_window_mod

    root_a = tmp_path / "SelectedA"
    root_b = tmp_path / "SelectedB"
    outside = tmp_path / "OutsideSibling"
    for d in (root_a / "sub1", root_b / "sub2", outside / "sub3"):
        d.mkdir(parents=True)
    (root_a / "sub1" / "selectedadoc.ppt").write_bytes(b"ppt")
    (root_b / "sub2" / "selectedbdoc.ppt").write_bytes(b"ppt")
    (outside / "sub3" / "outsidesecretdoc.ppt").write_bytes(b"ppt")
    (tmp_path / "ancestorrootdoc.ppt").write_bytes(b"ppt")

    win, conn = _window(qtbot, tmp_path, monkeypatch)
    try:
        # 即使库内已有历史遗留的 OutsideSibling/known.ppt，配置了 SelectedA/SelectedB 后也绝不越界扫描 OutsideSibling
        known_outside = outside / "sub3" / "knownlegacyoutside.ppt"
        known_outside.write_bytes(b"ppt")
        db.upsert_file(
            conn,
            path=str(known_outside),
            name=known_outside.name,
            ext=".ppt",
            size=known_outside.stat().st_size,
            mtime=known_outside.stat().st_mtime,
            content_hash="",
            page_count=0,
            status="filename_only",
            error="",
            indexed_at=1.0,
        )
        conn.commit()
        # 修改范围外旧行的 mtime，对账必须完全跳过该范围外旧行（既不 scandir 也不重提交该旧行）
        os.utime(known_outside, (time.time() + 50.0, time.time() + 50.0))
        # 在 SelectedA 内建一条指向 OutsideSibling 的真实 Windows NTFS junction，验证封顶展开与对账绝不穿过 junction 越界
        import subprocess

        junc_inside_a = root_a / "junc_to_outside"
        subprocess.run(
            ["cmd", "/c", "mklink", "/J", str(junc_inside_a), str(outside)],
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        # 1) 即使折叠祖先为共同父目录 tmp_path、存在范围外已修改旧行且 SelectedA 内有指向根外的 junction，也只返回 SelectedA / SelectedB 内文档
        scan_res = main_window_mod._scan_known_index_changes(
            str(tmp_path / "ui.db"),
            supported_exts=(".ppt",),
            capped_roots=(str(tmp_path),),
            index_roots=(str(root_a), str(root_b)),
            limit=200,
        )
        found_names = {os.path.basename(p) for p in scan_res["paths"]}
        assert found_names == {"selectedadoc.ppt", "selectedbdoc.ppt"}

        # 1b) 当用户显式将该 NTFS junction 本身配置为 index_roots 时：根级与子目录文档均正常发现，而其内部若再嵌套逃逸 junction 仍阻断
        (outside / "explicitroot_top.ppt").write_bytes(b"ppt")
        escape_target = tmp_path / "EscapeFromExplicitJunc"
        escape_target.mkdir()
        (escape_target / "escaped_doc.ppt").write_bytes(b"ppt")
        nested_escape_junc = outside / "nested_escape_junc"
        subprocess.run(
            ["cmd", "/c", "mklink", "/J", str(nested_escape_junc), str(escape_target)],
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        try:
            explicit_junc_res = main_window_mod._scan_known_index_changes(
                str(tmp_path / "ui.db"),
                supported_exts=(".ppt",),
                extra_dirs=(str(junc_inside_a),),
                capped_roots=(str(junc_inside_a),),
                index_roots=(str(junc_inside_a),),
                limit=200,
            )
            explicit_names = {os.path.basename(p) for p in explicit_junc_res["paths"]}
            assert "explicitroot_top.ppt" in explicit_names
            assert "outsidesecretdoc.ppt" in explicit_names
            assert "escaped_doc.ppt" not in explicit_names
        finally:
            try:
                os.rmdir(nested_escape_junc)
            except OSError:
                pass

        # 1c) 直接传入子级 Junction 的后代子目录 A\J\sub3（含 J 指向范围外或指向另一配置根 SelectedB）：scandir 与入队均为 0
        junc_a_to_b = root_a / "junc_to_b"
        subprocess.run(
            ["cmd", "/c", "mklink", "/J", str(junc_a_to_b), str(root_b)],
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        try:
            via_junc_old = junc_a_to_b / "sub2" / "selectedbdoc.ppt"
            db.upsert_file(
                conn,
                path=str(via_junc_old),
                name=via_junc_old.name,
                ext=".ppt",
                size=1,
                mtime=1.0,
                content_hash="",
                page_count=0,
                status="filename_only",
                error="",
                indexed_at=1.0,
            )
            conn.commit()
            desc_res = main_window_mod._scan_known_index_changes(
                str(tmp_path / "ui.db"),
                supported_exts=(".ppt",),
                extra_dirs=(str(junc_inside_a / "sub3"), str(junc_a_to_b / "sub2")),
                capped_roots=(str(junc_inside_a / "sub3"), str(junc_a_to_b / "sub2")),
                index_roots=(str(root_a), str(root_b)),
                limit=200,
            )
            assert desc_res["paths"] == []
            assert desc_res["folders_checked"] == 0

            # 1d) 同时配置 [SelectedA, SelectedA\escape_junc\sub3\selected] 时，即使溢出折叠为上层未选 Junction 后代
            # capped_roots=[SelectedA\escape_junc\sub3]，被覆盖的显式后代根直接作为 BFS 种子发现文档，而未选中间层 0 枚举
            selected_under_junc = outside / "sub3" / "selected"
            selected_under_junc.mkdir()
            (selected_under_junc / "explicit_nested_selected.ppt").write_bytes(b"ppt")
            explicit_desc_path = junc_inside_a / "sub3" / "selected"
            seeded_res = main_window_mod._scan_known_index_changes(
                str(tmp_path / "ui.db"),
                supported_exts=(".ppt",),
                capped_roots=(str(junc_inside_a / "sub3"),),
                index_roots=(str(root_a), str(explicit_desc_path)),
                limit=200,
            )
            seeded_names = {os.path.basename(p) for p in seeded_res["paths"]}
            assert seeded_names == {"explicit_nested_selected.ppt"}
            assert "outsidesecretdoc.ppt" not in seeded_names
            assert seeded_res["folders_checked"] == 1
        finally:
            try:
                os.rmdir(junc_a_to_b)
            except OSError:
                pass

        # 2) 超 4096 目录截断且处于退避期时：挂入 _coverage_scan_timer，且绝不把 self._index_roots 缩小成局部目录
        orig_roots = [str(root_a), str(root_b)]
        win._index_roots = list(orig_roots)
        win._index_all_files_enabled = False
        win._full_scan_backoff_until = time.time() + 120.0
        win._coverage_scan_timer.stop()
        win._coverage_scan_reason = ""
        win._on_known_index_reconciled(
            win._startup_index_token,
            {
                "checked": 0,
                "paths": [],
                "pending_paths": [],
                "remaining": 0,
                "capped_walk_truncated": True,
            },
            capped_roots=(str(root_a / "sub1"),),
        )
        assert win._coverage_scan_timer.isActive() is True
        assert win._coverage_scan_reason == "live_dirs_capped"
        assert win._coverage_scan_roots == orig_roots
        assert win._index_roots == orig_roots

        # 若定时器触发时尚未过新刷新的退避截止时刻，_run_scheduled_coverage_scan 必须顺延而非提前启动
        started_scans = []
        monkeypatch.setattr(win, "_start_indexing", lambda *a, **k: started_scans.append((a, k)))
        win._full_scan_backoff_until = time.time() + 90.0
        win._run_scheduled_coverage_scan()
        assert started_scans == []
        assert win._coverage_scan_timer.isActive() is True
        assert win._coverage_scan_reason == "live_dirs_capped"

        # 3) 64 个同盘前两级桶占满后进入全新盘符 E:\，鸽巢合并旧盘桶保留新盘符目录不丢失
        from pptx_finder.ui.live_indexer import fold_capped_overflow_root

        buckets: dict[str, str] = {}
        for idx in range(64):
            fold_capped_overflow_root(buckets, rf"D:\Top{idx // 8}\Sub{idx % 8}\Leaf")
        assert len(buckets) == 64
        fold_capped_overflow_root(buckets, r"E:\FreshDrive\Docs\Project")
        assert len(buckets) == 64
        assert any(v.upper().startswith("E:\\") for v in buckets.values())

        # 4) 仅文档模式在退避期发生 on_journal_gap：自动挂起 _coverage_scan_timer，退避到期后正常启动
        win._index_all_files_enabled = False
        win._inventory_reconcile_timer.stop()
        win._coverage_scan_timer.stop()
        win._coverage_scan_reason = ""
        win._last_full_scan_wall = 0.0
        win._full_scan_backoff_until = time.time() + 45.0
        win._startup_index_check_decision = "ready"
        win.on_journal_gap("D:\\", "usn_gap")
        assert win._coverage_scan_timer.isActive() is True
        assert win._coverage_scan_reason == "journal_gap"
        win._full_scan_backoff_until = time.time() - 1.0
        win._run_scheduled_coverage_scan()
        assert len(started_scans) == 1

        # 5) 全文件模式退避期收到断档后，期满前关闭「索引所有文件」：补扫待办无缝交接给 _coverage_scan_timer
        monkeypatch.setattr(win, "_purge_inventory_rows", lambda: None)
        win._coverage_scan_timer.stop()
        win._coverage_scan_reason = ""
        win._doc_coverage_pending = False
        win._index_all_files_enabled = True
        win._inventory_reconcile_timer.start()
        win._last_full_scan_wall = 0.0
        win._full_scan_backoff_until = time.time() + 60.0
        win.on_journal_gap("D:\\", "usn_gap_before_toggle_off")
        assert win._doc_coverage_pending is True
        assert win._coverage_scan_timer.isActive() is False
        win.apply_feature_flags(index_all_files_enabled=False)
        assert win._index_all_files_enabled is False
        assert win._coverage_scan_timer.isActive() is True
        assert win._coverage_scan_reason == "journal_gap"
        win._full_scan_backoff_until = time.time() - 1.0
        win._run_scheduled_coverage_scan()
        assert len(started_scans) == 2

        # 6) 距上次全扫完成仅 10s 且无失败退避时，capped_walk_truncated 不叠加 24h 冷却，保持 30s 补扫
        win._coverage_scan_timer.stop()
        win._coverage_scan_reason = ""
        win._last_full_scan_wall = time.time() - 10.0
        win._full_scan_backoff_until = 0.0
        win._on_known_index_reconciled(
            win._startup_index_token,
            {
                "checked": 0,
                "paths": [],
                "pending_paths": [],
                "remaining": 0,
                "capped_walk_truncated": True,
            },
            capped_roots=(str(root_a / "sub1"),),
        )
        assert win._coverage_scan_timer.isActive() is True
        assert win._coverage_scan_reason == "live_dirs_capped"
        assert win._coverage_scan_timer.interval() == win._FULL_COVERAGE_DELAY_MS
    finally:
        try:
            os.rmdir(root_a / "junc_to_outside")
        except OSError:
            pass
        win._coverage_scan_timer.stop()
        conn.close()
