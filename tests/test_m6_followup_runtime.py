"""Source filtering, idle mmap retirement and feature-runtime lifetimes."""
import os
import sqlite3
import threading
from types import SimpleNamespace

import pytest

from pptx_finder import db, namestore
from pptx_finder.config import EXCLUDE_DIR_NAMES
from pptx_finder.versioning.watcher import _Handler


@pytest.mark.parametrize('segment', sorted(EXCLUDE_DIR_NAMES))
def test_watcher_shares_all_scan_exclusions_but_honors_exact_selected_root(segment):
    root = os.path.join('C:/work', segment)
    path = os.path.join(root, 'deck.pptx')
    handler = _Handler(lambda p: None, roots=['C:/'])
    selected = _Handler(lambda p: None, roots=[root])
    try:
        assert handler.skip_path(path)
        assert not selected.skip_directory(root)
        assert not selected.skip_path(path)
        assert not handler.skip_path(os.path.join('C:/work', segment+'_docs', 'deck.pptx'))
    finally:
        handler.stop()
        selected.stop()


def _generation(path):
    builder = namestore.NameStoreBuilder()
    try:
        builder.add(str(path), 1, 100)
        return builder.write(kind=namestore.OVERLAY)
    finally:
        builder.close()


@pytest.mark.parametrize('retirement', ['invalidate', 'idle'])
def test_worker_releases_superseded_mmap_without_another_search(qtbot, tmp_path, monkeypatch, retirement):
    from pptx_finder.ui.search_worker import SearchWorker
    monkeypatch.setenv('PPTX_FINDER_DATA_DIR', str(tmp_path/'data'))
    old = _generation(tmp_path/'deck.pptx')
    worker = SearchWorker()
    worker._NAME_STORE_IDLE_SEC = .08 if retirement == 'idle' else 60
    worker.start()
    try:
        with qtbot.waitSignal(worker.searched, timeout=3000):
            worker.request(1, 'deck', 'any_filename', exact_match=True)
        assert worker._name_store_obj
        current = _generation(tmp_path/'new.pptx')
        if retirement == 'invalidate':
            worker.invalidate_name_store()
        qtbot.waitUntil(lambda: worker._name_store_obj is None, timeout=2000)
        namestore._sweep_old_data_files(current, namestore.OVERLAY)
        assert not old.exists()
        assert current.exists()
    finally:
        worker.stop()
        assert worker.wait(3000)


def _runtime():
    from pptx_finder.app import _FeatureRuntime
    batches = []
    signal = threading.Event()
    def emitted(batch):
        batches.append(batch)
        signal.set()
    runtime = _FeatureRuntime(SimpleNamespace(), SimpleNamespace(stop=lambda: None),
        SimpleNamespace(emit_names_changed=emitted))
    return runtime, batches, signal


def test_names_batching_reuses_one_thread_and_stops_without_late_emission(monkeypatch):
    from pptx_finder import app
    runtime, batches, emitted = _runtime()
    runtime._NAMES_BATCH_SEC = .01
    monkeypatch.setattr(app.threading, 'Timer', lambda *a, **k: pytest.fail('per-batch Timer'))
    try:
        for i in range(1000):
            runtime._on_name_changed(str(i))
        assert emitted.wait(2)
        first_thread = runtime._names_thread
        assert sum(map(len, batches)) == 1000
        emitted.clear()
        runtime._on_name_changed('again')
        assert emitted.wait(2)
        assert runtime._names_thread is first_thread
    finally:
        runtime.stop()
    count = len(batches)
    runtime._on_name_changed('after-stop')
    assert not first_thread.is_alive()
    assert len(batches) == count


def test_feed_connection_is_readonly_closed_and_not_reopened_after_stop(tmp_path, monkeypatch):
    from pptx_finder import config
    path = tmp_path/'index.db'
    setup = db.connect(path)
    db.init_db(setup)
    setup.close()
    monkeypatch.setattr(config, 'db_path', lambda: path)
    runtime, _batches, _event = _runtime()
    assert runtime._known_rows(str(tmp_path), False) == []
    conn = runtime._feed_conn
    with pytest.raises(sqlite3.OperationalError):
        conn.execute('CREATE TABLE unexpected_write(x)')
    runtime.stop()
    with pytest.raises(sqlite3.ProgrammingError):
        conn.execute('SELECT 1')
    assert runtime._known_rows(str(tmp_path), False) == []


def test_all_index_generations_invalidate_worker_even_outside_all_file_mode(qtbot, tmp_path, monkeypatch):
    from pptx_finder import hot_names
    from pptx_finder.ui.search_worker import SearchWorker
    from test_hot_names import _window
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    try:
        calls = []
        win._search_worker = SearchWorker(parent=win)
        monkeypatch.setattr(win, '_all_files_scope', lambda: False)
        monkeypatch.setattr(win._search_worker, 'invalidate_name_store', lambda: calls.append(1))
        win._on_hot_written(hot_names.HotWriteResult(1, False))
        assert calls == []
        win._on_hot_written(hot_names.HotWriteResult(1, True))
        win._on_inventory_reconciled({'unchanged': False})
        win._on_index_done({'error': 'isolated-test'})
        assert len(calls) == 3
    finally:
        win.close()
        conn.close()
