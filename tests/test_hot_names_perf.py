"""Hot index churn must not publish unchanged generations or defer new names."""
from __future__ import annotations

from pptx_finder import hot_names, namestore
from test_hot_names import _window, _search


def test_identical_hot_metadata_keeps_disk_generation(tmp_path, monkeypatch):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "data"))
    path = tmp_path / "log.txt"
    path.write_bytes(b"1")
    hot = hot_names.HotNames()
    hot.note(str(path))
    hot_names.write_hot_layer(hot.snapshot())
    before = namestore.current_data_path(namestore.HOT)
    hot.note(str(path))
    hot_names.write_hot_layer(hot.snapshot())
    assert namestore.current_data_path(namestore.HOT) == before
    path.write_bytes(b"12345")
    hot_names.write_hot_layer(hot.snapshot())
    with namestore.open_store(namestore.HOT) as store:
        assert store.entry(0)[2] == 5


def test_reordered_hot_snapshot_does_not_republish(tmp_path, monkeypatch):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "data"))
    hot = hot_names.HotNames()
    for name in ("a", "b"):
        path = tmp_path / name
        path.write_bytes(b"x")
        hot.note(str(path))
    hot_names.write_hot_layer(hot.snapshot())
    before = namestore.current_data_path(namestore.HOT)
    hot_names.write_hot_layer(tuple(reversed(hot.snapshot())))
    assert namestore.current_data_path(namestore.HOT) == before


def test_log_metadata_batches_but_new_names_and_content_preempt(qtbot, tmp_path, monkeypatch):
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    try:
        path = tmp_path / "existing.pptx"
        path.write_bytes(b"x")
        win.note_names_changed([str(path)])
        qtbot.waitUntil(lambda: bool(_search("existing")) and not win._hot_write_inflight,
                        timeout=5000)
        win.note_names_changed([str(path)])
        # Content formats must retain the normal prompt update.
        assert win._hot_write_timer.interval() < 5000
        win._hot_write_timer.stop()
        log = tmp_path / "churn.log"
        log.write_bytes(b"x")
        win.note_names_changed([str(log)])
        qtbot.waitUntil(lambda: bool(_search("churn")) and not win._hot_write_inflight,
                        timeout=5000)
        win.note_names_changed([str(log)])
        assert win._hot_write_timer.remainingTime() > 20_000
        fresh = tmp_path / "brand-new.bin"
        fresh.write_bytes(b"x")
        win.note_names_changed([str(fresh)])
        assert win._hot_write_timer.remainingTime() < 5000
        qtbot.waitUntil(lambda: bool(_search("brand-new")), timeout=5000)
    finally:
        conn.close()


def test_missing_name_needs_prompt_publication_after_recreation():
    hot = hot_names.HotNames()
    path = "C:/work/recreated.log"
    hot.note(path)
    snap = hot.snapshot()
    hot.mark_written(snap)
    assert hot.note(path) is False
    snap = hot.snapshot()
    hot.note(path)  # Arrives while a background stat still sees the deletion.
    assert hot.mark_written(snap, missing=[snap[0][0]]) is True
    assert hot.note(path) is True


def test_metadata_deadline_not_extended_and_latest_size_is_published(qtbot, tmp_path, monkeypatch):
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    win._HOT_METADATA_DEBOUNCE_MS = 200
    try:
        path = tmp_path / "deadline.log"
        path.write_bytes(b"x")
        win.note_names_changed([str(path)])
        qtbot.waitUntil(lambda: bool(_search("deadline")) and not win._hot_write_inflight,
                        timeout=5000)
        path.write_bytes(b"x" * 10)
        win.note_names_changed([str(path)])
        qtbot.wait(80)
        path.write_bytes(b"x" * 42)
        win.note_names_changed([str(path)])
        assert win._hot_write_timer.remainingTime() < 180
        def latest():
            store = namestore.open_store(namestore.HOT)
            if store is None:
                return False
            try:
                return store.entry(0)[2] == 42
            finally:
                store.close()
        qtbot.waitUntil(latest, timeout=3000)
    finally:
        conn.close()


def test_noop_hot_publication_does_not_restart_visible_search(qtbot, tmp_path, monkeypatch):
    win, conn = _window(qtbot, tmp_path, monkeypatch)
    try:
        calls = []
        monkeypatch.setattr(win, "_all_files_scope", lambda: True)
        monkeypatch.setattr(win, "_after_name_index_update", lambda: calls.append(1))
        win._on_hot_written(hot_names.HotWriteResult(1, False))
        assert calls == []
        win._on_hot_written(hot_names.HotWriteResult(1, True))
        assert calls == [1]
    finally:
        conn.close()
