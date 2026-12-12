"""A new HOT file should not force a rebuild of unrelated inventory layers."""
import os
from pathlib import Path

from pptx_finder import namestore
from pptx_finder.ui.search_worker import SearchWorker


def _publish(folder: Path, kind: str, name: str, size=8):
    path = folder / name
    path.write_bytes(b"a" * size)
    builder = namestore.NameStoreBuilder()
    try:
        builder.add(str(path), size, path.stat().st_mtime)
        builder.write(kind=kind)
    finally:
        builder.close()
    return path


def test_changed_hot_file_retains_overlay_and_releases_obsolete_mapping(qtbot, tmp_path, monkeypatch):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "data"))
    _publish(tmp_path, namestore.MAIN, "report-base.txt")
    _publish(tmp_path, namestore.OVERLAY, "report-overlay.txt")
    _publish(tmp_path, namestore.HOT, "report-before.txt")
    worker = SearchWorker()
    worker.start()
    try:
        def query(seq):
            with qtbot.waitSignal(worker.searched, timeout=3000) as result:
                worker.request(seq, "report", "any_filename", exact_match=True)
            assert not result.args[-1]
            return {r.name: r.size for r in result.args[2]}

        assert len(query(1)) == 3
        main, overlay, hot = worker._name_store_obj
        keys = overlay.path_keys()
        _publish(tmp_path, namestore.HOT, "report-current.txt")
        worker.set_hot_overlay((), invalidate_disk=True)
        qtbot.waitUntil(lambda: hot._mm is None, timeout=2000)
        assert query(2) == {"report-base.txt": 8, "report-overlay.txt": 8, "report-current.txt": 8}
        assert worker._name_store_obj[0] is main
        assert worker._name_store_obj[1].path_keys() is keys

        # Metadata in later layers must still supersede old rows.
        _publish(tmp_path, namestore.OVERLAY, "report-base.txt", 31)
        worker.invalidate_name_store()
        qtbot.waitUntil(lambda: overlay._mm is None, timeout=2000)
        assert query(3) == {"report-base.txt": 31, "report-current.txt": 8}
        namestore.discard(namestore.HOT)
        worker.set_hot_overlay((), invalidate_disk=True)
        assert query(4) == {"report-base.txt": 31}
        worker.release_idle_resources()
        qtbot.waitUntil(lambda: worker._name_store_obj is None, timeout=2000)
        assert main._mm is None
    finally:
        worker.stop()
        assert worker.wait(3000)


def test_cancelled_hot_snapshot_stops_stat_and_next_query_can_rebuild(tmp_path, monkeypatch):
    from pptx_finder.ui import search_worker

    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "data"))
    worker = SearchWorker()
    paths = tuple(str(tmp_path / f"report-{i}.txt") for i in range(400))
    seen = []
    def stat(path):
        seen.append(path)
        if len(seen) == 2:
            worker.cancel()
        return path, 5, 1, False

    monkeypatch.setattr(search_worker.hot_names, "stat_entry", stat)
    worker.set_hot_overlay(paths)
    try:
        assert not worker._search_names("report", None, False, exact_match=True)
        assert len(seen) <= 64
        assert worker._mem_store_key is None
        worker._cancel_active = False
        store = worker._memory_hot_store()
        assert store.count == len(paths)
        assert os.path.normcase(store.entry(0)[0]) == os.path.normcase(paths[0])
    finally:
        worker._close_name_store()


def test_stop_during_hot_stat_does_not_emit_empty_success(qtbot, tmp_path, monkeypatch):
    from pptx_finder.ui import search_worker
    from PySide6.QtCore import Qt

    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "data"))
    worker = SearchWorker()
    seen, emitted = [], []

    def stat(path):
        seen.append(path)
        if len(seen) == 2:
            worker.stop()
        return path, 5, 1, False

    monkeypatch.setattr(search_worker.hot_names, "stat_entry", stat)
    worker.set_hot_overlay(tuple(str(tmp_path / f"report-{i}.txt") for i in range(128)))
    worker.searched.connect(lambda *args: emitted.append(args), Qt.DirectConnection)
    worker.start()
    try:
        worker.request(1, "report", "any_filename", exact_match=True)
        assert worker.wait(3000)
        assert 2 <= len(seen) <= 64
        assert not emitted
    finally:
        worker.stop()
        assert worker.wait(3000)
