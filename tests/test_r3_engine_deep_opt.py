from __future__ import annotations

import os
from threading import Event
from types import SimpleNamespace

import pytest
from watchdog.events import FileCreatedEvent

from pptx_finder import (
    config, db, hot_names, indexer, inventory_overlay, namestore, ocr_session, path_policy, scanner,
)
from pptx_finder.versioning import usn_feed, watcher


def test_inventory_policy_and_explicit_roots(tmp_path, monkeypatch):
    monkeypatch.setenv('PPTX_FINDER_DATA_DIR', str(tmp_path / 'data'))
    hidden = tmp_path / '.claude-session-hub' / 'workspace'
    vault = tmp_path / 'my-version-vault'
    paths = [
        hidden / 'opt-in.pptx',
        tmp_path / 'AppData/Local/Microsoft/Edge/User Data/default/deck.pptx',
        tmp_path / 'pytest-of-fixture/deck.pptx',
        tmp_path / '.venv-voice/deck.pptx',
        tmp_path / '.tmp-test/deck.pptx',
        tmp_path / 'Work/cache/runs/temp/deck.pptx',
        tmp_path / 'Work/xwechat_files/notes.md',
        tmp_path / 'Work/.pptdoctor-snapshot-own.pptx',
        vault / 'version.pptx',
    ]
    for path in paths:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.touch()
    config.set_version_vault_dir(str(vault))
    roots = [str(tmp_path), str(hidden), str(vault)]
    assert set(scanner.iter_ppt_files(roots, inventory_all=True)) == {
        paths[0], paths[5], paths[6],
    }
    handler = watcher._Handler(lambda _: None, roots=roots)
    assert {path for path in paths if not handler.skip_path(str(path))} == {
        paths[0], paths[5], paths[6],
    }


def test_missing_parent_is_not_retried(tmp_path, monkeypatch):
    handler = watcher._Handler(lambda _: None, roots=[str(tmp_path)])
    retries = []
    monkeypatch.setattr(handler, '_schedule_retry', lambda *args: retries.append(args))
    gone = str(tmp_path / 'deleted' / 'deck.pptx')
    atomic = str(tmp_path / 'deck.pptx')
    handler._fire(gone)
    handler._fire(atomic)
    assert retries == [(atomic, 0)]


@pytest.mark.skipif(os.name != 'nt', reason='NTFS watcher selection is Windows-only')
def test_all_usn_skips_observer_and_dynamic_fallback_creates_one(monkeypatch):
    events = []

    class Feed:
        def __init__(self, *args, **kwargs):
            pass

        def open(self):
            return [r'C:\\']

        def start(self):
            events.append('feed-start')

        def stop(self):
            events.append('feed-stop')

    class Observer:
        def __init__(self, *args):
            events.append('observer-init')

        def schedule(self, *args, **kwargs):
            events.append('observer-schedule')

        def start(self):
            events.append('observer-start')

        def stop(self):
            events.append('observer-stop')

        def is_alive(self):
            return False

        def join(self, **kwargs):
            pass

    root = 'C:\\'
    monkeypatch.setattr(usn_feed, 'UsnFeed', Feed)
    monkeypatch.setattr(watcher, 'Observer', Observer)
    watch = watcher.VaultWatcher([root], lambda _: None)
    watch.start()
    try:
        assert events == ['feed-start']
        watch._fall_back_to_dirwatch(root, 'test')
        assert events[1:] == ['observer-init', 'observer-schedule', 'observer-start']
    finally:
        watch.stop()


def test_negative_marker_cache_expires(tmp_path, monkeypatch):
    clock = [100.0]
    monkeypatch.setattr(path_policy.time, 'monotonic', lambda: clock[0])
    path = tmp_path / 'artifacts' / 'deck.pptx'
    assert not path_policy.is_project_output_path(path)
    (tmp_path / 'package.json').touch()
    assert not path_policy.is_project_output_path(path)
    clock[0] += path_policy._MARKER_CACHE_TTL_SEC + 0.01
    assert path_policy.is_project_output_path(path)


def test_dirwatch_filters_before_enqueue_and_coalesces_overflow(tmp_path):
    handler = watcher._Handler(lambda _: None, roots=[str(tmp_path)])
    events = watcher._DirEventQueue(handler, 2)
    watch = SimpleNamespace(path=str(tmp_path))
    events.put((FileCreatedEvent(str(tmp_path / '.claude' / 'session.json')), watch))
    assert events.empty()
    for i in range(30):
        events.put((FileCreatedEvent(str(tmp_path / f'{i}.txt')), watch))
    assert events.qsize() == 2
    assert events.take_gap_roots() == ()
    events.get_nowait()
    events.task_done()
    assert events.take_gap_roots() == {str(tmp_path)}
    assert events.take_gap_roots() == set()


def test_overlay_reclaims_legacy_capacity_before_folding_hot_names(tmp_path, monkeypatch):
    monkeypatch.setenv('PPTX_FINDER_DATA_DIR', str(tmp_path / 'data'))
    noise = tmp_path / '.claude-session-hub' / 'log.jsonl'
    keep = tmp_path / 'cache' / 'deck.pptx'
    new = tmp_path / 'new.md'
    new.touch()
    builder = namestore.NameStoreBuilder()
    try:
        for path in (noise, keep):
            builder.add(str(path), 1, 1)
        builder.write(kind=namestore.OVERLAY)
        builder.write(kind=namestore.HOT)
    finally:
        builder.close()
    hot = hot_names.HotNames()
    assert hot.restore_from_disk(index_roots=[str(tmp_path)]) == 1
    assert hot.needs_disk_cleanup
    assert hot.snapshot()[0][1] == str(keep)
    entry = (os.path.normcase(str(new)), str(new), 1)
    result = inventory_overlay.reconcile_overlay(
        (), (entry,), index_roots=[str(tmp_path)], max_entries=2,
    )
    assert result['hot_folded'] == [(entry[0], entry[2])]
    assert not result['overflowed']
    with namestore.open_store(namestore.OVERLAY) as store:
        assert {store.entry(i)[0] for i in range(store.count)} == {str(keep), str(new)}


def test_subtree_move_does_not_publish_excluded_paths(tmp_path):
    visible = tmp_path / 'business.md'
    excluded = tmp_path / '.claude-session-hub'
    visible.touch()
    excluded.mkdir()
    (excluded / 'log.jsonl').touch()
    (tmp_path / '.pptdoctor-snapshot-own.pptx').touch()
    changes = []
    handler = watcher._Handler(lambda _: None, roots=[str(tmp_path)], on_name_changed=changes.append)
    feed = usn_feed.UsnFeed(handler, [], state_path=str(tmp_path / 'state.json'))
    feed._expand_subtree(str(tmp_path))
    assert changes == [str(visible)]


def test_filename_only_scan_does_not_launch_parser(tmp_path, monkeypatch):
    (tmp_path / 'business.md').touch()
    monkeypatch.setattr(indexer, '_make_executor', lambda *args, **kwargs: pytest.fail('idle pool'))
    conn = db.connect(tmp_path / 'index.db')
    try:
        db.init_db(conn)
        result = indexer.update_index(conn, [str(tmp_path)], workers=2)
        assert result['executor'] == 'unused'
    finally:
        conn.close()


def test_project_skill_paths_survive_agent_runtime_exclusion(tmp_path):
    skill = tmp_path / '.codex' / 'skills' / 'team' / 'SKILL.md'
    cache = tmp_path / '.codex' / '.tmp' / 'plugin.md'
    log = tmp_path / '.codex' / 'history.jsonl'
    for path in (skill, cache, log):
        path.parent.mkdir(parents=True, exist_ok=True)
        path.touch()
    roots = [str(tmp_path)]
    assert list(scanner.iter_ppt_files(roots, inventory_all=True)) == [skill]
    handler = watcher._Handler(lambda _: None, roots=roots)
    assert not handler.skip_path(str(skill))
    assert handler.skip_path(str(cache)) and handler.skip_path(str(log))


def test_empty_dirwatch_queue_reports_native_overflow(tmp_path):
    gaps = []
    root = str(tmp_path)
    handler = watcher._Handler(lambda _: None, roots=[root], on_gap=lambda *args: gaps.append(args))
    observer = watcher.Observer(handler)
    observer.event_queue.note_native_overflow(root)
    observer.event_queue.note_native_overflow(root)
    assert observer.event_queue.qsize() == 1
    observer.dispatch_events(observer.event_queue)
    assert gaps == [(root, 'directory watch notification overflow')]
    assert observer.event_queue.empty()


def test_real_dirwatch_fallback_delivers_new_user_filename(tmp_path, monkeypatch):
    monkeypatch.setenv('PPTX_FINDER_WATCH_BACKEND', 'dirwatch')
    target = str(tmp_path / 'user-notes.md')
    reported = Event()

    def note_name(path):
        if os.path.normcase(path) == os.path.normcase(target):
            reported.set()

    active = watcher.VaultWatcher([str(tmp_path)], lambda _: None, on_name_changed=note_name)
    try:
        active.start()
        (tmp_path / 'user-notes.md').touch()
        assert reported.wait(4)
    finally:
        active.stop()


def test_fuzzy_name_limit_does_not_scan_all_matching_ordinals(tmp_path, monkeypatch):
    dest = tmp_path / 'names.idx'
    builder = namestore.NameStoreBuilder()
    try:
        for i in range(100):
            builder.add(str(tmp_path / f'report-{i}.pptx'), 0, 0)
        builder.write(dest)
    finally:
        builder.close()
    with namestore.NameStore(dest) as store:
        original = store._find_in_norm
        calls = []

        def find(needle, start):
            calls.append(start)
            return original(needle, start)

        monkeypatch.setattr(store, '_find_in_norm', find)
        assert store.fuzzy_candidates(['report'], limit=3) == [0, 1, 2]
        assert len(calls) == 3


def test_ocr_closes_job_before_inherited_pipes():
    events = []
    stream = SimpleNamespace(close=lambda: events.append('pipe'))
    session = ocr_session.OcrSession()
    session._process = SimpleNamespace(
        poll=lambda: None, terminate=lambda: events.append('terminate'),
        wait=lambda timeout: events.append('wait'), stdin=stream, stdout=stream, stderr=stream,
    )
    session._job = SimpleNamespace(Close=lambda: events.append('job'))
    session.close()
    assert events == ['terminate', 'job', 'wait', 'pipe', 'pipe', 'pipe']
