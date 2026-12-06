from __future__ import annotations

import os
from itertools import product
from threading import Event
from types import SimpleNamespace

import pytest
from watchdog.events import FileCreatedEvent

from pptx_finder import (
    config, db, hot_names, indexer, inventory_overlay, namestore, ocr_session, path_policy,
    scanner, search, search_relax,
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
    events.put((FileCreatedEvent(str(tmp_path / '.claude-session-hub' / 'session.json')), watch))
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
    assert set(scanner.iter_ppt_files(roots, inventory_all=True)) == {skill, log}
    handler = watcher._Handler(lambda _: None, roots=roots)
    assert not handler.skip_path(str(skill))
    assert handler.skip_path(str(cache)) and not handler.skip_path(str(log))


def test_agent_home_filters_runtime_without_losing_user_documents(tmp_path, monkeypatch):
    home = tmp_path / 'home'
    project = tmp_path / 'project'
    monkeypatch.setattr(path_policy.Path, 'home', lambda: home)
    keep = [home / relative for relative in (
        '.claude/CLAUDE.md', '.claude/commands/a.md', '.claude/agents/a.md',
        '.claude/output-styles/a.md', '.claude/rules/a.md', '.claude/plans/a.md',
        '.claude/projects/foo/memory/MEMORY.md', '.claude/projects/foo/notes.md',
        '.codex/AGENTS.md', '.codex/memories/ext/note.md', '.codex/prompts/a.md',
        '.codex/rules/a.md', '.cursor/rules/r.mdc', '.gemini/GEMINI.md',
    )] + [project / relative for relative in (
        '.claude/commands/b.md', '.cursor/rules/r.mdc', '.codex/AGENTS.md',
        '.gemini/skills/a.md', '.codex/sessions/design.md', 'cache/design.md',
    )]
    drop = [home / relative for relative in (
        '.claude/projects/foo/12345.jsonl', '.claude/projects/foo/session/tool-results/data.md',
        '.claude/todos/a.json', '.claude/cache/a.dat', '.codex/sessions/2026/a.jsonl',
        '.codex/archived_sessions/b.jsonl', '.cursor/User/History/c.md',
        '.cursor/CachedExtensionVSIXs/a.zip', '.gemini/antigravity/browser_recordings/a.webm',
        '.gemini/antigravity/brain/foo/.system_generated/b.md', '.claude-session-hub/b.jsonl',
    )] + [project / relative for relative in (
        '.codex/.tmp/tmp-log.md', '.claude/worktrees/temp.md', '.cursor/cache/a.md',
    )]
    roots = [str(tmp_path)]
    policy = path_policy.IndexPathPolicy(roots)
    allowed = {path for path in keep + drop if not policy.skip(path)}
    assert allowed == set(keep)

    dest = tmp_path / 'legacy.idx'
    builder = namestore.NameStoreBuilder()
    try:
        for path in keep + drop:
            path.parent.mkdir(parents=True, exist_ok=True)
            path.touch()
            builder.add(str(path), 0, 0)
        builder.write(dest)
    finally:
        builder.close()
    assert set(scanner.iter_ppt_files(roots, inventory_all=True)) - {dest} == set(keep)
    with namestore.NameStore(dest) as store:
        assert {path for _, path, *_ in store.iter_inventory_entries(policy)} == {str(p) for p in keep}
    opted_in = path_policy.IndexPathPolicy((*roots, str(home / '.codex/sessions/2026')))
    assert not opted_in.skip(home / '.codex/sessions/2026/a.jsonl')
    assert opted_in.skip(home / '.codex/archived_sessions/b.jsonl')


def test_store_app_local_state_is_searchable_but_internal_caches_are_not(tmp_path):
    package = tmp_path / 'AppData/Local/Packages/App_123'
    report = package / 'LocalState/report.pptx'
    cache_paths = [package / relative for relative in (
        'AC/Temp/x.dat', 'TempState/x.dat', 'LocalCache/x.dat', 'SystemAppData/x.dat',
    )]
    nested_document = package / 'LocalState/AC/report.pptx'
    policy = path_policy.IndexPathPolicy([str(tmp_path)])
    for path in [report, nested_document, *cache_paths]:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.touch()
    assert not policy.skip(report)
    assert not policy.skip(nested_document)
    assert all(policy.skip(path) for path in cache_paths)
    assert set(scanner.iter_ppt_files([str(tmp_path)], inventory_all=True)) == {report, nested_document}


def test_pending_save_overflow_reports_every_volume_once(monkeypatch):
    gaps = []
    handler = watcher._Handler(lambda _: None, on_gap=lambda *args: gaps.append(args))
    monkeypatch.setattr(watcher, 'PENDING_SAVE_LIMIT', 1)
    monkeypatch.setattr(watcher, 'volume_root', lambda path: path[:3])
    monkeypatch.setattr(handler, '_arm_wake_timer_locked', lambda *_: None)
    handler._schedule('C:\\one.pptx', 99, 0)
    for path in ('C:\\two.pptx', 'D:\\one.pptx', 'D:\\two.pptx'):
        handler._schedule(path, 99, 0)
    handler._drain_due(handler._wake_generation)
    handler._drain_due(handler._wake_generation)
    assert sorted(gaps) == [
        ('C:\\', 'pending file save queue overflow'),
        ('D:\\', 'pending file save queue overflow'),
    ]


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


def test_large_fuzzy_candidate_scan_stops_at_shared_deadline(tmp_path, monkeypatch):
    dest = tmp_path / 'large-names.idx'
    builder = namestore.NameStoreBuilder()
    try:
        for i in range(25_000):
            builder.add(str(tmp_path / f'common-report-{i}.txt'), 0, 0)
        builder.write(dest)
    finally:
        builder.close()

    clock = [100.0]
    monkeypatch.setattr(search_relax.time, 'monotonic', lambda: clock[0])
    with namestore.NameStore(dest) as store:
        original = store._find_in_norm
        calls = []

        def find(*args):
            calls.append(args)
            clock[0] += 0.01
            return original(*args)

        monkeypatch.setattr(store, '_find_in_norm', find)
        budget = search_relax.RelaxBudget(seconds=0.001, ops=3)
        assert store.fuzzy_candidates(['common'], budget=budget) == []
        assert budget.exhausted and len(calls) == 1


def test_fuzzy_anchors_share_limit_and_skip_known_suffixes(tmp_path):
    dest = tmp_path / 'anchor-names.idx'
    builder = namestore.NameStoreBuilder()
    try:
        for i in range(20):
            builder.add(str(tmp_path / f'202-unrelated-{i}.txt'), 0, 0)
        builder.add(str(tmp_path / 'unique-target.md'), 0, 0)
        builder.write(dest)
    finally:
        builder.close()
    with namestore.NameStore(dest) as store:
        assert 20 in store.fuzzy_candidates(['202', 'unique'], limit=3)
    assert search_relax.fuzzy_anchors('quarterly-report-01.txt') == search_relax.fuzzy_anchors(
        'quarterly-report-01')
    assert search_relax.fuzzy_name_score('resmue.md', 'resume.md') > 0


def test_fuzzy_search_only_materializes_paths_for_scoring_hits(tmp_path, monkeypatch):
    dest = tmp_path / 'fuzzy-names.idx'
    builder = namestore.NameStoreBuilder()
    try:
        for name in ('res-irrelevant-conference.md', 'resume.md', 'resume.docx'):
            builder.add(str(tmp_path / name), 0, 0)
        builder.write(dest)
    finally:
        builder.close()
    with namestore.NameStore(dest) as store:
        original = store.entry
        built = []

        def entry(i):
            built.append(i)
            return original(i)

        monkeypatch.setattr(store, 'entry', entry)
        rows = search.search_names(store, 'resmue', exts=('.md',), exists=lambda _: True)
        assert [r.name for r in rows] == ['resume.md']
        assert built == [1]


def test_single_edit_fast_path_preserves_short_typo_matches():
    terms = [''.join(chars) for length in range(6) for chars in product('算力', repeat=length)]
    for left in terms:
        for right in terms:
            assert search_relax._within_one_edit(left, right) == (
                search_relax._osa_distance(left, right) <= 1)
            if len(left) >= 3 and search_relax._osa_distance(left, right) <= 1:
                assert search_relax._one_edit_windows(left).search(right) is not None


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
