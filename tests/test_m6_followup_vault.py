"""Capacity accounting and detail queries preserve recovery data under load."""
import collections
import threading

import pytest

from pptx_finder import config
from pptx_finder.versioning import capacity, store, vault
from pptx_finder.versioning.manager import VersionManager


@pytest.fixture
def manager(tmp_path, monkeypatch):
    monkeypatch.setenv('PPTX_FINDER_DATA_DIR', str(tmp_path/'data'))
    config.set_vault_max_mb(10)
    manager = VersionManager()
    yield manager
    manager.stop()


def test_under_budget_maintenance_scans_vault_once_and_refreshes_db_bytes(manager, monkeypatch):
    root = vault.vault_dir()
    (root/'_objects').mkdir(exist_ok=True)
    for i in range(50):
        (root/'_objects'/f'{i}.bin').write_bytes(b'x'*100)
    calls = collections.Counter()
    original = capacity.os.scandir
    def counted(path):
        calls[str(path)] += 1
        return original(path)
    monkeypatch.setattr(capacity.os, 'scandir', counted)
    result = manager.apply_storage_limit()
    assert calls[str(root)] == 1
    assert calls[str(root/'_objects')] == 1
    assert result['saved_bytes'] == 5000+capacity.db_bytes(root)
    assert result['evicted_versions'] == 0
    assert not result['blocked']


def test_partial_gc_failure_forces_fresh_physical_measurement(manager, monkeypatch):
    root = vault.vault_dir()
    first, second = root/'first.bin', root/'second.bin'
    first.write_bytes(b'a'*100)
    second.write_bytes(b'b'*200)
    original = capacity.usage
    measurements = []
    def measured():
        measurements.append(1)
        return original()
    def partial(conn, *, max_bytes, measured_bytes, preserve_version_ids):
        assert measured_bytes == 300
        first.unlink()
        return {'evicted_versions':0, 'aborted':True, 'gc':{'errors':1}}
    monkeypatch.setattr(capacity, 'usage', measured)
    monkeypatch.setattr(vault, 'enforce_size_budget', partial)
    result = manager.apply_storage_limit()
    assert len(measurements) == 2
    assert result['saved_bytes'] == 200+capacity.db_bytes(root)
    assert manager._storage_data_bytes == 200


@pytest.mark.parametrize('method,args', [
    ('summary_stats', ()), ('list_docs_details', ()),
    ('list_versions_details', ('C:/work/a.pptx',)),
    ('list_versions_by_doc_details', ('unknown-doc',)),
    ('search_history_details', ('keyword',)),
])
def test_file_backed_details_do_not_wait_for_snapshot_write_lock(manager, method, args):
    done = threading.Event()
    errors = []
    def query():
        try:
            getattr(manager, method)(*args)
        except BaseException as exc:
            errors.append(exc)
        finally:
            done.set()
    with manager._vault_location_lock, manager._lock:
        thread = threading.Thread(target=query, daemon=True)
        thread.start()
        completed_while_writer_locked = done.wait(1)
    thread.join(3)
    assert not errors
    assert completed_while_writer_locked


def test_capacity_single_pass_separates_database_backup_and_temporary(tmp_path, monkeypatch):
    monkeypatch.setenv('PPTX_FINDER_DATA_DIR', str(tmp_path/'data'))
    root = vault.vault_dir()
    (root/'versions.db').write_bytes(b'd'*7)
    (root/'versions.db-wal').write_bytes(b'w'*11)
    for name, size in [('backups/b.db', 13), ('_tmp/a.pptx',17), ('_objects/a.z',19)]:
        path = root/name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(b'x'*size)
    result = capacity.usage()
    assert result['database_bytes'] == 18
    assert result['budget_relevant_bytes'] == 19
    assert result['saved_bytes'] == 50
    assert result['temporary_bytes'] == 17
    assert result['total_bytes'] == 67


@pytest.mark.parametrize('relocation', ['switch_vault_dir', 'migrate_vault_dir'])
def test_detail_readers_share_connections_but_relocation_waits_for_handles(manager, tmp_path, relocation):
    entered = threading.Event()
    release = threading.Event()
    switched = threading.Event()
    errors = []
    def reader():
        try:
            with manager._detail_connection() as conn:
                assert conn.execute('PRAGMA query_only').fetchone()[0] == 1
                with pytest.raises(Exception, match='readonly'):
                    conn.execute("INSERT INTO vault_meta VALUES('read-test','forbidden')")
                entered.set()
                release.wait(3)
        except BaseException as exc:
            errors.append(exc)
    def relocate():
        try:
            getattr(manager, relocation)(tmp_path/'another-vault')
            switched.set()
        except BaseException as exc:
            errors.append(exc)
    first = threading.Thread(target=reader, daemon=True)
    first.start()
    assert entered.wait(2)
    # A second reader must not wait for the first reader's lifetime.
    assert manager.summary_stats()['managed_docs'] == 0
    moving = threading.Thread(target=relocate, daemon=True)
    moving.start()
    assert not switched.wait(.1)
    release.set()
    first.join(3)
    moving.join(3)
    assert not errors
    assert switched.is_set()
    assert manager._detail_readers == 0


def test_failed_detail_query_releases_reader_before_relocation(manager, monkeypatch, tmp_path):
    original = store.summary_stats
    def fail(conn):
        raise ValueError('query-failed')
    monkeypatch.setattr(store, 'summary_stats', fail)
    with pytest.raises(ValueError, match='query-failed'):
        manager.summary_stats()
    assert manager._detail_readers == 0
    # Opening/validation of the new vault calls the same summary method.
    monkeypatch.setattr(store, 'summary_stats', original)
    manager.switch_vault_dir(tmp_path/'after-failure')


@pytest.mark.parametrize('limit', [1, 7, 200])
def test_history_limit_keeps_newest_rows_ties_and_orphan_semantics(manager, limit):
    conn = manager._conn
    for i in range(2):
        conn.execute('INSERT INTO managed_docs(doc_id,path) VALUES(?,?)',
                     (f'd{i}',f'C:/work/{i}.pptx'))
    for i in range(30):
        conn.execute('INSERT INTO versions(version_id,doc_id,ts) VALUES(?,?,?)',
                     (f'v{i}',f'd{i%3}',float(i//8)))
        conn.execute('INSERT INTO version_pages_fts(content,doc_id,version_id,page_no) VALUES(?,?,?,?)',
                     ('needle',f'd{i%3}',f'v{i}',i+1))
    conn.commit()
    old = conn.execute('''SELECT f.doc_id,f.version_id,f.page_no,d.path AS doc_path,
        v.ts,v.health,v.health_error FROM version_pages_fts f
        LEFT JOIN managed_docs d ON d.doc_id=f.doc_id
        LEFT JOIN versions v ON v.version_id=f.version_id
        WHERE version_pages_fts MATCH ? ORDER BY v.ts DESC,f.rowid DESC LIMIT ?''',
        ('needle',limit)).fetchall()
    expected=[dict(doc_id=r['doc_id'],version_id=r['version_id'],page_no=r['page_no'],
        doc_path=r['doc_path'],ts=r['ts'] or 0,health=r['health'] or 'ok',
        health_error=r['health_error'] or '') for r in old if r['doc_path']]
    actual = manager.search_history_details('needle',limit=limit)
    assert actual['total'] == 30
    assert actual['rows'] == expected
