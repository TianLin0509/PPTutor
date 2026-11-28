"""Review regressions: consistent version metadata and first-use diagnostics."""
from types import SimpleNamespace

import pytest

from pptx_finder.versioning import store
from pptx_finder.versioning.manager import VersionManager
from test_m6_followup_vault import manager


def test_version_path_and_details_share_a_snapshot_during_gc(manager, monkeypatch):
    path = 'C:/review/consistent.pptx'
    store.upsert_doc(manager._conn, 'doc', path, 1)
    manager._conn.execute("INSERT INTO versions(version_id,doc_id,ts) VALUES('v1','doc',1)")
    manager._conn.commit()
    original = manager._doc_id_for_path_on_conn
    def collect_after_lookup(conn, selected_path):
        doc_id = original(conn, selected_path)
        manager._conn.execute("DELETE FROM versions WHERE version_id='v1'")
        manager._conn.commit()
        return doc_id
    monkeypatch.setattr(manager, '_doc_id_for_path_on_conn', collect_after_lookup)
    result = manager.list_versions_details(path)
    assert [row['version_id'] for row in result] == ['v1']
    assert manager._conn.execute('SELECT count(*) FROM versions').fetchone()[0] == 0
    monkeypatch.setattr(manager, '_doc_id_for_path_on_conn', original)
    assert manager.list_versions_details(path) == []


def test_version_details_do_not_commit_an_injected_callers_transaction():
    conn = store.connect(':memory:')
    instance = VersionManager(conn=conn)
    try:
        path = 'C:/review/pending.pptx'
        store.upsert_doc(conn, 'doc', path, 1)
        conn.execute("INSERT INTO versions(version_id,doc_id,ts) VALUES('v1','doc',1)")
        assert conn.in_transaction
        assert len(instance.list_versions_details(path)) == 1
        assert conn.in_transaction
        conn.rollback()
        assert conn.execute('SELECT count(*) FROM versions').fetchone()[0] == 0
    finally:
        instance.stop()
        conn.close()


@pytest.mark.parametrize('empty_file', [False, True])
def test_settings_diagnostics_explains_an_uninitialized_index(tmp_path, monkeypatch, empty_file):
    from pptx_finder import imgtext_ocr
    from pptx_finder.ui import settings_dialog as module
    path = tmp_path/'missing.db'
    if empty_file:
        path.touch()
    monkeypatch.setattr(module, 'db_path', lambda: path)
    monkeypatch.setattr(module, '_read_autostart_status_off_ui', lambda: (False, ''))
    monkeypatch.setattr(module, 'get_version_management_enabled', lambda: False)
    monkeypatch.setattr(imgtext_ocr, 'self_test', lambda: 'imgtext_ocr: skipped')
    result = module.SettingsDialog._build_diagnostics_payload(SimpleNamespace(_mgr=None), [])
    line = next(line for line in result['lines'] if line.startswith('index:'))
    assert '索引尚未建立' in line
    assert 'OperationalError' not in line
    assert path.exists() is empty_file
