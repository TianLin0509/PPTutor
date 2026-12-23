"""容量上限是软的：到线了在后台腾地方，保存永远照样留版。用隔离版本库。"""
import os
import zipfile

import fixtures_gen as fx
import pytest

from pptx_finder import config
from pptx_finder.versioning import store, vault, capacity
from pptx_finder.versioning.manager import VersionManager


@pytest.fixture(autouse=True)
def isolated(monkeypatch, tmp_path):
    monkeypatch.setenv('PPTX_FINDER_DATA_DIR', str(tmp_path/'data'))


def deck(path, text, media_bytes=0):
    fx.make_pptx(path, [{'body': text}])
    if media_bytes:
        with zipfile.ZipFile(path, 'a') as archive:
            archive.writestr('ppt/media/capacity-test.bin', os.urandom(media_bytes))
    return str(path)


def test_saving_over_the_limit_still_keeps_the_new_version(tmp_path):
    """旧实现到线就拒收：真实机器上两个月一版都没留下。"""
    manager=VersionManager()
    try:
        path=deck(tmp_path/'demo.pptx', 'old recoverable content')
        old=manager.snapshot_now(path)
        config.set_vault_max_mb(1)
        new=manager.snapshot_now(deck(tmp_path/'demo.pptx', 'new oversized content', 2*1024*1024))
        assert new and store.get_doc_by_path(manager._conn,path)['latest_version_id']==new
        output=tmp_path/'recovered.pptx'
        assert manager.export(path,old,str(output)) and output.stat().st_size
    finally:manager.stop()


def test_saving_never_counts_the_whole_vault(tmp_path, monkeypatch):
    """保存路径上不许盘点：33 万个小文件数一遍要占满一个核十几秒。"""
    manager=VersionManager()
    try:
        config.set_vault_max_mb(1)
        monkeypatch.setattr(capacity,'usage',lambda *a,**k:pytest.fail('保存时盘点了整个版本库'))
        for index in range(3):
            assert manager.snapshot_now(deck(tmp_path/'demo.pptx',f'v{index}',1024*1024))
    finally:manager.stop()


def test_usage_counts_database_and_migration_backups_but_lists_tmp_separately(tmp_path):
    root=vault.vault_dir()
    (root/'versions.db').write_bytes(b'db'*101)
    (root/'backups').mkdir()
    (root/'backups'/'saved.db').write_bytes(b'b'*303)
    (root/'_tmp').mkdir()
    (root/'_tmp'/'active.pptx').write_bytes(b't'*404)
    state=capacity.usage()
    assert state['saved_bytes']==505
    assert state['temporary_bytes']==404
    assert state['total_bytes']==909


def test_unreadable_usage_is_not_treated_as_empty(monkeypatch):
    root=vault.vault_dir()
    def unreadable(*args, **kwargs):raise PermissionError('quota-test-denied')
    monkeypatch.setattr(capacity.os,'scandir',unreadable)
    with pytest.raises(PermissionError,match='quota-test-denied'):
        capacity.usage()


def test_configuration_applies_immediately_and_preserves_latest_recovery_point(tmp_path):
    manager=VersionManager()
    try:
        config.set_vault_max_mb(0)
        path=deck(tmp_path/'demo.pptx','old-large',2*1024*1024)
        older=manager.snapshot_now(path)
        newest=manager.snapshot_now(deck(tmp_path/'demo.pptx','latest-small'))
        state=manager.set_storage_limit(1)
        assert config.get_vault_max_mb()==1
        assert state['saved_bytes']<1024*1024
        assert not state['over_limit']
        assert store.get_version(manager._conn,older) is None
        assert store.get_version(manager._conn,newest) is not None
        output=tmp_path/'latest-export.pptx'
        assert manager.export(path,newest,str(output))
        assert vault.file_hash(str(output))==vault.file_hash(path)
    finally:manager.stop()


def test_last_copy_of_a_changed_deck_survives_the_limit(tmp_path):
    manager=VersionManager()
    try:
        path=deck(tmp_path/'demo.pptx','only-baseline',2*1024*1024)
        old=manager.snapshot_now(path)
        deck(tmp_path/'demo.pptx','changed elsewhere')      # 原件已经不是那一版了
        state=manager.set_storage_limit(1)
        assert state['over_limit'] and state['evicted_versions']==0
        assert manager.export(path,old,str(tmp_path/'export.pptx'))
    finally:manager.stop()


def test_pure_duplicates_are_reclaimed_before_real_history(tmp_path):
    """孤版 + 原件在旁边没动过 = 纯重复，先腾它；改过的稿子一版不动。"""
    manager=VersionManager()
    try:
        config.set_vault_max_mb(0)
        edited=tmp_path/'edited.pptx'
        history=[manager.snapshot_now(deck(edited,f'v{i}',600*1024)) for i in range(2)]
        received=[manager.snapshot_now(deck(tmp_path/f'received-{i}.pptx',f'mail {i}',1024*1024)) for i in range(3)]
        state=manager.set_storage_limit(2)
        assert not state['over_limit']
        assert all(store.get_version(manager._conn,v) for v in history)
        assert not all(store.get_version(manager._conn,v) for v in received)
    finally:manager.stop()


def test_quota_uses_physical_growth_instead_of_large_shared_source_size(tmp_path):
    manager=VersionManager()
    try:
        config.set_vault_max_mb(3)
        first=deck(tmp_path/'first.pptx','shared-media',2*1024*1024)
        assert manager.snapshot_now(first)
        second=deck(tmp_path/'second.pptx','different-text-shared-media')
        with zipfile.ZipFile(first) as original:
            shared=original.read('ppt/media/capacity-test.bin')
        with zipfile.ZipFile(second,'a') as target:
            target.writestr('ppt/media/capacity-test.bin',shared)
        assert manager.snapshot_now(second)
        assert manager.storage_status()['saved_bytes']<3*1024*1024
        assert len(list(manager._conn.execute('SELECT version_id FROM versions')))==2
    finally:manager.stop()


def test_switch_to_new_location_keeps_previous_library(tmp_path):
    manager=VersionManager()
    try:
        old=manager.snapshot_now(deck(tmp_path/'old.pptx','previous-library'))
        source=vault.vault_dir()
        dest=tmp_path/'different-vault'
        manager.switch_vault_dir(dest,config_value=str(dest))
        assert manager.storage_status()['directory']==str(dest)
        assert store.get_version(manager._conn,old) is None
        assert (source/'versions.db').is_file()
        assert manager.snapshot_now(deck(tmp_path/'new.pptx','new-library'))
        manager.switch_vault_dir(source,config_value=str(source))
        assert store.get_version(manager._conn,old) is not None
    finally:manager.stop()


def test_migration_preserves_content_hash(tmp_path):
    manager=VersionManager()
    try:
        path=deck(tmp_path/'demo.pptx','migrate-me')
        old=manager.snapshot_now(path)
        expected=vault.file_hash(path)
        dest=tmp_path/'moved-vault'
        manager.migrate_vault_dir(dest,config_value=str(dest))
        assert config.get_version_vault_dir()==str(dest)
        assert manager.storage_status()['directory']==str(dest)
        output=tmp_path/'recovered.pptx'
        assert manager.export(path,old,str(output))
        assert vault.file_hash(str(output))==expected
    finally:manager.stop()


def test_full_disk_does_not_overwrite_current_file_without_pre_restore_copy(tmp_path,monkeypatch):
    manager=VersionManager()
    try:
        path=deck(tmp_path/'demo.pptx','recoverable-old')
        old=manager.snapshot_now(path)
        deck(tmp_path/'demo.pptx','current-unsaved')
        before=(tmp_path/'demo.pptx').read_bytes()
        monkeypatch.setattr(capacity,'disk_free',lambda *a:1024)
        monkeypatch.setattr('pptx_finder.versioning.manager.actions.presentation_open_state',lambda *a:False)
        assert not manager.restore_to(path,old)
        assert '未覆盖' in manager.last_restore_error()
        assert (tmp_path/'demo.pptx').read_bytes()==before
    finally:manager.stop()


def test_nearly_full_disk_is_the_only_reason_to_refuse(tmp_path,monkeypatch):
    notifications=[]
    manager=VersionManager(on_snapshot=lambda *a:notifications.append(a))
    try:
        monkeypatch.setattr(capacity,'disk_free',lambda *a:200*1024*1024)
        with pytest.raises(vault.VaultCapacityError,match='磁盘只剩'):
            manager.snapshot_now(deck(tmp_path/'demo.pptx','text'))
        assert notifications==[]
        monkeypatch.setattr(capacity,'disk_free',lambda *a:None)   # 问不出剩余空间就照常留
        assert manager.snapshot_now(str(tmp_path/'demo.pptx'))
    finally:manager.stop()


def test_crossing_the_limit_wakes_the_background_once(tmp_path,monkeypatch):
    manager=VersionManager()
    try:
        manager.storage_status()
        config.set_vault_max_mb(1)
        manager.snapshot_now(deck(tmp_path/'demo.pptx','big',2*1024*1024))
        assert manager._vault_maintenance_wake.is_set()
        calls=[]
        monkeypatch.setattr(manager,'apply_storage_limit',lambda *_a:calls.append(True) or {})
        manager._reclaim_if_over_limit()
        manager._reclaim_if_over_limit()                    # 腾不出来也不许连着重试
        assert calls==[True]
    finally:manager.stop()


def test_database_free_pages_are_reclaimed_before_evicting_recoverable_history(tmp_path):
    manager=VersionManager()
    try:
        versions=[]
        for index in range(3):
            versions.append(manager.snapshot_now(deck(tmp_path/'demo.pptx',f'version-{index}',1024*1024)))
        manager._conn.execute('CREATE TABLE capacity_test_big (payload BLOB)')
        manager._conn.execute('INSERT INTO capacity_test_big VALUES (zeroblob(?))',(80*1024*1024,))
        manager._conn.commit()
        manager._conn.execute('DELETE FROM capacity_test_big')
        manager._conn.commit()
        before=manager.storage_status()['saved_bytes']
        assert before>82*1024*1024
        state=manager.set_storage_limit(82)
        assert state['saved_bytes']<82*1024*1024
        assert all(store.get_version(manager._conn,version) is not None for version in versions)
        assert state['evicted_versions']==0
    finally:manager.stop()


def test_failed_database_hygiene_does_not_sacrifice_healthy_history(tmp_path,monkeypatch):
    manager=VersionManager()
    try:
        versions=[manager.snapshot_now(deck(tmp_path/'demo.pptx',f'old-{index}',1024*1024))
                  for index in range(3)]
        monkeypatch.setattr(vault,'maintain_db',lambda *a,**kw:{'error':'database busy'})
        state=manager.set_storage_limit(1)
        assert state['over_limit'] and 'database busy' in state['last_error']
        assert state['evicted_versions']==0
        assert all(store.get_version(manager._conn,version) for version in versions)
    finally:manager.stop()


def test_reclaim_drops_oldest_history_and_keeps_newest(tmp_path):
    config.set_vault_max_mb(0)
    manager=VersionManager()
    try:
        path=str(tmp_path/'rotation.pptx')
        older=[]
        for index in range(3):
            older.append(manager.snapshot_now(deck(tmp_path/'rotation.pptx',f'old-{index}',512*1024)))
        config.set_vault_max_mb(2)
        new=manager.snapshot_now(deck(tmp_path/'rotation.pptx','new',900*1024))
        assert new
        manager.apply_storage_limit()
        assert store.get_version(manager._conn,older[-1]) is not None
        assert store.get_version(manager._conn,new) is not None
        assert store.get_version(manager._conn,older[0]) is None
        assert manager.storage_status()['saved_bytes']<=2*1024*1024
    finally:manager.stop()
