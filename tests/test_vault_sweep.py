"""大库清理分小批删：不挡存盘，也绝不删到新版本刚用上的零件。"""
import threading
import time

import fixtures_gen as fx
import pytest

from pptx_finder.versioning import store, vault
from pptx_finder.versioning.manager import VersionManager


@pytest.fixture
def manager(tmp_path, monkeypatch):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "data"))
    mgr = VersionManager()
    yield mgr
    mgr.stop()


def deck(path, *pages):
    fx.make_pptx(path, [{"body": text} for text in pages])
    return str(path)


def objects():
    return {p.name for p in vault._global_objects_dir().iterdir()}


def _sweep_for(manager, path):
    """把这份稿子的留底删掉，返回待删名单（还没真正删文件）。"""
    rows = [r for r in vault.unedited_versions(manager._conn) if r["path"] == path]
    assert len(rows) == 1
    sweep = manager._plan_sweep({r["version_id"] for r in rows})[0]
    with manager._lock:
        assert vault.drop_unedited_docs(manager._conn, rows, sweep) == 1
    return sweep


def test_parts_reused_by_a_save_between_batches_survive(manager, tmp_path):
    old = deck(tmp_path / "旧.pptx", "一样的内容")
    assert manager.snapshot_now(old)
    before = objects()
    sweep = _sweep_for(manager, old)
    assert sweep.items and objects() == before            # 名单有了，文件还都在
    twin = tmp_path / "新.pptx"
    twin.write_bytes((tmp_path / "旧.pptx").read_bytes())
    vid = manager.snapshot_now(str(twin))                 # 两批之间又存了一份，零件全部复用
    assert vid
    with manager._lock:
        assert sweep.step(manager._conn, 30.0)
    out = tmp_path / "还原.pptx"
    assert manager.export(str(twin), vid, str(out))
    assert vault.file_hash(str(out)) == vault.file_hash(str(twin))


@pytest.mark.parametrize("broken", ["坏", "{}", '{"mode": "dedup", "parts": null}'])
def test_unreadable_new_version_stops_the_sweep(manager, tmp_path, broken):
    old = deck(tmp_path / "旧.pptx", "甲")
    manager.snapshot_now(old)
    sweep = _sweep_for(manager, old)
    before = objects()
    other = deck(tmp_path / "别的.pptx", "乙")
    vid = manager.snapshot_now(other)
    doc_id = manager.get_version(vid)["doc_id"]
    (vault.vault_dir() / doc_id / "versions" / f"{vid}.json").write_text(broken, encoding="utf-8")
    with manager._lock:
        assert sweep.step(manager._conn, 30.0)            # 说不清就收手
    assert before <= objects()


def test_saves_get_through_while_cleaning(manager, tmp_path, monkeypatch):
    """旧实现删文件全程占锁：清理多久，存盘就卡多久。"""
    for i in range(6):
        manager.snapshot_now(deck(tmp_path / f"旧{i}.pptx", f"内容{i}", f"第二页{i}"))
    real = vault._unlink_with_retry
    monkeypatch.setattr(vault, "_unlink_with_retry", lambda p: (time.sleep(0.02), real(p))[1])
    rows = vault.unedited_versions(manager._conn)
    live = deck(tmp_path / "正在改.pptx", "改")
    cleaning = threading.Thread(target=manager._drop_unedited, args=(rows,))
    cleaning.start()
    time.sleep(0.3)
    assert cleaning.is_alive()
    began = time.monotonic()
    assert manager.snapshot_now(live)
    waited, busy = time.monotonic() - began, cleaning.is_alive()
    cleaning.join(60)
    assert busy and waited < 2.0
    assert not vault.unedited_versions(manager._conn) or len(vault.unedited_versions(manager._conn)) == 1


def test_deck_edited_after_the_analysis_is_left_alone(manager, tmp_path):
    """分析时还没改，动手删之前用户存了一版：这份稿子和它的零件都得留着。"""
    path = deck(tmp_path / "稿.pptx", "甲", "乙")
    first = manager.snapshot_now(path)
    rows = vault.unedited_versions(manager._conn)
    sweep = manager._plan_sweep({r["version_id"] for r in rows})[0]
    assert sweep.items
    deck(path, "甲", "改过")
    second = manager.snapshot_now(path)
    with manager._lock:
        assert vault.drop_unedited_docs(manager._conn, rows, sweep) == 0
        assert sweep.step(manager._conn, 30.0)
    for vid in (first, second):
        out = tmp_path / f"{vid}.pptx"
        assert manager.export(path, vid, str(out))
        assert vault.file_hash(str(out)) == manager.get_version(vid)["content_hash"]


def test_version_saved_in_the_middle_of_the_analysis_survives(manager, tmp_path, monkeypatch):
    """压测抓到的：分析读完版本清单、还没列目录时存进来一版，它的清单文件会被当成无主文件。"""
    old = deck(tmp_path / "旧.pptx", "旧内容")
    manager.snapshot_now(old)
    live = deck(tmp_path / "正在改.pptx", "新内容")
    rows = vault.unedited_versions(manager._conn)
    scan, saved = vault._scan_global_objects, []

    def scan_after_a_save():
        if not saved:
            saved.append(manager.snapshot_now(live))
        return scan()
    monkeypatch.setattr(vault, "_scan_global_objects", scan_after_a_save)
    assert manager._drop_unedited(rows)["docs"] == 1
    assert saved[0]
    out = tmp_path / "还原.pptx"
    assert manager.export(live, saved[0], str(out))
    assert vault.collect_garbage(manager._conn)["errors"] == 0


def test_restored_deck_does_not_recompress_media(manager, tmp_path):
    """大稿子换版本慢，几乎全花在把图片视频再压一遍；文字部分照样压缩。"""
    import zipfile
    path = deck(tmp_path / "稿.pptx", "正文")
    with zipfile.ZipFile(path, "a") as package:
        package.writestr("ppt/media/photo.jpg", b"\x01\x02" * 5000)
    vid = manager.snapshot_now(path)
    out = tmp_path / "还原.pptx"
    assert manager.export(path, vid, str(out))
    with zipfile.ZipFile(out) as package:
        kinds = {i.filename: i.compress_type for i in package.infolist()}
    assert kinds["ppt/media/photo.jpg"] == zipfile.ZIP_STORED
    assert kinds["ppt/slides/slide1.xml"] == zipfile.ZIP_DEFLATED
    assert vault.file_hash(str(out)) == vault.file_hash(path)


# ---------- 审查查出的误删路径 ----------

def test_original_found_again_under_a_new_name_is_not_dropped(manager, tmp_path):
    """分析时原件不见了，动手前又找回来改了名：旧路径上还是空的，但这份稿子是活的。"""
    path = tmp_path / "旧名.pptx"
    deck(path, "甲")
    vid = manager.snapshot_now(str(path))
    hidden = tmp_path / "别处"
    path.rename(hidden)
    rows = vault.unedited_versions(manager._conn)
    assert rows and rows[0]["missing"]
    sweep = manager._plan_sweep({r["version_id"] for r in rows})[0]
    renamed = tmp_path / "新名.pptx"
    hidden.rename(renamed)
    manager.move_path(str(path), str(renamed))
    with manager._lock:
        assert vault.drop_unedited_docs(manager._conn, rows, sweep) == 0
        sweep.step(manager._conn, 30.0)
    assert manager.export(str(renamed), vid, str(tmp_path / "出.pptx"))


def test_failed_location_write_stops_the_switch(manager, tmp_path, monkeypatch):
    from pptx_finder import config
    path = deck(tmp_path / "稿.pptx", "甲")
    vid = manager.snapshot_now(path)
    real = config._atomic_write_json

    def full_disk(*_a, **_k):
        raise OSError("磁盘满")
    monkeypatch.setattr(config, "_atomic_write_json", full_disk)
    with pytest.raises(OSError):
        manager.switch_vault_dir(tmp_path / "新库")
    monkeypatch.setattr(config, "_atomic_write_json", real)
    assert manager.get_version(vid) is not None           # 还连着原来的库


def test_nothing_is_collected_when_database_and_folder_differ(manager, tmp_path):
    """库连错了位置：数据库里一版都没有，目录里全是别的库的活文件。"""
    from pptx_finder.versioning import store
    manager.snapshot_now(deck(tmp_path / "稿.pptx", "甲"))
    before = objects()
    (tmp_path / "别的库").mkdir()
    other = store.connect(tmp_path / "别的库" / "versions.db")
    store.init_db(other)
    try:
        assert vault.collect_garbage(other, dry_run=False)["aborted"]
        assert objects() == before
        assert vault.GarbageSweep(other).step(other, 1.0)
    finally:
        other.close()


def test_parent_deck_is_kept_while_a_copy_still_leans_on_it(manager, tmp_path):
    """原稿删了满 30 天，但另存出来的那份还在用，它早先的历史存在原稿名下。"""
    parent = tmp_path / "原稿.pptx"
    deck(parent, "一")
    manager.snapshot_now(str(parent))
    deck(parent, "二")
    manager.snapshot_now(str(parent))
    child = tmp_path / "副本.pptx"
    child.write_bytes(parent.read_bytes())
    manager.snapshot_now(str(child))
    assert len(manager.list_versions_details(str(child))) >= 2
    parent.unlink()
    drive = [str(tmp_path)[:3]]
    ghosts = vault.list_ghost_docs(manager._conn, fixed_roots=drive)
    assert ghosts == []
    child.unlink()                                       # 两份都不在了才轮到清
    assert len(vault.list_ghost_docs(manager._conn, fixed_roots=drive)) == 2


@pytest.mark.parametrize("batched", [True, False])
def test_files_of_another_vault_are_never_listed(manager, tmp_path, monkeypatch, batched):
    """扫描途中设置短暂读不出、退回默认位置：那边的零件按本库看全是没人用的，但不能删。"""
    other = tmp_path / "另一个库"
    theirs = other / "_objects" / ("a" * 16)
    theirs.parent.mkdir(parents=True)
    theirs.write_bytes(b"x")
    here, scan = vault.vault_dir, vault._scan_global_objects

    def flicker():
        with monkeypatch.context() as patch:
            patch.setattr(vault, "vault_dir", lambda: other)
            return scan()

    monkeypatch.setattr(vault, "_scan_global_objects", flicker)
    assert ("a" * 16) in flicker()[0] and vault.vault_dir is here
    with manager._lock:
        sweep = vault.GarbageSweep(manager._conn) if batched else None
        vault.collect_garbage(manager._conn, dry_run=False, sweep=sweep)
        assert sweep is None or sweep.step(manager._conn, 30.0)
    assert theirs.is_file()


def test_version_evicted_in_the_middle_of_the_analysis_is_not_corruption(manager, tmp_path, monkeypatch):
    """分析途中别的稿子正常腾掉一个旧版：清理照常做完，不报「备份对不上」。"""
    old = deck(tmp_path / "旧.pptx", "旧内容")
    manager.snapshot_now(old)
    busy = deck(tmp_path / "常改.pptx", "一")
    first = manager.snapshot_now(busy)
    deck(busy, "二")
    manager.snapshot_now(busy)
    rows = [r for r in vault.unedited_versions(manager._conn) if r["path"] == old]
    scan, evicted = vault._scan_global_objects, []

    def scan_after_an_eviction():
        if not evicted:
            evicted.append(first)
            with manager._lock:
                doc_id = manager.get_version(first)["doc_id"]
                store.delete_version(manager._conn, first)
                manager._conn.commit()
                vault.delete_version_artifacts(doc_id, first)
        return scan()
    monkeypatch.setattr(vault, "_scan_global_objects", scan_after_an_eviction)
    result = manager._drop_unedited(rows)
    assert evicted and result == {"docs": 1, "aborted": False}
    assert vault.collect_garbage(manager._conn)["errors"] == 0


def test_limit_change_waits_for_other_maintenance(manager):
    """改上限会触发清理：别的维护还在跑、或正在切换存放位置时要排队。"""
    done = threading.Event()
    worker = threading.Thread(target=lambda: (manager.apply_storage_limit(), done.set()))
    with manager._vault_maintenance_lock:
        worker.start()
        assert not done.wait(0.5)
    assert done.wait(10)
    worker.join()


def test_weekly_cleanup_cut_short_by_exit_is_done_again_next_time(manager, tmp_path):
    """清到一半退出程序：不能记成「这周做过了」，否则剩下的要多占一周地方。"""
    manager.snapshot_now(deck(tmp_path / "稿.pptx", "甲"))
    orphan = vault._global_objects_dir() / ("b" * 16)
    orphan.write_bytes(b"x")
    manager._vault_maintenance_stop.set()
    manager.run_vault_maintenance()
    key = "vault_heavy_maintenance_last_success"
    assert orphan.is_file() and store.get_meta(manager._conn, key, "0") == "0"
    manager._vault_maintenance_stop.clear()
    manager.run_vault_maintenance()
    assert not orphan.exists() and float(store.get_meta(manager._conn, key, "0")) > 0
