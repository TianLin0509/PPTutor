"""大库清理分小批删：不挡存盘，也绝不删到新版本刚用上的零件。"""
import threading
import time

import fixtures_gen as fx
import pytest

from pptx_finder.versioning import vault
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
    sweep = vault.plan_unedited_sweep(manager._conn, rows)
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


def test_unreadable_new_version_stops_the_sweep(manager, tmp_path):
    old = deck(tmp_path / "旧.pptx", "甲")
    manager.snapshot_now(old)
    sweep = _sweep_for(manager, old)
    before = objects()
    other = deck(tmp_path / "别的.pptx", "乙")
    vid = manager.snapshot_now(other)
    doc_id = manager.get_version(vid)["doc_id"]
    (vault.vault_dir() / doc_id / "versions" / f"{vid}.json").write_text("坏", encoding="utf-8")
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
    sweep = vault.plan_unedited_sweep(manager._conn, rows)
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
