"""历史版本只为真正编辑过的稿子而留；打开没改不留痕；越旧越稀。"""
import os
import time

import fixtures_gen as fx
import pytest

from pptx_finder.versioning import editing, vault
from pptx_finder.versioning.manager import VersionManager
from pptx_finder.versioning.watcher import _Handler


@pytest.fixture(autouse=True)
def isolated(monkeypatch, tmp_path):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "data"))


@pytest.fixture
def manager():
    mgr = VersionManager()
    yield mgr
    mgr.stop()


def deck(path, *pages):
    fx.make_pptx(path, [{"body": text} for text in pages])
    return str(path)


def opened(path):
    lock = editing.lock_path(str(path))
    with open(lock, "wb") as f:
        f.write(b"x")
    return lock


def summaries(manager, path):
    return [v["changed"] for v in manager.list_versions_details(str(path))]


def test_received_or_downloaded_decks_are_not_kept(manager, tmp_path):
    path = deck(tmp_path / "收到的附件.pptx", "正文")
    assert manager.document_saved(path) is None
    assert manager.list_versions_details(path) == []
    assert not list((vault.vault_dir()).glob("objects/*/*"))


def test_first_save_keeps_both_the_original_and_the_edit(manager, tmp_path):
    path = deck(tmp_path / "方案.pptx", "原样", "第二页")
    original = vault.file_hash(path)
    opened(path)
    manager.document_opened(path)
    deck(tmp_path / "方案.pptx", "原样", "改过的第二页")
    assert manager.document_saved(path)
    versions = manager.list_versions_details(path)
    assert summaries(manager, path) == ["改了第 2 页", "打开时的样子"]
    assert versions[0]["first_page"] == 2
    out = tmp_path / "找回.pptx"
    assert manager.export(path, versions[-1]["version_id"], str(out))
    assert vault.file_hash(str(out)) == original


def test_opening_without_saving_leaves_nothing_behind(manager, tmp_path):
    path = deck(tmp_path / "只看看.pptx", "正文")
    lock = opened(path)
    manager.document_opened(path)
    tmp = vault.vault_dir() / "_tmp"
    assert list(tmp.glob("*.pptx"))
    os.unlink(lock)
    manager._sessions._clock = lambda: time.monotonic() + 1
    manager._sessions.sweep()
    manager._sessions._clock = lambda: time.monotonic() + editing.GRACE_SEC + 5
    assert manager._sessions.sweep() == 0
    assert not list(tmp.glob("*.pptx"))
    assert manager.list_versions_details(path) == []


def test_save_and_close_is_still_an_edit(manager, tmp_path):
    """「保存并关闭」：保存事件经过防抖才到，那时占用标记已经没了。"""
    path = deck(tmp_path / "快.pptx", "原样")
    lock = opened(path)
    manager.document_opened(path)
    deck(tmp_path / "快.pptx", "改后")
    os.unlink(lock)
    assert manager.document_saved(path)
    assert len(manager.list_versions_details(path)) == 2


def test_reopening_catches_a_change_made_while_we_were_not_running(manager, tmp_path):
    path = deck(tmp_path / "离线改.pptx", "一")
    opened(path)
    manager.document_opened(path)
    deck(tmp_path / "离线改.pptx", "二")
    manager.document_saved(path)
    manager._sessions.stop()
    manager._sessions.resume()
    deck(tmp_path / "离线改.pptx", "三")
    later = time.time() + 30
    os.utime(path, (later, later))
    manager.document_opened(path)
    assert len(manager.list_versions_details(path)) == 3


def test_encrypted_decks_are_kept_whole_and_restorable(manager, tmp_path):
    path = tmp_path / "加密.pptx"
    first = b"\xd0\xcf\x11\xe0" + os.urandom(4000)
    path.write_bytes(first)
    opened(path)
    manager.document_opened(str(path))
    path.write_bytes(b"\xd0\xcf\x11\xe0" + os.urandom(5000))
    assert manager.document_saved(str(path))
    oldest = manager.list_versions_details(str(path))[-1]
    out = tmp_path / "out.pptx"
    assert manager.export(str(path), oldest["version_id"], str(out))
    assert out.read_bytes() == first


def test_thin_keeps_recent_saves_and_spreads_old_ones():
    now = 1_800_000_000.0
    recent = [(f"r{i}", now - i * 600) for i in range(20)]                    # 今天每 10 分钟一版
    week = [(f"w{i}", now - 2 * editing.DAY - i * 600) for i in range(30)]    # 两天前连存 5 小时
    old = [(f"o{i}", now - 100 * editing.DAY - i * 3600) for i in range(24)]  # 三个月前一天之内
    keep = editing.thin(recent + week + old, now=now)
    assert {vid for vid, _ in recent} <= keep
    assert 5 <= len([v for v in keep if v.startswith("w")]) <= 6
    assert len([v for v in keep if v.startswith("o")]) <= 3
    assert "o23" in keep                                                      # 第一版永远留
    assert len(editing.thin(recent, now=now, limit=5)) == 5


def test_autosave_burst_does_not_push_out_last_week():
    now = 1_800_000_000.0
    burst = [(f"a{i}", now - i * 10) for i in range(300)]                      # 自动保存：10 秒一次
    days = [(f"d{i}", now - (i + 2) * editing.DAY) for i in range(5)]
    keep = editing.thin(burst + days, now=now, limit=100)
    assert len(keep) == 100 and {vid for vid, _ in days} <= keep and "a0" in keep


def test_lock_file_events_report_the_document_not_the_lock(tmp_path):
    path = deck(tmp_path / "稿子.pptx", "正文")
    lock = opened(path)
    seen, saved = [], []
    handler = _Handler(saved.append, roots=[str(tmp_path)], on_opened=seen.append)
    assert handler.skip_path(lock) is True
    assert handler.skip_path(lock) is True          # 同一次打开的重复事件
    deadline = time.monotonic() + 3
    while not seen and time.monotonic() < deadline:
        time.sleep(0.01)
    assert [os.path.normcase(p) for p in seen] == [os.path.normcase(path)]
    os.unlink(lock)
    handler._opened_at.clear()
    assert handler.skip_path(lock) is True          # 关闭时的删除事件不算打开
    time.sleep(0.05)
    assert len(seen) == 1 and saved == []
    handler.stop()


def test_starting_the_service_neither_scans_nor_counts(manager, monkeypatch):
    import threading

    from pptx_finder.versioning import capacity
    monkeypatch.setattr(capacity, "usage", lambda *a, **k: pytest.fail("启动时盘点了版本库"))
    monkeypatch.setattr(os, "scandir", lambda *a, **k: pytest.fail("启动时扫描了目录"))
    monkeypatch.setattr("pptx_finder.actions.open_document_paths", lambda: [])
    manager.start(watch=False)
    names = {t.name for t in threading.enumerate()}
    assert "PptDoctor-VersionReconcile" not in names


# ---------- 时间线、换版本、清理 ----------

def edited(manager, path, *texts):
    for text in texts:
        deck(path, text)
        manager.snapshot_now(str(path))
    return [v["version_id"] for v in manager.list_versions_details(str(path))]


def test_history_marks_what_is_on_disk_now(manager, tmp_path):
    path = tmp_path / "稿.pptx"
    ids = edited(manager, path, "一", "二")
    state = manager.history(str(path))
    assert state["current_id"] == ids[0] and state["exists"]
    os.utime(path, (time.time() + 60,) * 2)          # 只动了时间，内容没变
    assert manager.history(str(path))["current_id"] == ids[0]
    deck(path, "没留过版的改动")
    assert manager.history(str(path))["current_id"] == ""
    path.unlink()
    assert manager.history(str(path)) | {"versions": []} == {"versions": [], "exists": False, "current_id": ""}


def test_switching_back_and_undo_round_trip(manager, tmp_path, monkeypatch):
    from pptx_finder.versioning import manager as module
    monkeypatch.setattr(module.actions, "document_in_use", lambda _p: False)
    monkeypatch.setattr(module.actions, "release_document", lambda _p, save: {"state": "not_open", "page": 1})
    path = tmp_path / "稿.pptx"
    old = edited(manager, path, "最早的内容")[0]
    deck(path, "改坏了，而且还没留过版")
    broken = vault.file_hash(str(path))
    result = manager.switch_to(str(path), old)
    assert result["ok"] and not result["reopened"]
    assert vault.file_hash(str(path)) == manager.get_version(old)["content_hash"]
    state = manager.history(str(path))
    assert state["current_id"] == state["versions"][0]["version_id"]        # 最上面就是「现在」
    assert state["versions"][0]["changed"].startswith("换回")
    assert manager.switch_to(str(path), result["undo"])["ok"]
    assert vault.file_hash(str(path)) == broken


def test_unsaved_changes_stop_the_switch_before_anything_happens(manager, tmp_path, monkeypatch):
    from pptx_finder.versioning import manager as module
    path = tmp_path / "稿.pptx"
    ids = edited(manager, path, "一", "二")
    monkeypatch.setattr(module.actions, "release_document", lambda _p, save: {"state": "unsaved", "page": 3})
    before = path.read_bytes()
    assert manager.switch_to(str(path), ids[-1])["reason"] == "unsaved"
    assert path.read_bytes() == before and len(manager.list_versions_details(str(path))) == 2


def test_open_document_is_reopened_on_the_same_page(manager, tmp_path, monkeypatch):
    from pptx_finder.versioning import manager as module
    path = tmp_path / "稿.pptx"
    ids = edited(manager, path, "一", "二")
    reopened = []
    monkeypatch.setattr(module.actions, "document_in_use", lambda _p: False)
    monkeypatch.setattr(module.actions, "release_document", lambda _p, save: {"state": "closed", "page": 7})
    monkeypatch.setattr(module.actions, "open_at_page", lambda p, page: reopened.append(page))
    assert manager.switch_to(str(path), ids[-1])["reopened"]
    deadline = time.monotonic() + 3
    while not reopened and time.monotonic() < deadline:
        time.sleep(0.01)
    assert reopened == [7]


def test_damaged_current_file_needs_an_explicit_yes(manager, tmp_path, monkeypatch):
    from pptx_finder.versioning import manager as module
    monkeypatch.setattr(module.actions, "document_in_use", lambda _p: False)
    monkeypatch.setattr(module.actions, "release_document", lambda _p, save: {"state": "not_open", "page": 1})
    path = tmp_path / "稿.pptx"
    old = edited(manager, path, "好的")[0]
    path.write_bytes(b"PK\x03\x04 broken")
    assert manager.switch_to(str(path), old)["reason"] == "unbacked"
    assert path.read_bytes().endswith(b"broken")
    assert manager.switch_to(str(path), old, allow_unbacked=True)["ok"]


def test_view_copy_is_read_only_and_reused(manager, tmp_path):
    path = tmp_path / "稿.pptx"
    ids = edited(manager, path, "一", "二")
    copy = manager.open_copy(str(path), ids[-1])
    assert copy and not os.access(copy, os.W_OK)
    assert manager.open_copy(str(path), ids[-1]) == copy
    assert vault.file_hash(copy) == manager.get_version(ids[-1])["content_hash"]


def test_recent_list_hides_legacy_one_off_backups(manager, tmp_path):
    manager.snapshot_now(deck(tmp_path / "旧版留底的收件.pptx", "没改过"))
    edited(manager, tmp_path / "改过的.pptx", "一", "二")
    manager.start(watch=False)
    time.sleep(0.02)
    manager.snapshot_now(deck(tmp_path / "刚开始改.pptx", "第一次保存"))
    names = [os.path.basename(d["path"]) for d in manager.recent_history()]
    assert names == ["刚开始改.pptx", "改过的.pptx"]


def test_cleanup_only_touches_never_edited_backups(manager, tmp_path):
    kept = edited(manager, tmp_path / "改过的.pptx", "一", "二")
    same = manager.snapshot_now(deck(tmp_path / "没改过.pptx", "收件"))
    drifted = manager.snapshot_now(deck(tmp_path / "后来变了.pptx", "那时"))
    deck(tmp_path / "后来变了.pptx", "现在内容完全不一样了")
    gone = manager.snapshot_now(deck(tmp_path / "原件没了.pptx", "最后一份"))
    (tmp_path / "原件没了.pptx").unlink()
    time.sleep(0.05)                 # 系统时钟一格约 16 毫秒，别和「从现在起」落在同一格
    manager.start(watch=False)
    fresh = manager.snapshot_now(deck(tmp_path / "新机制留的.pptx", "刚存"))
    found = manager.cleanup_preview()
    assert (found["docs"], found["missing_docs"]) == (1, 1)
    assert manager.cleanup_unedited()["docs"] == 1
    assert manager.get_version(same) is None
    assert all(manager.get_version(v) for v in [*kept, drifted, gone, fresh])
    assert manager.export(str(tmp_path / "改过的.pptx"), kept[-1], str(tmp_path / "o.pptx"))
    assert manager.cleanup_unedited(include_missing=True)["docs"] == 1
    assert manager.get_version(gone) is None


def test_preview_flips_pages_from_one_rebuilt_deck(manager, tmp_path, monkeypatch):
    from pptx_finder.versioning import manager as module
    path = tmp_path / "稿.pptx"
    deck(path, "一", "二", "三")
    vid = manager.snapshot_now(str(path))
    asked, rebuilt = [], []
    png = tmp_path / "p.png"
    png.write_bytes(b"png")

    def render(deck_path, page, *, cache_key, **_kw):
        asked.append((deck_path, page, cache_key))
        return png
    monkeypatch.setattr(module.renderer, "render_page", render)
    monkeypatch.setattr(module.renderer, "find_cached_render", lambda *a, **k: None)
    monkeypatch.setattr(module.renderer, "close_current_presentation", lambda: None)
    original = vault.rebuild_to
    monkeypatch.setattr(vault, "rebuild_to", lambda *a, **k: rebuilt.append(1) or original(*a, **k))
    assert manager.version_preview(vid, 1) and manager.version_preview(vid, 3)
    assert [page for _p, page, _k in asked] == [1, 3] and len(rebuilt) == 1
    held = asked[0][0]
    assert os.path.exists(held) and os.path.dirname(held) == str(vault.vault_dir() / "_tmp")
    manager.release_previews()
    assert not os.path.exists(held)


def test_undo_point_survives_the_whole_file_cap(manager, tmp_path, monkeypatch):
    """加密稿满 10 版后恢复旧版：刚留的「换之前」那版离得最近，也绝不能被挤掉。"""
    from pptx_finder.versioning import manager as module
    monkeypatch.setattr(module.actions, "document_in_use", lambda _p: False)
    monkeypatch.setattr(module.actions, "release_document", lambda _p, save: {"state": "not_open", "page": 1})
    path = tmp_path / "加密.pptx"
    for i in range(module.WHOLE_FILE_KEEP + 1):
        path.write_bytes(b"\xd0\xcf\x11\xe0" + os.urandom(3000 + i))
        manager.snapshot_now(str(path))
    latest = b"\xd0\xcf\x11\xe0" + os.urandom(5000)
    path.write_bytes(latest)
    oldest = manager.list_versions_details(str(path))[-1]["version_id"]
    result = manager.switch_to(str(path), oldest)
    assert result["ok"] and path.read_bytes() != latest
    assert manager.switch_to(str(path), result["undo"])["ok"]
    assert path.read_bytes() == latest


def test_same_size_but_different_content_is_never_treated_as_duplicate(manager, tmp_path):
    path = tmp_path / "同名同大小.pptx"
    path.write_bytes(b"\xd0\xcf\x11\xe0" + b"a" * 4000)
    only = manager.snapshot_now(str(path))
    path.write_bytes(b"\xd0\xcf\x11\xe0" + b"b" * 4000)
    os.utime(path, (1_700_000_000,) * 2)                      # 同步盘换进来的，时间还更早
    assert manager.cleanup_unedited()["docs"] == 0
    from pptx_finder import config
    config.set_vault_max_mb(1)
    manager._drop_duplicates_over_limit()
    assert manager.get_version(only)
    assert manager.history(str(path))["current_id"] == ""     # 也不能标成「现在」
    opened(path)
    manager.document_opened(str(path))                        # 打开时发现内容不同，先留一版
    assert len(manager.list_versions_details(str(path))) == 2


def test_reopening_within_minutes_starts_a_new_session(manager, tmp_path):
    path = deck(tmp_path / "连开.pptx", "一")
    lock = opened(path)
    manager.document_opened(path)
    os.unlink(lock)
    deck(tmp_path / "连开.pptx", "同步盘换来的新内容")
    (tmp_path / "占位").write_bytes(b"1")                      # 避免新标记复用同一个文件编号
    opened(path)
    manager.document_opened(path)
    expected = vault.file_hash(path)
    deck(tmp_path / "连开.pptx", "改后")
    manager.document_saved(path)
    first = manager.list_versions_details(path)[-1]
    assert manager.get_version(first["version_id"])["content_hash"] == expected


def test_renaming_an_open_deck_keeps_its_original(manager, tmp_path):
    path = deck(tmp_path / "旧名.pptx", "原样")
    opened(path)
    manager.document_opened(path)
    renamed = str(tmp_path / "新名.pptx")
    os.rename(path, renamed)
    manager.move_path(path, renamed)
    deck(renamed, "改后")
    assert manager.document_saved(renamed)
    assert summaries(manager, renamed)[-1] == "打开时的样子"


def test_decks_already_open_at_startup_are_adopted(manager, tmp_path, monkeypatch):
    from pptx_finder.versioning import manager as module
    path = deck(tmp_path / "早就开着.pptx", "原样")
    opened(path)
    monkeypatch.setattr(module.actions, "open_document_paths", lambda: [path])
    monkeypatch.setattr(manager, "_watcher_policy_allows", lambda _p: True)
    manager._adopt_open_documents()
    deck(path, "改后")
    manager.document_saved(path)
    assert len(manager.list_versions_details(path)) == 2


def test_two_same_named_decks_get_separate_view_copies(manager, tmp_path):
    copies = []
    for i in range(2):
        folder = tmp_path / str(i)
        folder.mkdir()
        vid = edited(manager, folder / "汇报.pptx", f"内容 {i}")[0]
        copies.append(manager.open_copy(str(folder / "汇报.pptx"), vid))
    assert copies[0] != copies[1] and vault.file_hash(copies[0]) != vault.file_hash(copies[1])


def test_preview_works_while_powerpoint_is_open_and_lets_go(manager, tmp_path, monkeypatch):
    """用户多半正开着 PowerPoint 看历史：必须借用它来出图，离开后要放手。"""
    from pptx_finder.versioning import manager as module
    path = deck(tmp_path / "稿.pptx", "一")
    vid = manager.snapshot_now(path)
    png = tmp_path / "p.png"
    png.write_bytes(b"png")
    flags, released = [], []
    monkeypatch.setattr(module.renderer, "find_cached_render", lambda *a, **k: None)
    monkeypatch.setattr(module.renderer, "render_page", lambda *a, **k: flags.append(k) or png)
    monkeypatch.setattr(module.renderer, "close_current_presentation", lambda: None)
    monkeypatch.setattr(module.renderer, "release_session", lambda: released.append(1) or True)
    assert manager.version_preview(vid, 1)
    assert flags[0]["allow_borrowed_session"] and flags[0]["retry"]
    assert manager._preview_idle is not None
    manager.release_previews()
    assert released == [1] and manager._preview_idle is None
    manager.release_previews()
    assert released == [1]                     # 没预览过就不去惊动 PowerPoint


def test_original_is_kept_even_if_the_saved_file_is_briefly_locked(manager, tmp_path, monkeypatch):
    path = deck(tmp_path / "稿.pptx", "原来")
    opened(path)
    manager.document_opened(path)
    deck(path, "改过")
    real = vault.file_hash

    def flaky(target):
        if os.path.normcase(str(target)) == os.path.normcase(path):
            raise PermissionError(13, "busy", str(target))
        return real(target)
    monkeypatch.setattr(vault, "file_hash", flaky)
    baseline = manager._sessions.take_baseline(path)
    manager._record_baseline(path, baseline)
    assert len(manager.list_versions_details(path)) == 1
    assert manager.history(path)["versions"]   # 正被占用时照样列得出时间线


def test_deck_open_before_we_started_keeps_its_last_save(manager, tmp_path):
    """比如 WPS 先开着：最后一次「保存并关闭」时占用标记先消失，也还得认得它。"""
    path = deck(tmp_path / "稿.pptx", "一")
    lock = opened(path)
    assert manager.document_saved(path)
    deck(path, "二")
    os.unlink(lock)
    assert manager.document_saved(path)


def test_reopens_the_deck_when_switching_blows_up(manager, tmp_path, monkeypatch):
    from pptx_finder.versioning import manager as module
    path = deck(tmp_path / "稿.pptx", "一")
    vid = manager.snapshot_now(path)
    reopened = []
    monkeypatch.setattr(module.actions, "release_document", lambda p, save=False: {"state": "closed", "page": 2})
    monkeypatch.setattr(module.actions, "open_at_page", lambda p, page: reopened.append(page))
    monkeypatch.setattr(manager, "restore_to", lambda *a, **k: (_ for _ in ()).throw(RuntimeError("x")))
    result = manager.switch_to(path, vid)
    deadline = time.time() + 3
    while not reopened and time.time() < deadline:
        time.sleep(0.01)
    assert not result["ok"] and result["reason"] and reopened == [2]


def test_preview_session_is_returned_even_after_a_broken_version(manager, tmp_path, monkeypatch):
    """看完一版再点到坏掉的一版：前一版借的 PowerPoint 照样要还；没还成就过会儿再还。"""
    from pptx_finder.versioning import manager as module
    path = deck(tmp_path / "稿.pptx", "一")
    good = manager.snapshot_now(path)
    png = tmp_path / "p.png"
    png.write_bytes(b"png")
    answers = [False, True]
    released = []
    monkeypatch.setattr(module.renderer, "find_cached_render", lambda *a, **k: None)
    monkeypatch.setattr(module.renderer, "render_page", lambda *a, **k: png)
    monkeypatch.setattr(module.renderer, "close_current_presentation", lambda: None)
    monkeypatch.setattr(module.renderer, "release_session", lambda: released.append(1) or answers.pop(0))
    assert manager.version_preview(good, 1)
    assert manager.version_preview("missing", 1) is None
    manager.release_previews()
    assert len(released) == 1 and manager._preview_idle is not None
    manager.release_previews()
    assert len(released) == 2 and manager._preview_idle is None


def test_undo_right_after_switching_waits_for_our_own_reread(manager, tmp_path, monkeypatch):
    """刚换完，程序正重读这份稿子（算指纹、更新索引）时点「撤销」：等它读完，不误报「被占用」。"""
    import threading

    from pptx_finder.versioning import manager as module
    monkeypatch.setattr(module.actions, "presentation_open_state", lambda _p: False)   # 不看本机真的 PowerPoint
    path = deck(tmp_path / "稿.pptx", "一")
    first = manager.snapshot_now(path)
    deck(path, "二")
    assert manager.snapshot_now(path)
    reader = open(path, "rb")
    threading.Timer(0.6, reader.close).start()
    try:
        result = manager.switch_to(path, first)
    finally:
        reader.close()
    assert result["ok"], result
