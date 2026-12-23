"""安装包自检「历史版本」：在测试机上用真实 PowerPoint 走完一遍用户会做的事。

打开没改不留痕 → 改完保存留两版 → 有未保存改动先停下 → 保存并换回去、重新打开到原来
那页 → 撤销 → 历史预览翻页 → 空闲不占 CPU。只碰自己建的稿子，绝不退出 PowerPoint。
"""
from __future__ import annotations

import os
import shutil
import time
from pathlib import Path


def _wait(predicate, seconds: float):
    deadline = time.monotonic() + seconds
    while time.monotonic() < deadline:
        value = predicate()
        if value:
            return value
        time.sleep(0.2)
    return predicate()


def exercise(src: Path, sandbox: Path, *, idle_seconds: float = 15.0) -> dict:
    """src 是两页的一次性冒烟稿；任何一步不对就抛 RuntimeError。"""
    if Path(os.environ["PPTX_FINDER_DATA_DIR"]).resolve() != (sandbox / "data").resolve():
        raise RuntimeError("自检数据目录未隔离")
    import pythoncom  # type: ignore

    from . import actions
    from .preview_selftest import _close_opened_copy
    from .renderer import _powerpoint_process_ids
    from .versioning import editing, vault
    from .versioning.manager import VersionManager
    from .versioning.watcher import VaultWatcher

    done: dict = {"scenario": "history", "ok": True}

    def need(ok, what: str) -> None:
        if not ok:
            raise RuntimeError(what)

    pythoncom.CoInitialize()
    pids = _powerpoint_process_ids()
    need(pids is not None, "cannot list PowerPoint processes")
    running_before = set(pids)
    folder = Path(os.path.realpath(sandbox)) / "history"
    folder.mkdir()
    deck, viewed, received = (folder / name for name in ("edit.pptx", "view.pptx", "received.pptx"))
    shutil.copy2(src, deck)
    shutil.copy2(src, viewed)
    original = vault.file_hash(str(deck))
    manager = VersionManager()
    manager.start(watch=False)
    # 整卷监听：和产品里一样走 NTFS 流水账
    watcher = VaultWatcher([os.path.splitdrive(str(folder))[0] + os.sep], manager.document_saved,
                           manager.move_path, on_removed=manager.mark_deleted,
                           on_opened=manager.document_opened)

    def window_of(path: Path):
        target = actions._normalized_path(str(path))
        return next(iter(actions._document_windows_via_accessibility(target)), None)

    def close(path: Path) -> None:
        window = window_of(path)
        if window is not None:
            window.Presentation.Saved = True
            window.Presentation.Close()

    def on_page(path: Path, page: int) -> bool:
        window = window_of(path)
        try:
            return window is not None and int(window.View.Slide.SlideIndex) == page
        except Exception:  # noqa: BLE001 窗口还在加载
            return False

    def edit(page: int, text: str):
        window = window_of(deck)
        window.View.GotoSlide(page)
        shapes = window.Presentation.Slides(page).Shapes
        shapes(shapes.Count).TextFrame.TextRange.Text = text
        return window

    def versions(path: Path) -> list[dict]:
        return manager.list_versions_details(str(path))

    def staged() -> list[Path]:
        return list((vault.vault_dir() / "_tmp").glob(".pptdoctor-snapshot-open-*.pptx"))

    try:
        need(not watcher._handler.skip_path(str(deck)), f"冒烟稿所在目录不在监听范围：{folder}")
        watcher.start()
        time.sleep(4)
        shutil.copy2(src, received)

        need(actions.open_file(str(viewed)) and _wait(lambda: window_of(viewed), 90), "稿子没有打开")
        need(_wait(staged, 20), "打开时没有备下原样")
        close(viewed)
        need(_wait(lambda: not editing.is_open_for_editing(str(viewed)), 30), "关闭后占用标记还在")
        clock = manager._sessions._clock
        for ahead in (1.0, editing.GRACE_SEC + 5.0):
            manager._sessions._clock = lambda ahead=ahead: time.monotonic() + ahead
            manager._sessions.sweep()
        manager._sessions._clock = clock
        need(not versions(viewed) and not staged(), "只看没改也留下了东西")

        need(actions.open_file(str(deck)) and _wait(lambda: window_of(deck), 90), "要改的稿子没有打开")
        need(_wait(staged, 20), "第二次打开没有备下原样")
        window = edit(2, "HISTORY-EDIT-1")
        began = time.monotonic()
        window.Presentation.Save()
        window = None
        need(_wait(lambda: len(versions(deck)) >= 2, 40), "保存后没有留版")
        done["save_to_version_sec"] = round(time.monotonic() - began, 1)
        listed = versions(deck)
        first = listed[-1]["version_id"]
        need(len(listed) == 2 and manager.get_version(first)["content_hash"] == original,
             f"第一版不是动手之前的内容：{[v['changed'] for v in listed]}")
        need(listed[0]["first_page"] == 2, f"改动页说明不对：{listed[0]['changed']}")
        need(manager.history(str(deck))["current_id"] == listed[0]["version_id"], "最新一版没有标成「现在」")
        need(not versions(received), "没打开过的收件也留了版")

        began = time.monotonic()
        one = manager.version_preview(first, 1)
        done["first_preview_sec"] = round(time.monotonic() - began, 1)
        began = time.monotonic()
        two = manager.version_preview(first, 2)
        done["flip_preview_sec"] = round(time.monotonic() - began, 1)
        need(one and two and one != two, "历史版本预览失败")

        edit(2, "HISTORY-UNSAVED-2")
        before = vault.file_hash(str(deck))
        result = manager.switch_to(str(deck), first)
        need(result["reason"] == "unsaved" and vault.file_hash(str(deck)) == before and window_of(deck),
             f"有未保存改动时没有停下：{result}")
        began = time.monotonic()
        result = manager.switch_to(str(deck), first, save_open=True)
        need(result["ok"] and vault.file_hash(str(deck)) == original, f"没有换回第一版：{result}")
        done["switch_sec"] = round(time.monotonic() - began, 1)
        need(result["reopened"] and _wait(lambda: on_page(deck, 2), 90), "没有重新打开到原来那一页")
        result = manager.switch_to(str(deck), result["undo"])
        need(result["ok"], f"撤销失败：{result}")
        need(_wait(lambda: on_page(deck, 2), 90), "撤销后没有重新打开")
        text = window_of(deck).Presentation.Slides(2)
        need("HISTORY-UNSAVED-2" in text.Shapes(text.Shapes.Count).TextFrame.TextRange.Text,
             "撤销没有找回换之前的内容")
        text = None
        copy = manager.open_copy(str(deck), first)
        need(copy and vault.file_hash(copy) == original and not os.access(copy, os.W_OK), "只读副本不对")
        manager.release_previews()
        _close_opened_copy(str(deck), running_before)    # 只有本次启动的 PowerPoint 才连窗口一起关

        time.sleep(3)
        spent = time.process_time()
        time.sleep(idle_seconds)
        done["idle_cpu_percent"] = round((time.process_time() - spent) / idle_seconds * 100, 2)
        need(done["idle_cpu_percent"] < 3, f"空闲时占了 {done['idle_cpu_percent']}% 的一个核")
        done["versions"] = len(versions(deck))
        done["vault_files"] = sum(len(names) for _r, _d, names in os.walk(vault.vault_dir()))
        return done
    finally:
        for path in (deck, viewed):
            try:
                close(path)
            except Exception:  # noqa: BLE001 已经关掉
                pass
        watcher.stop()
        manager.stop()
        pythoncom.CoUninitialize()
