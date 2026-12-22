"""真机验收：历史版本从头到尾走一遍真实 PowerPoint（只在测试机跑，会开 PowerPoint 窗口）。

    python scripts/e2e_history.py [--idle-seconds 20]

覆盖：打开没改不留痕 → 改完保存留两版 → 有未保存改动时先停下 → 保存并换回去、
重新打开到原来那页 → 撤销 → 历史预览 → 空闲开销。数据目录与稿子都在临时目录，
只关自己打开的稿子；开跑前 PowerPoint 已经在跑就不退出它。
"""
from __future__ import annotations

import argparse
import json
import os
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path[:0] = [str(ROOT / "src"), str(ROOT / "tests")]
WORK = Path(os.path.realpath(tempfile.mkdtemp(prefix="pptd-history-e2e-")))
os.environ["PPTX_FINDER_DATA_DIR"] = str(WORK / "data")

RESULTS: list[dict] = []


def check(name: str, ok, detail="") -> bool:
    RESULTS.append({"name": name, "ok": bool(ok), "detail": str(detail)[:300]})
    print(("PASS " if ok else "FAIL ") + name + (f"  {detail}" if detail else ""), flush=True)
    return bool(ok)


def wait(predicate, seconds: float = 40.0, step: float = 0.2):
    deadline = time.monotonic() + seconds
    while time.monotonic() < deadline:
        value = predicate()
        if value:
            return value
        time.sleep(step)
    return predicate()


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--idle-seconds", type=float, default=20.0)
    args = parser.parse_args()

    import fixtures_gen as fx
    import pythoncom

    from pptx_finder import actions, renderer
    from pptx_finder.versioning import editing, vault
    from pptx_finder.versioning.manager import VersionManager
    from pptx_finder.versioning.watcher import VaultWatcher

    pythoncom.CoInitialize()
    had_powerpoint = actions._any_powerpoint_process()
    folder = WORK / "资料"
    folder.mkdir(parents=True)
    deck = folder / "历史版本真机稿.pptx"
    viewed = folder / "只看不改.pptx"
    received = folder / "收到的附件.pptx"
    fx.make_pptx(deck, [{"title": f"第 {i} 页", "body": f"原始内容 {i}"} for i in range(1, 7)])
    fx.make_pptx(viewed, [{"title": "只看", "body": "不改"}])
    original = vault.file_hash(str(deck))

    manager = VersionManager()
    manager.start(watch=False)
    saved_events: list[tuple[float, str]] = []

    def on_saved(path):
        saved_events.append((time.monotonic(), path))
        manager.document_saved(path)

    watcher = VaultWatcher([os.path.splitdrive(str(WORK))[0] + os.sep], on_saved, manager.move_path,
                           on_removed=manager.mark_deleted, on_opened=manager.document_opened)
    watcher.start()
    time.sleep(4)
    backend = {row.get("backend", "usn") for row in watcher.status()}

    def window_of(path):
        target = actions._normalized_path(str(path))
        return next(iter(actions._document_windows_via_accessibility(target)), None)

    def versions(path):
        return manager.list_versions_details(str(path))

    def staged():
        return list((vault.vault_dir() / "_tmp").glob(".pptdoctor-snapshot-open-*.pptx"))

    def close(path):
        window = window_of(path)
        if window is not None:
            window.Presentation.Saved = True
            window.Presentation.Close()

    try:
        print("监听方式", backend, flush=True)
        fx.make_pptx(received, [{"title": "收件", "body": "没打开过"}])

        os.startfile(str(viewed))
        check("打开后出现占用标记", wait(lambda: editing.is_open_for_editing(str(viewed)), 90))
        check("打开时先备了一份原样", wait(staged, 20))
        wait(lambda: window_of(viewed), 60)
        close(viewed)
        wait(lambda: not editing.is_open_for_editing(str(viewed)), 20)
        manager._sessions._clock = lambda: time.monotonic() + 1
        manager._sessions.sweep()
        manager._sessions._clock = lambda: time.monotonic() + editing.GRACE_SEC + 5
        manager._sessions.sweep()
        manager._sessions._clock = time.monotonic
        check("只看不改：不留版、不留文件", not versions(viewed) and not staged())

        os.startfile(str(deck))
        window = wait(lambda: window_of(deck), 60)
        check("稿子已用 PowerPoint 打开", window is not None)
        wait(staged, 20)
        window.View.GotoSlide(3)
        slide = window.Presentation.Slides(3)
        slide.Shapes(slide.Shapes.Count).TextFrame.TextRange.Text = "第三页改过了"
        started = time.monotonic()
        window.Presentation.Save()
        wait(lambda: len(versions(deck)) >= 2, 40)
        listed = versions(deck)
        check("保存一次就有「打开时的样子」和新的一版", len(listed) == 2,
              [(v["changed"], v["health"]) for v in listed])
        check("第一版就是动手之前的内容", listed and listed[-1]["content_hash"] == original
              if "content_hash" in (listed[-1] if listed else {}) else
              manager.get_version(listed[-1]["version_id"])["content_hash"] == original)
        check("改动说明指到第 3 页", listed[0]["first_page"] == 3, listed[0]["changed"])
        check("从保存到留好版的用时（秒）", True, round(time.monotonic() - started, 2))
        check("最新一版就是现在", manager.history(str(deck))["current_id"] == listed[0]["version_id"])
        check("没打开过的收件不留版", not versions(received))

        begin = time.monotonic()
        image = manager.version_preview(listed[-1]["version_id"], 3)
        first = time.monotonic() - begin
        begin = time.monotonic()
        other = manager.version_preview(listed[-1]["version_id"], 4)
        check("历史版本能预览、翻页", image and other and image != other,
              f"首张 {first:.1f} 秒，翻页 {time.monotonic() - begin:.1f} 秒")

        window = window_of(deck)
        window.View.GotoSlide(5)
        slide = window.Presentation.Slides(5)
        slide.Shapes(slide.Shapes.Count).TextFrame.TextRange.Text = "还没保存的改动"
        before = vault.file_hash(str(deck))
        result = manager.switch_to(str(deck), listed[-1]["version_id"])
        check("有未保存改动时先停下，什么都没动",
              result["reason"] == "unsaved" and vault.file_hash(str(deck)) == before and window_of(deck), result)

        window = None
        begin = time.monotonic()
        result = manager.switch_to(str(deck), listed[-1]["version_id"], save_open=True)
        check("保存并换回最早一版", result["ok"] and vault.file_hash(str(deck)) == original,
              f"{result} 用时 {time.monotonic() - begin:.1f} 秒")

        def reopened_at():
            view = window_of(deck)
            try:
                return view is not None and int(view.View.Slide.SlideIndex) == 5
            except Exception:  # noqa: BLE001 窗口还在加载
                return False
        check("自动重新打开，并回到原来的第 5 页", wait(reopened_at, 60))
        check("没保存的改动也留下了一版", len(versions(deck)) >= 4, len(versions(deck)))

        result = manager.switch_to(str(deck), result["undo"])
        check("撤销：回到换之前（含当时没保存的改动）",
              result["ok"] and vault.file_hash(str(deck)) != original, result["reason"])
        wait(reopened_at, 60)
        copy = manager.open_copy(str(deck), listed[-1]["version_id"])
        check("另开一份是只读的旧内容", copy and vault.file_hash(copy) == original and not os.access(copy, os.W_OK))
        close(deck)
        time.sleep(3)
        manager.release_previews()

        import psutil
        process = psutil.Process()
        cpu = sum(process.cpu_times()[:2])
        time.sleep(args.idle_seconds)
        used = sum(process.cpu_times()[:2]) - cpu
        check("空闲时几乎不占 CPU", used / args.idle_seconds < 0.02,
              f"{args.idle_seconds:.0f} 秒里用了 {used:.2f} 秒 CPU，内存 {process.memory_info().rss >> 20} MB")
        files = sum(len(names) for _root, _dirs, names in os.walk(vault.vault_dir()))
        check("版本库文件数", files < 400, files)
    finally:
        try:
            close(deck)
            close(viewed)
        except Exception as exc:  # noqa: BLE001
            print("收尾关闭稿子失败", exc, flush=True)
        watcher.stop()
        manager.stop()
        renderer.shutdown()
        if not had_powerpoint:
            try:
                import win32com.client
                app = win32com.client.GetActiveObject("PowerPoint.Application")
                if app.Presentations.Count == 0:
                    app.Quit()
            except Exception:  # noqa: BLE001 已经退出
                pass
    failed = [r["name"] for r in RESULTS if not r["ok"]]
    print("E2E_JSON " + json.dumps({"passed": len(RESULTS) - len(failed), "failed": failed}, ensure_ascii=False))
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
