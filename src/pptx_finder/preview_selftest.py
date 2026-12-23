"""打包后「点击预览」真机自检：用正式代码路径（打包版走渲染子进程 + 安全快照 + 允许借用会话）
渲染一份真实 PPT 的前几页，覆盖两种常见状态：

1. PowerPoint 没在运行（预览要自己拉起 PowerPoint）；
2. PowerPoint 已开着另一份稿（预览要借用用户的 PowerPoint 会话）。

`PPT-Doctor.exe --preview-selftest <pptx> <report.json>`；结果写 report.json，退出码 0=全过。
2026-12-09 起是发版必过项（核心功能真机冒烟铁律）：单测与源码模式测不到打包后的子进程渲染。

安全：开始时若已有 PowerPoint 在运行（可能是用户的），只跑「借用会话」一项，绝不关闭或
退出别人的 PowerPoint；本自检自己拉起的 PowerPoint，只在里面没有任何其他文档时才退出。
"""
from __future__ import annotations

import json
import os
import shutil
import tempfile
import time
from pathlib import Path

PAGES = (1, 2)


def _powerpoint_running() -> bool:
    from .renderer import _powerpoint_process_ids

    pids = _powerpoint_process_ids()
    if pids is None:
        raise RuntimeError("无法确认 PowerPoint 当前状态，停止真机自检")
    return bool(pids)


def _render_pages(renderer, deck: str, tag: str) -> list[dict]:
    rows = []
    for page in PAGES:
        t0 = time.monotonic()
        png = None
        category = ""
        error = ""
        try:
            png = renderer.render_page(deck, page, long_edge=1280, hi_priority=True, priority=0,
                                       use_snapshot=True, allow_borrowed_session=True, retry=True)
        except Exception as exc:  # noqa: BLE001
            error = f"{type(exc).__name__}: {exc}"
        if not png:
            category = category or renderer.last_error_category()
            error = error or renderer.last_error()
        size = 0
        if png:
            try:
                size = Path(png).stat().st_size
            except OSError:
                size = 0
        rows.append({
            "scenario": tag, "page": page, "ok": bool(png) and size > 0,
            "sec": round(time.monotonic() - t0, 2), "png_bytes": size,
            "category": category, "error": error[:300],
        })
    return rows


def _open_at_page_check(renderer, deck: str, page: int = 2) -> dict:
    """「打开并跳到当前页」：与界面同一条路——先交接预览会话、等系统可安全打开，再由
    Windows 打开原文件并只读附着跳页。只关闭本自检打开的那份副本；PowerPoint 是本自检
    拉起的（打开前不存在）且里面已没有其他文档时才退出。"""
    from . import actions

    t0 = time.monotonic()
    row = {"scenario": "open_at_page", "page": page, "ok": False, "sec": 0.0,
           "png_bytes": 0, "category": "", "error": ""}
    try:
        renderer.shutdown()
        if not renderer.wait_for_external_open_ready(timeout_sec=10.0):
            row["error"] = "handoff_busy: a headless PowerPoint blocks shell-open"
            return row
        before = renderer._powerpoint_process_ids()
        if before is None:
            raise RuntimeError("无法核对已有 PowerPoint 进程，未打开测试副本")
        opened, jumped = actions.open_at_page(deck, page)
        row["ok"] = bool(opened and jumped)
        if not row["ok"]:
            row["error"] = f"opened={opened} jumped={jumped}"
        if opened:
            _close_opened_copy(deck, before)
    except Exception as exc:  # noqa: BLE001
        row["ok"] = False
        detail = f"{type(exc).__name__}: {exc}"
        row["error"] = " / ".join(filter(None, (row["error"], detail)))[:300]
    row["sec"] = round(time.monotonic() - t0, 2)
    return row


def _close_opened_copy(deck: str, before: set[int]) -> None:
    """新开的独立测试窗口点关闭，借用的 PowerPoint 仅关测试副本。"""
    import pythoncom
    import win32con
    import win32gui
    import win32process

    from . import actions

    pythoncom.CoInitialize()
    try:
        target = actions._normalized_path(deck)
        if not target:
            raise RuntimeError("无法确认测试副本路径，保留当前窗口")
        for frame, window in actions._document_windows_with_frame(target):
            pres = window.Presentation
            if actions._normalized_path(pres.FullName) != target:
                continue
            # 先关闭 Presentation 再查询 Application.HWND 可能只剩空壳，丢失原文档窗口。
            # 在测试稿仍打开时用原生窗口核对进程。即便独占也不退出整个 Application。
            pid = win32process.GetWindowThreadProcessId(frame)[1]
            app = window.Application
            own_frame = (
                pid > 0 and pid not in before
                and int(app.Presentations.Count) == 1 and int(app.Windows.Count) == 1
                and int(app.ProtectedViewWindows.Count) == 0
            )
            if not own_frame:
                pres.Saved = True
                pres.Close()
                return
            if (actions._normalized_path(window.Presentation.FullName) != target
                    or win32process.GetWindowThreadProcessId(frame)[1] != pid):
                raise RuntimeError("测试窗口已经变化，保留当前窗口")
            pres.Saved = True
            win32gui.PostMessage(frame, win32con.WM_CLOSE, 0, 0)
            # 释放自动化对象并结束窗口枚举，避免自检自己持有等待退出的 Office。
            del app, pres, window
            break
        else:
            raise RuntimeError("未定位到打开的测试副本，未关闭任何窗口")
    finally:
        try:
            pythoncom.CoUninitialize()
        except Exception:  # noqa: BLE001
            pass

    deadline = time.monotonic() + 10
    while win32gui.IsWindow(frame):
        if time.monotonic() >= deadline:
            raise TimeoutError("测试窗口尚未关闭，已保留现场")
        time.sleep(0.1)


def _wait_for_cold_start(timeout_sec: float = 30.0) -> None:
    """仅用于原本没有 PowerPoint 的自检。Quit 返回后，可见旧窗口仍可能接走下一份稿。"""
    deadline = time.monotonic() + timeout_sec
    while _powerpoint_running():
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            raise TimeoutError("上一项自检后 PowerPoint 仍在运行，不能开始下一项冷启动测试")
        time.sleep(min(0.1, remaining))


def _holder_pid(renderer, app, target: str) -> int | None:
    """部分 Office 16 读不到 Application.HWND，改从测试副本的文档窗口核对。"""
    pid = renderer._pid_for_app(app)
    if pid or not target:
        return pid
    import win32process

    from . import actions

    for frame, _window in actions._document_windows_with_frame(target):
        return win32process.GetWindowThreadProcessId(frame)[1]
    return None


def _render_with_holder(renderer, deck: Path, other: Path) -> list[dict]:
    """用真实窗口模拟另一份已打开的稿件，在返回前解除所有自动化连接。"""
    import pythoncom
    import win32com.client

    from . import actions

    _wait_for_cold_start()
    pythoncom.CoInitialize()
    app = holder = None
    try:
        app = win32com.client.DispatchEx("PowerPoint.Application")
        holder = app.Presentations.Open(str(other), False, False, True)
        target = actions._normalized_path(str(other))
        pid = None
        try:
            time.sleep(2)
            pid = _holder_pid(renderer, app, target)
            return _render_pages(renderer, str(deck), "borrowed")
        finally:
            renderer.shutdown()
            time.sleep(1)
            if not target or actions._normalized_path(holder.FullName) != target:
                raise RuntimeError("借用测试稿的窗口已经变化，未关闭任何窗口")
            own = bool(pid and _holder_pid(renderer, app, target) == pid)
            holder.Close()
            holder = None
            time.sleep(1)
            if (own and app.Presentations.Count == 0 and app.ProtectedViewWindows.Count == 0
                    and app.Windows.Count == 0):
                app.Quit()
    finally:
        holder = app = None
        pythoncom.CoUninitialize()


def _run(deck_src: str) -> dict:
    work = Path(tempfile.mkdtemp(prefix="pptd-preview-selftest-"))
    os.environ["PPTX_FINDER_DATA_DIR"] = str(work / "data")
    deck = work / ("deck" + Path(deck_src).suffix)
    shutil.copy2(deck_src, deck)
    from . import renderer

    results: list[dict] = []
    preexisting = _powerpoint_running()
    try:
        if not preexisting:
            results += _render_pages(renderer, str(deck), "cold")
            renderer.shutdown()
            # 换一份缓存键：同一页的 PNG 缓存不能让第二个场景白白通过
            deck2 = work / ("deck-borrowed" + Path(deck_src).suffix)
            shutil.copy2(deck_src, deck2)
            other = work / ("other" + Path(deck_src).suffix)
            shutil.copy2(deck_src, other)
            results += _render_with_holder(renderer, deck2, other)
            _wait_for_cold_start()
        else:
            results += _render_pages(renderer, str(deck), "borrowed-user-session")
        # 打开并跳页（用户双击结果 / 「打开到当前页」）：用另一份副本，避免和上面的预览快照混淆
        deck3 = work / ("deck-open" + Path(deck_src).suffix)
        shutil.copy2(deck_src, deck3)
        results.append(_open_at_page_check(renderer, str(deck3)))
    finally:
        try:
            renderer.shutdown()
        except Exception:  # noqa: BLE001
            pass
        time.sleep(1)
        shutil.rmtree(work, ignore_errors=True)
    return {
        "deck": deck_src,
        "powerpoint_preexisting": preexisting,
        "results": results,
        "all_pass": bool(results) and all(r["ok"] for r in results),
    }


def _check_workflow(deck_src: str) -> dict:
    """Extra installed-build check, kept out of the repeated rendering stress test."""
    from .workflow_selftest import exercise

    with tempfile.TemporaryDirectory(prefix="pptd-workflow-", ignore_cleanup_errors=True) as tmp:
        os.environ["PPTX_FINDER_DATA_DIR"] = str(Path(tmp) / "data")
        os.environ["PPTX_FINDER_OPENX"] = "0"
        return exercise(Path(deck_src), Path(tmp))


def _check_history(deck_src: str) -> dict:
    from .history_selftest import exercise

    # 系统临时目录本来就不监听，冒烟稿要放在普通目录里
    with tempfile.TemporaryDirectory(prefix="pptd-history-", dir=Path(deck_src).resolve().parent,
                                     ignore_cleanup_errors=True) as tmp:
        os.environ["PPTX_FINDER_DATA_DIR"] = str(Path(tmp) / "data")
        os.environ["PPTX_FINDER_OPENX"] = "0"
        return exercise(Path(deck_src), Path(tmp))


def run_preview_selftest(argv: list[str]) -> int:
    i = argv.index("--preview-selftest")
    deck = argv[i + 1] if len(argv) > i + 1 else ""
    report = argv[i + 2] if len(argv) > i + 2 else "preview_selftest.json"
    try:
        if not deck or not os.path.isfile(deck):
            raise FileNotFoundError(f"preview selftest deck not found: {deck!r}")
        if "--check-workflow" in argv:
            row = _check_workflow(deck)
            data = {"results": [row], "all_pass": row["ok"]}
        elif "--check-history" in argv:
            row = _check_history(deck)
            data = {"results": [row], "all_pass": row["ok"]}
        else:
            data = _run(deck)
    except Exception as exc:  # noqa: BLE001 自检兜底：任何异常都落盘成报告
        import traceback
        data = {"error": f"{type(exc).__name__}: {exc}", "trace": traceback.format_exc(),
                "all_pass": False}
    Path(report).write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    return 0 if data.get("all_pass") else 1
