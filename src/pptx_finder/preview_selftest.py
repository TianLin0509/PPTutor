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
import subprocess
import tempfile
import time
from pathlib import Path

PAGES = (1, 2)


def _powerpoint_running() -> bool:
    try:
        out = subprocess.run(
            ["tasklist", "/FI", "IMAGENAME eq POWERPNT.EXE", "/NH"],
            capture_output=True, text=True, timeout=10,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        ).stdout
    except Exception:  # noqa: BLE001
        return False
    return "POWERPNT" in out.upper()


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
            time.sleep(2)
            # 换一份缓存键：同一页的 PNG 缓存不能让第二个场景白白通过
            deck2 = work / ("deck-borrowed" + Path(deck_src).suffix)
            shutil.copy2(deck_src, deck2)
            other = work / ("other" + Path(deck_src).suffix)
            shutil.copy2(deck_src, other)
            import pythoncom
            import win32com.client

            pythoncom.CoInitialize()
            app = win32com.client.DispatchEx("PowerPoint.Application")
            holder = app.Presentations.Open(str(other), False, False, True)
            time.sleep(2)
            try:
                results += _render_pages(renderer, str(deck2), "borrowed")
            finally:
                try:
                    renderer.shutdown()
                except Exception:  # noqa: BLE001
                    pass
                time.sleep(1)
                try:
                    holder.Close()
                    time.sleep(1)
                    if app.Presentations.Count == 0:
                        app.Quit()
                except Exception:  # noqa: BLE001
                    pass
        else:
            results += _render_pages(renderer, str(deck), "borrowed-user-session")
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


def run_preview_selftest(argv: list[str]) -> int:
    i = argv.index("--preview-selftest")
    deck = argv[i + 1] if len(argv) > i + 1 else ""
    report = argv[i + 2] if len(argv) > i + 2 else "preview_selftest.json"
    try:
        if not deck or not os.path.isfile(deck):
            raise FileNotFoundError(f"preview selftest deck not found: {deck!r}")
        data = _run(deck)
    except Exception as exc:  # noqa: BLE001 自检兜底：任何异常都落盘成报告
        import traceback
        data = {"error": f"{type(exc).__name__}: {exc}", "trace": traceback.format_exc(),
                "all_pass": False}
    Path(report).write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    return 0 if data.get("all_pass") else 1
