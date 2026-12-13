"""入口：`python -m pptx_finder` 与 PyInstaller 打包均用此。

multiprocessing.freeze_support() 必须最先调用——确保打包后 spawn 出的
worker 子进程被正确拦截、不会重新拉起 GUI。
"""
import multiprocessing

if __name__ == "__main__":
    multiprocessing.freeze_support()
    # PyInstaller windowed（无控制台）下 sys.stdout/stderr 为 None，
    # 库的 logging StreamHandler 写 stderr 会 AttributeError 崩溃 → 兜底重定向
    import os
    import sys
    if sys.stdout is None:
        sys.stdout = open(os.devnull, "w")  # noqa: SIM115
    if sys.stderr is None:
        sys.stderr = open(os.devnull, "w")  # noqa: SIM115

    # Hub uses files, including errors: windowed builds have no console.
    # Dispatch before importing the application, tray or single-instance code.
    if "--hub" in sys.argv:
        from pptx_finder.hub_cli import main as hub_main
        raise SystemExit(hub_main(sys.argv[1:]))

    # 打包后端到端自检：`pptx-finder.exe --selftest <pptx_dir> <report.json>`
    # 在真实 frozen 环境建索引 + 搜，验证字级召回与 OpenCC 繁简可用（不弹 GUI）。
    if "--selftest" in sys.argv:
        from pptx_finder.selftest import run_selftest
        raise SystemExit(run_selftest(sys.argv))

    # 增量更新链路自检：`PPT-Doctor.exe --update-check <base_url> <report.json>`
    # 在 frozen 真实环境验证 urllib/清单比对/增量下载/sha256（headless，不应用、不弹 GUI）。
    if "--update-check" in sys.argv:
        from pptx_finder.updater import run_update_check
        raise SystemExit(run_update_check(sys.argv))

    # 打包后「点击预览」真机自检（发版必过项）：
    #   `PPT-Doctor.exe --preview-selftest <pptx> <report.json>`
    if "--preview-selftest" in sys.argv:
        from pptx_finder.preview_selftest import run_preview_selftest
        raise SystemExit(run_preview_selftest(sys.argv))

    # Isolated PowerPoint renderer host. The GUI process starts this same exe
    # with a localhost IPC port so COM crashes do not bring down the main UI.
    if "--renderer-worker" in sys.argv:
        from pptx_finder.render_service import main as render_worker_main
        raise SystemExit(render_worker_main(sys.argv))

    if "--materials2-selftest" in sys.argv:
        from pptx_finder.materials2_selftest import run_materials2_selftest
        raise SystemExit(run_materials2_selftest(sys.argv))

    # 图片转可编辑文字的无界面入口：
    #   `PPT-Doctor.exe --imgtext <图片> <输出.pptx>`
    # 既方便批量转换，也是打包后验证这条链路的唯一手段——GUI 里点不出退出码。
    if "--material-selftest" in sys.argv:
        from pptx_finder.material_selftest import main as material_selftest
        index = sys.argv.index("--material-selftest")
        if len(sys.argv) <= index + 1:
            raise SystemExit("--material-selftest requires an isolated output directory")
        try:
            material_selftest(sys.argv[index + 1])
        except Exception:
            import traceback
            from pathlib import Path
            output = Path(sys.argv[index + 1])
            output.mkdir(parents=True, exist_ok=True)
            (output / "failure.txt").write_text(traceback.format_exc(), encoding="utf-8")
            raise SystemExit(1)
        raise SystemExit(0)

    if "--imgtext" in sys.argv:
        from pptx_finder.imgtext_cli import run_imgtext
        raise SystemExit(run_imgtext(sys.argv))

    if '--formula' in sys.argv:
        from pptx_finder.screenshots.formula_cli import main as formula_main
        raise SystemExit(formula_main(sys.argv))

    if '--formula-ui-selftest' in sys.argv:
        from pptx_finder.screenshots.formula_ui_selftest import main as formula_ui_main
        raise SystemExit(formula_ui_main(sys.argv))

    if '--gif-selftest' in sys.argv:
        from pptx_finder.screenshots.gif_selftest import main as gif_selftest_main
        raise SystemExit(gif_selftest_main(sys.argv))

    from pptx_finder.app import main

    raise SystemExit(main())
