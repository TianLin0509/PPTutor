"""安装包素材自检。仅在独立命令进程中运行，所有素材和文稿为临时副本。"""
from __future__ import annotations

import hashlib
import json
import os
import shutil
import tempfile
import time
import uuid
from contextlib import contextmanager
from pathlib import Path

_SECOND = "materials2"
_FIRST_COUNT = 434


def _require(ok, reason):
    if not ok:
        raise RuntimeError(reason)


@contextmanager
def _isolated(root):
    data, scratch = root / "data", root / "tmp"
    data.mkdir()
    scratch.mkdir()
    env = {"PPTX_FINDER_DATA_DIR": str(data), "PPTX_FINDER_OPENX": "1",
           "PPTX_FINDER_OPENX_RECORD": "0"}
    previous = {k: os.environ.get(k) for k in env}
    old_temp = tempfile.tempdir
    os.environ.update(env)
    tempfile.tempdir = str(scratch)
    try:
        from . import openx_source, team_materials as team
        # 清单和压缩包都只从目标项目读取，不启动登录浏览器。
        original = openx_source.INDEX
        openx_source.INDEX = openx_source.OpenxIndex(
            project_id=8214, pages_url=openx_source.PAGES_URLS[8214])
        startup = team._started, team._started2
        team._started = team._started2 = False
        try:
            yield data
        finally:
            team._started, team._started2 = startup
            openx_source.INDEX = original
    finally:
        tempfile.tempdir = old_temp
        for key, value in previous.items():
            if value is None:
                os.environ.pop(key, None)
            else:
                os.environ[key] = value


@contextmanager
def _disconnect_halfway():
    """只在自检的首次下载期间拦截真实字节回调，不依赖界面进度的刷新间隔。"""
    from . import netfetch

    download = netfetch.download_file
    fault = {}

    def interrupted(url, dest, *, on_bytes=None, expect_size=None, **kwargs):
        def progress(received):
            if on_bytes is not None:
                on_bytes(received)
            if expect_size and expect_size <= 2 * received < 2 * expect_size:
                fault.update(received=received, total=expect_size)
                raise ConnectionResetError("自检模拟下载中断")
        size = netfetch._BUF
        if expect_size and expect_size <= size:
            netfetch._BUF = max(1, expect_size // 2)
        try:
            return download(url, dest, on_bytes=progress, expect_size=expect_size, **kwargs)
        finally:
            netfetch._BUF = size

    netfetch.download_file = interrupted
    try:
        yield fault
    finally:
        netfetch.download_file = download


def _wait_owned_exit(pid):
    from . import renderer

    deadline = time.monotonic() + 10
    while True:
        running = renderer._powerpoint_process_ids()
        _require(running is not None, "无法核验自检启动的 PowerPoint 是否已退出")
        if pid not in running:
            return
        _require(time.monotonic() < deadline, "自检启动的 PowerPoint 未退出，已停止后续操作")
        time.sleep(0.2)


def _insert(path, page, output):
    from . import ppt_transfer, renderer

    def work():
        owned = None
        try:
            with ppt_transfer.temporary_presentations() as session:
                # 只跟踪渲染器已确认由本次创建的进程，借用会话没有这个标记。
                owned = getattr(renderer._state, "app_owned_pid", None)
                return _paste_and_read(session, path, page, output)
        finally:
            if owned:
                _wait_owned_exit(owned)

    try:
        return ppt_transfer.call_with_timeout(work, timeout=90)
    except ppt_transfer.MaterialTransferError as exc:
        if exc.code == "timeout":
            raise TimeoutError("PowerPoint 插入或回读超时（90 秒），已停止自检") from exc
        raise


def _paste_and_read(session, path, page, output):
    """不选择活动窗口。只向本次创建的隐藏空白页粘贴，保存、关闭、重开后核实。"""
    from . import materials, ppt_transfer as transfer

    _require(Path(path).is_file(), f"{output.stem} 插入源文件不存在")
    snapshot = output.with_name(output.stem + "-source.pptx")
    shutil.copyfile(path, snapshot)
    materials.validate_pptx(snapshot)
    source = session.open(snapshot)
    try:
        target = session.new()
        try:
            slide = target.Slides.Add(1, 12)
            shapes = transfer._material_shapes(source, page)
            count = int(shapes.Count)
            expected = [int(shapes.Item(i).Type) for i in range(1, count + 1)]
            pasted = transfer._paste_material(shapes.Range(), slide)
            transfer._keep_on_slide(target, pasted)
            _require(int(pasted.Count) == count == int(slide.Shapes.Count), "插入形状数和素材不符")
            materials._save_deck(target, output)
        finally:
            session.close(target)
    finally:
        session.close(source)
    saved = session.open(output)
    try:
        actual = transfer._material_shapes(saved, 1)
        _require(int(actual.Count) == count, "重开临时稿后形状数不符")
        types = [int(actual.Item(i).Type) for i in range(1, count + 1)]
        _require(types == expected, "重开临时稿后形状类型与素材不符")
    finally:
        session.close(saved)
    return types


def _wait(app, ready, reason, timeout=120):
    deadline = time.monotonic() + timeout
    while not ready():
        _require(time.monotonic() < deadline, reason)
        app.processEvents()
        time.sleep(0.02)


def _download(tab, center, app):
    tab.phase2_btn.click()
    _wait(app, lambda: not center.busy(_SECOND), "等待第二期下载超时")
    return center.snapshot(_SECOND)


def _retry(tab, center, app):
    from . import team_materials as team

    with _disconnect_halfway() as fault:
        failed = _download(tab, center, app)
    _require(fault and failed["phase"] == "error",
             failed.get("error") or "未能在下载中途触发断开")
    _require(not team.is_installed(_SECOND) and not team.read_state(_SECOND),
             "中断后出现了不完整的安装记录")
    _require(tab.phase2_btn.isEnabled() and tab.phase2_btn.text() == "重试获取第二期",
             "下载中断后重试入口不可用")
    result = _download(tab, center, app)
    _require(result["phase"] == "done", result.get("error") or "第二期重试失败")
    _wait(app, lambda: tab._phase2_reader is not None, "安装后列表未刷新", 30)
    _require(team.verify_entry(team.read_state(_SECOND).get("current"), _SECOND),
             "第二期落盘文件校验失败")
    return {**fault, "version": result["version"], "project": 8214}


def _first(tab, root, tag):
    rows = [e for e in tab._view if e.source == "team"]
    _require(len(rows) == _FIRST_COUNT, f"第一期应有 {_FIRST_COUNT} 条，实际 {len(rows)} 条")
    order = [(e.item.id, e.item.page) for e in rows]
    types = _insert(*tab._target(rows[0]), root / f"{tag}.pptx")
    return {"count": len(rows), "order_sha256": hashlib.sha256(json.dumps(order).encode()).hexdigest(),
            "first_id": order[0][0], "shape_types": types}


def _second(tab, root):
    from . import team_materials as team

    rows = [e for e in tab._view if e.source == "phase2"]
    expected = sorted(tab._phase2_reader.items, key=lambda item: -item.score)
    _require(rows and expected[0].score > 0 and [e.item for e in rows] == expected,
             "第二期列表未按综合分稳定降序排列或缺少评分")
    _require(tab._view[0] is rows[0], "第二期最高分未出现在列表首位")
    _require(team.verify_pack_dir(tab._phase2_reader.folder) == len(rows), "第二期条数不符")
    types = _insert(*tab._target(rows[0]), root / "second.pptx")
    return {"count": len(rows), "first_id": rows[0].item.id, "score": rows[0].item.score,
            "shape_types": types}


def _exercise(root, scenario):
    from PySide6.QtWidgets import QApplication
    from . import components, imgtext_ocr, materials, team_materials as team
    from .ui.component_center import ComponentCenter
    from .ui.material_tab import MaterialTabWidget

    app = QApplication.instance() or QApplication([])
    center = ComponentCenter()
    # 禁止页面加载时额外发出后台版本查询，保留点击、下载、重试和刷新链路。
    center._checked.update(("materials", _SECOND))
    tab = None
    try:
        with scenario("first_before") as row:
            manifest = imgtext_ocr.fetch_manifest_from_sources(
                [("openx", imgtext_ocr.OPENX_BASE + "materials")], 15, "第一期团队素材包")
            team.install(manifest)
            tab = MaterialTabWidget(component_center=center)
            _wait(app, lambda: tab._loaded, "第一期列表未加载", 30)
            before = _first(tab, root, "before")
            row.update(before)
            favorite = materials.Material(uuid.uuid4().hex, "自检收藏")
            folder = tab.library.folder(favorite.id)
            folder.mkdir()
            shutil.copyfile(root / "before.pptx", folder / "material.pptx")
            tab.library._write(folder, favorite)
            tab.refresh_library()
            _wait(app, lambda: any(e.source == "mine" for e in tab._view), "收藏未加载", 30)
        with scenario("disconnect_retry") as row:
            row.update(_retry(tab, center, app))
        with scenario("download_sort_insert") as row:
            row.update(_second(tab, root))
        with scenario("first_unchanged") as row:
            after = _first(tab, root, "after")
            row.update(after)
            _require(before == after, "安装第二期后第一期数量、顺序或插入结果变化")
        with scenario("uninstall") as row:
            components.uninstall(_SECOND)
            center._apply(_SECOND, {"phase": "idle", "error": "", "version": ""})
            _wait(app, lambda: tab._phase2_reader is None, "卸载后列表未刷新", 30)
            _require(not components.is_installed(_SECOND) and tab.phase2_btn.isEnabled()
                     and tab.phase2_btn.text() == "获取第二期（可选）"
                     and not any(e.source == "phase2" for e in tab._view), "入口未恢复未安装状态")
            row["stage"] = "first_after_uninstall"
            _require(_first(tab, root, "uninstalled") == before, "卸载后第一期不可用")
            row["stage"] = "favorite_after_uninstall"
            mine = [e for e in tab._view if e.source == "mine" and e.item == favorite]
            _require(len(mine) == 1, "卸载后收藏丢失")
            types = _insert(*tab._target(mine[0]), root / "favorite.pptx")
            _require(types == before["shape_types"], "卸载后收藏插入不一致")
            row.update(first_count=before["count"], favorite_shapes=len(types), installed=False)
    finally:
        if tab is not None:
            _stop(center, tab)


def _stop(center, tab):
    # 等待下载与读取线程退出后再还原数据目录。
    center.cancel(_SECOND)
    worker = center._threads.get(_SECOND)
    if worker and worker.is_alive():
        worker.join(timeout=10)
    tab.shutdown()
    _require(not worker or not worker.is_alive(), "第二期下载线程收尾超时")
    for task in list(tab._tasks):
        _require(task.wait(5000), "素材列表读取线程收尾超时")


def run_materials2_selftest(argv: list[str]) -> int:
    args = argv[argv.index("--materials2-selftest") + 1:]
    if len(args) != 1 or Path(args[0]).suffix.lower() != ".json":
        return 2
    report = Path(args[0]).absolute()
    results = []

    @contextmanager
    def scenario(name):
        row = {"scenario": name, "ok": False, "error": ""}
        results.append(row)
        start = time.monotonic()
        try:
            yield row
            row["ok"] = True
        except Exception as exc:
            row["error"] = str(exc) or type(exc).__name__
            raise
        finally:
            row["sec"] = round(time.monotonic() - start, 3)

    try:
        with tempfile.TemporaryDirectory(prefix="pptd-materials-", ignore_cleanup_errors=True) as tmp:
            with _isolated(Path(tmp)) as data_dir:
                _exercise(data_dir, scenario)
    except Exception as exc:
        if not results or results[-1]["ok"]:
            results.append({"scenario": "environment", "ok": False, "sec": 0,
                            "error": str(exc) or type(exc).__name__})
    data = {"results": results, "all_pass": bool(results) and all(r["ok"] for r in results)}
    try:
        report.parent.mkdir(parents=True, exist_ok=True)
        report.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    except OSError:
        return 2
    return 0 if data["all_pass"] else 1
