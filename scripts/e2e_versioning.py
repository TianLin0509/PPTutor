"""E2E 真实验证：模拟用户用版本管理全流程（起真实 watcher 监听）。

隔离 data dir，不碰真实库。覆盖：
纳管 → 改存（真实文件事件，watcher 自动快照）→ 累积版本 → 恢复旧版 → 跨版本搜已删内容 → 误删找回。
"""
from __future__ import annotations

import os
import shutil
import sys
import tempfile
import time
import zipfile
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:  # noqa: BLE001
    pass

_tmp = tempfile.mkdtemp(prefix="pptxver_e2e_")
os.environ["PPTX_FINDER_DATA_DIR"] = str(Path(_tmp) / "appdata")

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tests"))
import fixtures_gen as fx  # noqa: E402

from pptx_finder.parser import parse_pptx  # noqa: E402
from pptx_finder.versioning import vault  # noqa: E402
from pptx_finder.versioning.manager import VersionManager  # noqa: E402

results: list[tuple[str, bool]] = []


def check(name: str, cond: bool) -> None:
    results.append((name, bool(cond)))
    print(f"{'PASS' if cond else 'FAIL'} | {name}")


def _text(path: str) -> str:
    return "".join(pg.raw_text for pg in parse_pptx(path).pages)


def _parts(path: Path) -> list[tuple[str, bytes]]:
    # Vault rebuilds the ZIP directory and timestamps. Compare every member,
    # including media, notes and relationships, not just the extracted text.
    with zipfile.ZipFile(path) as deck:
        return sorted((info.filename, deck.read(info)) for info in deck.infolist())


def main() -> int:
    work = Path(_tmp) / "work"
    work.mkdir(parents=True)
    p = work / "算力方案.pptx"
    fx.make_pptx(p, [{"body": "封面 算力方案"}, {"body": "第二页 量子计算 章节"}])
    first_bytes = p.read_bytes()
    first_parts = _parts(p)

    mgr = VersionManager()
    mgr.catch_up_root(str(work))  # 补录现存文件建首版
    check("补录建首版", len(mgr.list_versions(str(p))) == 1)

    did = vault.doc_id_for(str(p))
    # 新架构 watcher 走全盘 default_watch_paths（不含 Temp）；E2E 用隔离目录，
    # 直接对该目录起 watcher 验证「改存 → 自动快照」链路
    from pptx_finder.versioning.watcher import VaultWatcher
    watcher = VaultWatcher([str(work)], mgr.snapshot_now)
    watcher.start()
    try:
        # 模拟用户改内容后保存（覆盖原文件 = 真实文件系统事件）
        fx.make_pptx(p, [{"body": "封面 算力方案 v2"}, {"body": "第二页 改成 经典计算"}])
        time.sleep(2.8)  # 等防抖(1.5s)+ 快照
        check("保存后 watcher 全自动记一版（用户无感）", len(mgr.list_versions(str(p))) == 2)

        fx.make_pptx(p, [{"body": "终稿封面"}, {"body": "终稿正文"}, {"body": "新增第三页"}])
        time.sleep(2.8)
        check("再次保存累积到 3 版", len(mgr.list_versions(str(p))) == 3)
    finally:
        watcher.stop()  # 停 watcher，后续用 API 验证（避免监听干扰）

    vers = mgr.list_versions(str(p))  # ts 降序
    v_first = vers[-1]["version_id"]

    # 恢复最早版本
    restored = mgr.restore_to(str(p), v_first)
    if not restored:
        print("恢复被拒绝", mgr.last_restore_error())
    check("恢复首版 → 首版独有正文回到原稿", restored and "量子计算" in _text(str(p)))
    check("恢复首版 → 全部包内文件逐字节一致", _parts(p) == first_parts)
    print("ZIP 容器完全相同", p.read_bytes() == first_bytes, "包内文件数", len(first_parts))

    # 跨版本搜首版已没有的第二版内容
    hits = mgr.search_history("经典计算")
    check("跨版本搜到已删除的『经典计算』", any(h["doc_id"] == did for h in hits))

    # 误删找回
    p.unlink()
    check("原文件删除被识别", mgr.scan_deleted() >= 1)
    recovered = mgr.recover(did)
    check("从版本库找回文件（重建成功）", recovered and p.exists() and len(_text(str(p))) > 0)

    ok = sum(1 for _, c in results if c)
    print(f"\n=== E2E 版本管理: {ok}/{len(results)} 通过 ===")
    shutil.rmtree(_tmp, ignore_errors=True)
    return 0 if ok == len(results) else 1


if __name__ == "__main__":
    sys.exit(main())
