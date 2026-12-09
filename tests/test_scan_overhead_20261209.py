"""2026-12-09 全盘扫描：复用 scandir 目录项属性，结果与原 os.walk 实现逐条一致。"""
from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path

import pytest

from pptx_finder import scanner
from pptx_finder.scanner import iter_ppt_files

NOWIN = 0x08000000


def _tree(root: Path) -> None:
    for rel in ("a/x.pptx", "a/b/y.txt", "a/b/c/z.docx", "d/w.pptx", "d/~$lock.pptx", "e.md"):
        p = root / rel
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_bytes(b"data-" + rel.encode())
    (root / "empty").mkdir()


def _reference(roots, **kw):
    """原实现：os.walk + isjunction + 逐文件 Path。"""
    saved = scanner._walk

    def os_walk_shim(top, onerror=None):
        for dirpath, dirnames, filenames in os.walk(top, topdown=True, onerror=onerror):
            entries = {e.name: e for e in os.scandir(dirpath)}
            files = [entries[n] for n in filenames if n in entries]
            yield dirpath, dirnames, files, {}
    scanner._walk = os_walk_shim
    try:
        return [str(p) for p in iter_ppt_files(roots, **kw)]
    finally:
        scanner._walk = saved


@pytest.mark.parametrize("inventory_all", [False, True])
def test_scan_output_matches_os_walk_order_and_content(tmp_path, inventory_all):
    root = tmp_path / "root"
    _tree(root)
    if sys.platform == "win32":
        subprocess.run(["cmd", "/c", "mklink", "/J", str(root / "j"), str(root / "a")],
                       creationflags=NOWIN, capture_output=True)
    kw = dict(inventory_all=inventory_all, exclude_roots=[str(tmp_path / "appdata")])
    new = [str(p) for p in iter_ppt_files([str(root)], **kw)]
    assert new == _reference([str(root)], **kw)
    assert not any(os.sep + "j" + os.sep in p for p in new)        # 目录联接照旧不进
    assert new                                                     # 确实扫到了东西


def test_first_stat_reuses_listing_then_goes_live(tmp_path, monkeypatch):
    root = tmp_path / "root"
    _tree(root)
    found = [p for p in iter_ppt_files([str(root)], exclude_roots=[str(tmp_path / "x")],
                                      inventory_all=True)
             if p.name == "e.md"]
    assert found and isinstance(found[0], scanner.ScannedPath)
    p = found[0]
    calls = []
    real_stat = os.stat
    monkeypatch.setattr(os, "stat", lambda *a, **k: calls.append(a) or real_stat(*a, **k))
    first = p.stat()
    assert calls == [] and first.st_size == len(b"data-e.md")
    p.write_bytes(b"longer-content-now")
    second = p.stat()                                              # 之后照常实时查询
    assert second.st_size == len(b"longer-content-now")


def test_unreadable_entry_stat_falls_back_to_live_stat(tmp_path):
    class Boom:
        name = "f.pptx"

        def stat(self):
            raise OSError("gone")
    p = scanner._scanned(str(tmp_path), Boom())
    (tmp_path / "f.pptx").write_bytes(b"abc")
    assert p.stat().st_size == 3


def test_document_types_always_stat_live(tmp_path, monkeypatch):
    root = tmp_path / "root"
    _tree(root)
    deck = [p for p in iter_ppt_files([str(root)], exclude_roots=[str(tmp_path / "x")],
                                      inventory_all=True) if p.name == "x.pptx"][0]
    assert "_scan_stat" not in deck.__dict__          # 文档类型：stat 照常实时查询
