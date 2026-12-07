"""磁盘扫描：枚举 .pptx/.ppt，剪枝排除目录。"""
from __future__ import annotations

import ctypes
import os
import string
import time
from collections.abc import Callable, Iterator
from pathlib import Path

from .config import REPO_DOCUMENT_EXTS, SUPPORTED_EXTS, data_dir
from .path_policy import IndexPathPolicy, invalidate_project_marker_cache, is_temporary_file

DRIVE_REMOVABLE = 2
DRIVE_FIXED = 3
#: 会自动纳入索引的盘类型。可移动盘（U 盘、移动硬盘）也算——Everything 同样索引
#: 它们，而「插上 U 盘却搜不到里面的东西」正是用户会当成 bug 的行为。
#: 拔掉之后那些条目会在结果显示前的存在性检查里自然消失，不会留下幽灵。
#: 网络盘（DRIVE_REMOTE=4）仍然不自动扫：一次全盘遍历可能要走很久的网络，
#: 需要用户在设置里显式把 UNC 路径加成索引根。
_INDEXED_DRIVE_TYPES = (DRIVE_FIXED, DRIVE_REMOVABLE)
# v7: NameStore size u32→u64；v8: 排除真实 %TEMP%、构建缓存，不再顺着目录联接重复扫
# v9: unify source exclusions for generated runtime data and custom vaults.
# v10: keep documents in repositories and transferred files in chat storage.
SCAN_POLICY_VERSION = "10"


def fixed_drives() -> list[str]:
    """返回所有会自动索引的本地磁盘根（固定盘 + 可移动盘）。"""
    drives: list[str] = []
    try:
        bitmask = ctypes.windll.kernel32.GetLogicalDrives()
        for i, letter in enumerate(string.ascii_uppercase):
            if not (bitmask & (1 << i)):
                continue
            root = f"{letter}:\\"
            if ctypes.windll.kernel32.GetDriveTypeW(root) not in _INDEXED_DRIVE_TYPES:
                continue
            if not os.path.isdir(root):
                continue    # 读卡器插着但没插卡：盘符在，根目录打不开
            drives.append(root)
    except Exception:  # noqa: BLE001 非 Windows 或调用失败时回退
        pass
    return drives or [str(Path.home())]


def iter_ppt_files(
    roots: list[str],
    excludes: set[str] | None = None,
    exclude_roots: list[str] | None = None,
    supported_exts: tuple[str, ...] | set[str] | None = None,
    scan_progress_cb: Callable[[int, str], None] | None = None,
    scan_error_cb: Callable[[OSError], None] | None = None,
    inventory_all: bool = False,
    dir_cb: Callable[[str], None] | None = None,
) -> Iterator[Path]:
    """遍历 roots，产出受支持的演示文稿路径，剪枝排除目录与临时锁文件。"""
    # inventory_all=True 时不按扩展名过滤，由调用方分类。
    allowed_exts = {
        e.lower() for e in (SUPPORTED_EXTS if supported_exts is None else supported_exts)
    }
    check_git = inventory_all or not allowed_exts <= REPO_DOCUMENT_EXTS
    invalidate_project_marker_cache()
    own_roots = (data_dir(),) if exclude_roots is None else exclude_roots
    policy = IndexPathPolicy(roots, excludes=excludes, exclude_roots=own_roots)
    directories_seen = 0
    last_progress_at = 0.0
    for root in roots:
        policy.refresh_vault()
        if policy.skip(root, is_dir=True):
            continue
        for dirpath, dirnames, filenames in os.walk(
            root,
            topdown=True,
            onerror=scan_error_cb,
        ):
            directories_seen += 1
            if scan_progress_cb is not None:
                now = time.monotonic()
                if directories_seen == 1 or now - last_progress_at >= 0.5:
                    scan_progress_cb(directories_seen, dirpath)
                    last_progress_at = now
            normal = os.path.normcase(os.path.abspath(dirpath))
            if policy.refresh_vault() and policy.skip_normalized(normal, is_dir=True):
                dirnames[:] = []
                continue
            children = []
            for name in dirnames:
                child = os.path.join(normal, os.path.normcase(name))
                if (not policy.skip_normalized(child, is_dir=True)
                        and not os.path.isjunction(os.path.join(dirpath, name))):
                    children.append(name)
            dirnames[:] = children
            if dir_cb is not None:
                # 文件夹本身也要能按名字搜到（Everything 的行为）。放在剪枝之后，
                # 所以被排除的目录不会混进来；也在 yield 文件之前，顺序不重要但
                # 保证每个走到这里的目录都恰好上报一次。
                dir_cb(dirpath)
            if not filenames:
                continue
            skip_transcripts = policy.skips_claude_transcripts(normal)
            extensions = policy.file_extensions(normal, check_project=check_git)
            for fn in filenames:
                if is_temporary_file(fn) or (skip_transcripts and fn.casefold().endswith(".jsonl")):
                    continue
                if extensions is None and inventory_all:
                    yield Path(dirpath) / fn
                    continue
                ext = os.path.splitext(fn)[1].lower()
                if (extensions is None or ext in extensions) and (inventory_all or ext in allowed_exts):
                    yield Path(dirpath) / fn
        if scan_progress_cb is not None:
            scan_progress_cb(directories_seen, root)
