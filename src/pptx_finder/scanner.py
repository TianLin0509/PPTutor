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


class ScannedPath(type(Path())):
    """扫描产出的路径，顺带记着列目录时拿到的文件属性（大小、修改时间、文件属性位）。

    Windows 上列目录（FindFirstFile）本来就返回这些属性；原来扫描对每个文件再
    `Path.stat()` 一次（打开文件句柄再查），2026-12-09 真机剖析占全盘扫描 CPU 的 24%。
    第一次 `stat()` 直接返回列目录时的属性，之后再调用就照常去查——所以只有「刚扫到、
    马上用」这一次沿用，晚些时候再问拿到的仍是最新值。
    """

    def stat(self, *, follow_symlinks=True):
        cached = self.__dict__.pop("_scan_stat", None)
        if cached is not None and follow_symlinks:
            return cached
        return super().stat(follow_symlinks=follow_symlinks)


def _scanned(dirpath: str, entry, *, live: bool = False) -> Path:
    """live=True（要建内容索引的文档类型）时不沿用目录项属性。

    NTFS 目录项里的大小/时间对「正被写入、句柄还开着」的文件可能是旧的（真机比对
    10 万个文件里 23 个日志文件如此）。文件名索引不在乎这点偏差，而文档的「有没有变」
    判断要准，所以文档类型仍实时 stat（它们只占极少数）。
    """
    path = ScannedPath(dirpath, entry.name)
    if live:
        return path
    try:
        # 普通文件：属性来自目录项，不发系统调用；符号链接会跟随（与 Path.stat 一致）
        path.__dict__["_scan_stat"] = entry.stat()
    except OSError:
        pass
    return path


def _walk(top: str, onerror=None):
    """与 os.walk(top, topdown=True, followlinks=False) 相同的遍历顺序与剪枝语义，
    额外给出目录项：(dirpath, 子目录名列表, 文件目录项列表, 子目录名→目录项)。

    os.walk 只给名字，调用方再对每个子目录做 islink / isjunction、对每个文件做 stat，
    都是额外的系统调用；目录项里这些信息本来就有。
    """
    stack = [os.fspath(top)]
    while stack:
        top = stack.pop()
        try:
            scandir_it = os.scandir(top)
        except OSError as error:
            if onerror is not None:
                onerror(error)
            continue
        dirs: list[str] = []
        dir_entries: dict[str, os.DirEntry] = {}
        files: list[os.DirEntry] = []
        cont = False
        with scandir_it:
            while True:
                try:
                    try:
                        entry = next(scandir_it)
                    except StopIteration:
                        break
                except OSError as error:
                    if onerror is not None:
                        onerror(error)
                    cont = True
                    break
                try:
                    is_dir = entry.is_dir()
                except OSError:
                    is_dir = False
                if is_dir:
                    dirs.append(entry.name)
                    dir_entries[entry.name] = entry
                else:
                    files.append(entry)
        if cont:
            continue
        yield top, dirs, files, dir_entries
        for dirname in reversed(dirs):
            entry = dir_entries.get(dirname)
            try:
                link = entry.is_symlink() if entry is not None else os.path.islink(
                    os.path.join(top, dirname))
            except OSError:
                link = False
            if not link:
                stack.append(os.path.join(top, dirname))


def _is_junction(entry, fallback_path: str) -> bool:
    if entry is not None:
        probe = getattr(entry, "is_junction", None)
        if callable(probe):
            try:
                return bool(probe())
            except OSError:
                pass
    return os.path.isjunction(fallback_path)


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
        for dirpath, dirnames, file_entries, dir_entries in _walk(root, onerror=scan_error_cb):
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
                        and not _is_junction(dir_entries.get(name), os.path.join(dirpath, name))):
                    children.append(name)
            dirnames[:] = children
            if dir_cb is not None:
                # 文件夹本身也要能按名字搜到（Everything 的行为）。放在剪枝之后，
                # 所以被排除的目录不会混进来；也在 yield 文件之前，顺序不重要但
                # 保证每个走到这里的目录都恰好上报一次。
                dir_cb(dirpath)
            if not file_entries:
                continue
            skip_transcripts = policy.skips_claude_transcripts(normal)
            extensions = policy.file_extensions(normal, check_project=check_git)
            for entry in file_entries:
                fn = entry.name
                if is_temporary_file(fn) or (skip_transcripts and fn.casefold().endswith(".jsonl")):
                    continue
                ext = os.path.splitext(fn)[1].lower()
                if extensions is None and inventory_all:
                    yield _scanned(dirpath, entry, live=ext in allowed_exts)
                    continue
                if (extensions is None or ext in extensions) and (inventory_all or ext in allowed_exts):
                    yield _scanned(dirpath, entry, live=ext in allowed_exts)
        if scan_progress_cb is not None:
            scan_progress_cb(directories_seen, root)
