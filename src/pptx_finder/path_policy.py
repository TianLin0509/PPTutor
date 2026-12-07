"""Shared path policy for full scans, live events and filename layers."""
from __future__ import annotations

import os
import tempfile
import threading
import time
from collections import OrderedDict
from pathlib import Path
from typing import Iterable

from . import config

_PROJECT_MARKERS = (
    "package.json",
    "pyproject.toml",
    "Cargo.toml",
    "go.mod",
    ".git",
)
_PROJECT_OUTPUT_DIRS = frozenset({"dist", "build", "out", "target", "artifacts"})
_TRUE_VALUES = {"1", "true", "yes", "on"}
_MARKER_CACHE_TTL_SEC = 2.0
_MARKER_CACHE_MAX = 4096
_GIT_CACHE_MAX = 8192
_WECHAT_ROOT_NAMES = {"xwechat_files", "wechat files"}
_WECHAT_NON_ACCOUNTS = {
    "all_users", "backup", "apm_record", "business", "cache", "config", "db_storage",
    "resource", "temp", "attach", "video", "migrate", "msgattach", "customemotion",
    "applet", "wmpf", "radium",
}
_WECHAT_TRANSFER_PARENTS = {"msg", "filestorage"}
_WECHAT_ATTACH_PARENTS = {("msg", "attach"), ("filestorage", "msgattach")}
_WECHAT_ATTACH_SKIP_DIRS = {
    "img", "image", "images", "thumb", "thum", "video", "v", "voice",
    "customemotion", "temp", "cache", "general",
}

_known_project_roots: OrderedDict[str, tuple[bool, float]] = OrderedDict()
_git_roots: OrderedDict[str, tuple[str, float]] = OrderedDict()
_known_project_roots_lock = threading.Lock()


def _norm(path: str | os.PathLike[str]) -> str:
    return os.path.normcase(os.path.abspath(os.fspath(path)))


def _under(path: str | os.PathLike[str], root: str | os.PathLike[str]) -> bool:
    return _under_normalized(_norm(path), _norm(root))


def _under_normalized(path: str, root: str) -> bool:
    return path == root or path.startswith(root.rstrip(os.sep) + os.sep)


def is_temporary_file(name: str) -> bool:
    return name.startswith("~$") or name.casefold().startswith(".pptdoctor-snapshot-")


def _wechat_subpath(directory: str) -> list[str] | None:
    parts = directory.replace("\\", "/").casefold().split("/")
    for i, part in enumerate(parts):
        if part in _WECHAT_ROOT_NAMES:
            return parts[i + 1:]
    return None


def _is_year_month_dir(segment: str) -> bool:
    return (
        len(segment) == 7
        and segment[4] == "-"
        and segment[:4].isdigit()
        and segment[5:].isdigit()
    )


def _wechat_directory_allowed(parts: list[str]) -> bool:
    if not parts:
        return True
    if parts[0] in _WECHAT_NON_ACCOUNTS:
        return False
    if len(parts) == 1:
        return True
    if parts[1] not in _WECHAT_TRANSFER_PARENTS:
        return False
    if len(parts) == 2 or parts[2] == "file":
        return True
    if (parts[1], parts[2]) not in _WECHAT_ATTACH_PARENTS:
        return False
    tail = parts[3:]
    if any(seg in _WECHAT_ATTACH_SKIP_DIRS for seg in tail):
        return False
    # 微信 4.0 合并转发聊天记录中的附件落地在 msg/attach/<hash>/<YYYY-MM>/Rec/<id>/F/<n>/...
    # （旧版或无月份层可能落在 .../Rec/<id>/F/... 或 FileStorage/MsgAttach/<hash>/File/...）。
    # 立即剪掉 Img/Thumb/Video 等海量缩略图目录，只允许向 Rec/.../F 或 File 下探。
    if len(tail) <= 1:
        return True
    if tail[1] == "file":
        return True
    if tail[1] == "rec":
        return len(tail) <= 3 or tail[3] in ("f", "file")
    if _is_year_month_dir(tail[1]):
        if len(tail) == 2:
            return True
        if tail[2] == "file":
            return True
        if tail[2] == "rec":
            return len(tail) <= 4 or tail[4] in ("f", "file")
    return False


def _wechat_files_allowed(parts: list[str]) -> bool:
    if len(parts) < 3 or not _wechat_directory_allowed(parts):
        return False
    if parts[2] == "file":
        return True
    if (parts[1], parts[2]) not in _WECHAT_ATTACH_PARENTS:
        return False
    tail = parts[3:]
    if len(tail) >= 2 and tail[1] == "file":
        return True
    if len(tail) >= 4 and tail[1] == "rec" and tail[3] in ("f", "file"):
        return True
    if len(tail) >= 3 and _is_year_month_dir(tail[1]):
        if tail[2] == "file":
            return True
        if len(tail) >= 5 and tail[2] == "rec" and tail[4] in ("f", "file"):
            return True
    return False


class IndexPathPolicy:
    """Resolve roots once. Directory rules can be applied without disk probes."""

    def __init__(self, roots=(), *, excludes=None, exclude_roots=None):
        self._excluded_names = (config.EXCLUDE_DIR_NAMES if excludes is None
                                else {name.casefold() for name in excludes})
        if exclude_roots is None:
            exclude_roots = (config.data_dir(),)
        self._hard_roots = tuple(_norm(root) for root in exclude_roots)
        self._temp_roots = system_temp_roots()
        self._home_prefix = _norm(Path.home()).rstrip(os.sep) + os.sep
        self._claude_projects = os.path.join(self._home_prefix, ".claude", "projects") + os.sep
        self._explicit_roots = tuple(
            root for root in dict.fromkeys(map(_norm, roots))
            if os.path.splitdrive(root)[1].strip("\\/")
        )
        self._runtime_roots = tuple(sorted(
            (root for root in self._explicit_roots
             if self._runtime_directory(root) or self._home_runtime_directory(root)),
            key=len, reverse=True,
        ))
        self._output_roots = tuple(
            root for root in self._explicit_roots
            if not _PROJECT_OUTPUT_DIRS.isdisjoint(root.replace("\\", "/").casefold().split("/"))
        )
        self._wechat_roots = tuple(
            root for root in self._explicit_roots
            if (parts := _wechat_subpath(root)) is not None
            and not _wechat_files_allowed(parts)
        )
        self._vault_root = ""
        self._vault_revision = -1
        self.refresh_vault()

    def refresh_vault(self) -> bool:
        revision = config.version_vault_revision()
        if revision == self._vault_revision:
            return False
        vault = config.get_version_vault_dir()
        self._vault_root = _norm(vault) if vault else ""
        self._vault_revision = revision
        return True

    def vault_changed(self) -> bool:
        return config.version_vault_revision() != self._vault_revision

    def cache_key(self) -> tuple:
        return (self._explicit_roots, self._hard_roots, self._temp_roots,
                self._vault_root, self._home_prefix, _include_all_project_outputs())

    def _runtime_directory(self, directory: str) -> bool:
        folded = directory.replace("\\", "/").casefold().strip("/")
        parts = folded.split("/")
        for i, part in enumerate(parts):
            if part in self._excluded_names or part.startswith(config.EXCLUDE_DIR_PREFIXES):
                return True
            if (part in config.EXCLUDE_AGENT_HOME and i + 1 < len(parts)
                    and parts[i + 1] in ("cache", "worktrees")):
                return True
        appdata = "/" + folded + "/"
        if any(part in appdata for part in config.EXCLUDE_RUNTIME_PATHS):
            return True
        if any(parts[i] in ("gh-runner", "actions-runner") and part in ("_work", "_diag")
               for i, part in enumerate(parts[1:])):
            return True
        if "/appdata/local/" not in appdata:
            return False
        if any(f"/appdata/local/{suffix}/" in appdata for suffix in config.EXCLUDE_APPDATA_LOCAL):
            return True
        package = appdata.partition("/appdata/local/packages/")[2].split("/", 2)
        return len(package) > 1 and package[1] in config.EXCLUDE_PACKAGE_CACHE_DIRS

    def _home_runtime_directory(self, directory: str) -> bool:
        if not directory.startswith(self._home_prefix):
            return False
        relative = directory[len(self._home_prefix):].replace("\\", "/").casefold()
        agent, _, subpath = relative.partition("/")
        if any(subpath == item or subpath.startswith(item + "/")
               for item in config.EXCLUDE_AGENT_HOME.get(agent, ())):
            return True
        if agent == ".claude" and subpath.startswith("projects/"):
            project_parts = subpath.split("/", 3)
            return len(project_parts) >= 3 and project_parts[2] != "memory"
        return False

    def skips_claude_transcripts(self, directory: str) -> bool:
        """Only direct JSONL logs in a home Claude project are transcripts."""
        normalized = os.path.normcase(directory)
        if not normalized.startswith(self._claude_projects):
            return False
        slug = normalized[len(self._claude_projects):].rstrip(os.sep)
        return bool(slug) and os.sep not in slug

    def _skip_directory(self, directory: str, *, check_project: bool) -> bool:
        if self._vault_root and _under_normalized(directory, self._vault_root):
            return True
        if any(_under_normalized(directory, root) for root in self._hard_roots):
            return True
        explicit = next((r for r in self._runtime_roots if _under_normalized(directory, r)), "")
        if self._runtime_directory(directory[len(explicit):]):
            return True
        if self._home_runtime_directory(directory) and not self._home_runtime_directory(explicit):
            return True
        drive, tail = os.path.splitdrive(directory)
        head = tail.lstrip("\\/").split(os.sep, 1)[0]
        top_temp = (drive + os.sep + head,) if drive and head.casefold() in {"temp", "tmp"} else ()
        for root in (*self._temp_roots, *top_temp):
            if _under_normalized(directory, root) and not any(
                    _under_normalized(r, root) and _under_normalized(directory, r)
                    for r in self._explicit_roots):
                return True
        wechat = _wechat_subpath(directory)
        if (wechat is not None and not _wechat_directory_allowed(wechat)
                and not any(_under_normalized(directory, r) for r in self._wechat_roots)):
            return True
        # Most paths cannot be generated output. Avoid constructing Path objects for them.
        if check_project and not _PROJECT_OUTPUT_DIRS.isdisjoint(
                directory.replace("\\", "/").casefold().split("/")):
            return is_project_output_path(directory, explicit_output_roots=self._output_roots)
        return False

    def file_extensions(self, directory: str, *, check_project: bool = True) -> frozenset[str] | None:
        """Allowed child-file extensions in an admitted normalized directory."""
        wechat = _wechat_subpath(directory)
        if wechat is not None and not any(_under_normalized(directory, r) for r in self._wechat_roots):
            if not _wechat_files_allowed(wechat):
                return frozenset()
            if (wechat[1], wechat[2]) in _WECHAT_ATTACH_PARENTS:
                return config.REPO_DOCUMENT_EXTS
        if check_project:
            git_root = _containing_git_root(directory)
            if git_root and not any(_under_normalized(r, git_root) and _under_normalized(directory, r)
                                    for r in self._explicit_roots):
                return config.REPO_DOCUMENT_EXTS
        return None

    def skip_normalized(self, path: str, *, is_dir: bool, check_project: bool = True) -> bool:
        directory, name = (path, "") if is_dir else os.path.split(path)
        if self._skip_directory(directory, check_project=check_project):
            return True
        if is_dir:
            return False
        if is_temporary_file(name) or (name.casefold().endswith(".jsonl")
                                       and self.skips_claude_transcripts(directory)):
            return True
        ext = os.path.splitext(name)[1].lower()
        if ext in config.REPO_DOCUMENT_EXTS:
            allowed = self.file_extensions(directory, check_project=False)
        else:
            allowed = self.file_extensions(directory, check_project=check_project)
        return allowed is not None and ext not in allowed

    def skip(self, path, *, is_dir=False, check_project=True):
        return self.skip_normalized(_norm(path), is_dir=is_dir, check_project=check_project)


def system_temp_roots() -> tuple[str, ...]:
    """这台机器真实的临时目录（已归一化）。%TEMP% 可以被改到 AppData 之外。

    盘符根或用户主目录这种异常配置不算，否则一个写错的环境变量会排除整个盘。
    """
    candidates = [os.environ.get("TEMP"), os.environ.get("TMP"), tempfile.gettempdir()]
    home = _norm(os.path.expanduser("~"))
    out: list[str] = []
    for value in candidates:
        if not value:
            continue
        normal = _norm(value)
        if not os.path.splitdrive(normal)[1].strip("/" + chr(92)) or normal == home:
            continue
        if normal not in out:
            out.append(normal)
    return tuple(out)


def _include_all_project_outputs() -> bool:
    # Keep the original variable as a compatibility alias for existing users.
    for name in ("PPTUTOR_INCLUDE_PROJECT_OUTPUTS", "PPTUTOR_INCLUDE_PROJECT_DIST"):
        if os.environ.get(name, "").strip().lower() in _TRUE_VALUES:
            return True
    return False


def _project_root_has_marker(root: Path) -> bool:
    key = _norm(root)
    now = time.monotonic()
    with _known_project_roots_lock:
        cached = _known_project_roots.get(key)
        if cached is not None and now - cached[1] < _MARKER_CACHE_TTL_SEC:
            _known_project_roots.move_to_end(key)
            return cached[0]
    found = any((root / marker).exists() for marker in _PROJECT_MARKERS)
    with _known_project_roots_lock:
        _known_project_roots[key] = (found, now)
        _known_project_roots.move_to_end(key)
        if len(_known_project_roots) > _MARKER_CACHE_MAX:
            _known_project_roots.popitem(last=False)
    return found


def _containing_git_root(directory: str) -> str:
    """Cache both repository and ordinary directories, including ancestors."""
    now = time.monotonic()
    missing = []
    found = ""
    while directory:
        with _known_project_roots_lock:
            cached = _git_roots.get(directory)
            if cached is not None and now < cached[1]:
                _git_roots.move_to_end(directory)
                found, expires = cached
                break
        missing.append(directory)
        # `.git` is a file in linked worktrees and submodules.
        if os.path.exists(os.path.join(directory, ".git")):
            found = directory
            break
        parent = os.path.dirname(directory)
        if parent == directory:
            break
        directory = parent
    else:
        cached = None
    if missing:
        expires = cached[1] if cached is not None and now < cached[1] else now + _MARKER_CACHE_TTL_SEC
        with _known_project_roots_lock:
            for key in reversed(missing):
                _git_roots[key] = (found, expires)
                _git_roots.move_to_end(key)
            while len(_git_roots) > _GIT_CACHE_MAX:
                _git_roots.popitem(last=False)
    return found


def invalidate_project_marker_cache() -> None:
    """A new full scan must see markers created since the previous scan."""
    with _known_project_roots_lock:
        _known_project_roots.clear()
        _git_roots.clear()


def _detected_project_output_root(path: str | os.PathLike[str]) -> Path | None:
    absolute = Path(os.path.abspath(os.fspath(path)))
    parts = absolute.parts
    # Prefer the nearest output directory for nested projects.
    for index in range(len(parts) - 1, 0, -1):
        if parts[index].casefold() not in _PROJECT_OUTPUT_DIRS:
            continue
        project_root = Path(*parts[:index])
        if _project_root_has_marker(project_root):
            return Path(*parts[:index + 1])
    return None


def explicit_project_output_roots(
    roots: Iterable[str | os.PathLike[str]] | None,
) -> tuple[str, ...]:
    """Return explicit roots which themselves sit inside project outputs."""
    selected: list[str] = []
    for root in roots or ():
        if _detected_project_output_root(root) is None:
            continue
        normal = _norm(root)
        if normal not in selected:
            selected.append(normal)
    return tuple(selected)


def project_output_root(
    path: str | os.PathLike[str],
    *,
    explicit_output_roots: Iterable[str | os.PathLike[str]] = (),
) -> Path | None:
    """Return the containing generated project-output root, unless opted in."""
    if _include_all_project_outputs():
        return None
    output_root = _detected_project_output_root(path)
    if output_root is None:
        return None
    if any(_under(path, root) for root in explicit_output_roots):
        return None
    return output_root


def is_project_output_path(
    path: str | os.PathLike[str],
    *,
    explicit_output_roots: Iterable[str | os.PathLike[str]] = (),
) -> bool:
    return project_output_root(
        path,
        explicit_output_roots=explicit_output_roots,
    ) is not None


# Backward-compatible names used by tests and any local integrations.  They now
# cover all recognised project output folders, not only a directory named dist.
def project_dist_root(path: str | os.PathLike[str]) -> Path | None:
    return project_output_root(path)


def is_project_dist_path(path: str | os.PathLike[str]) -> bool:
    return is_project_output_path(path)
