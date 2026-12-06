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
# These Agent homes can contain user-authored skills alongside runtime state.
_AGENT_HOME_DIRS = frozenset({".claude", ".codex"})
_TRUE_VALUES = {"1", "true", "yes", "on"}
_MARKER_CACHE_TTL_SEC = 2.0
_MARKER_CACHE_MAX = 4096

_known_project_roots: OrderedDict[str, tuple[bool, float]] = OrderedDict()
_known_project_roots_lock = threading.Lock()


def _norm(path: str | os.PathLike[str]) -> str:
    return os.path.normcase(os.path.abspath(os.fspath(path)))


def _under(path: str | os.PathLike[str], root: str | os.PathLike[str]) -> bool:
    return _under_normalized(_norm(path), _norm(root))


def _under_normalized(path: str, root: str) -> bool:
    return path == root or path.startswith(root.rstrip(os.sep) + os.sep)


def is_temporary_file(name: str) -> bool:
    return name.startswith("~$") or name.casefold().startswith(".pptdoctor-snapshot-")


class IndexPathPolicy:
    """Resolve roots once. Directory rules can be applied without disk probes."""

    def __init__(self, roots=(), *, excludes=None, exclude_roots=None):
        self._excluded_names = (config.EXCLUDE_DIR_NAMES if excludes is None
                                else {name.casefold() for name in excludes})
        if exclude_roots is None:
            exclude_roots = (config.data_dir(),)
        self._hard_roots = tuple(_norm(root) for root in exclude_roots)
        self._temp_roots = system_temp_roots()
        self._explicit_roots = tuple(dict.fromkeys(_norm(root) for root in roots))
        self._runtime_roots = tuple(sorted(
            (root for root in self._explicit_roots if self._runtime_directory(root)),
            key=len, reverse=True,
        ))
        self._output_roots = tuple(
            root for root in self._explicit_roots
            if not _PROJECT_OUTPUT_DIRS.isdisjoint(root.replace("\\", "/").casefold().split("/"))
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
                self._vault_root, _include_all_project_outputs())

    def _runtime_directory(self, directory: str, *, allow_skill_parent=False) -> bool:
        folded = directory.replace("\\", "/").casefold().strip("/")
        parts = folded.split("/")
        for i, part in enumerate(parts):
            if part in _AGENT_HOME_DIRS:
                child = parts[i + 1] if i + 1 < len(parts) else ""
                if child == "skills" or (not child and allow_skill_parent):
                    continue
            if part in self._excluded_names or part.startswith(config.EXCLUDE_DIR_PREFIXES):
                return True
        appdata = "/" + folded + "/"
        if "/appdata/local/" in appdata:
            return any(f"/appdata/local/{suffix}/" in appdata
                       for suffix in config.EXCLUDE_APPDATA_LOCAL)
        return False

    def skip_normalized(self, path: str, *, is_dir: bool, check_project: bool = True) -> bool:
        if self._vault_root and _under_normalized(path, self._vault_root):
            return True
        if any(_under_normalized(path, root) for root in self._hard_roots):
            return True
        directory, name = (path, "") if is_dir else os.path.split(path)
        if is_temporary_file(name):
            return True
        explicit = next((r for r in self._runtime_roots if _under_normalized(path, r)), "")
        if self._runtime_directory(directory[len(explicit):], allow_skill_parent=is_dir):
            return True
        for root in self._temp_roots:
            if _under_normalized(path, root) and not any(
                    _under_normalized(r, root) and _under_normalized(path, r)
                    for r in self._explicit_roots):
                return True
        # Most paths cannot be generated output. Avoid constructing Path objects for them.
        if check_project and not _PROJECT_OUTPUT_DIRS.isdisjoint(
                path.replace("\\", "/").casefold().split("/")):
            return is_project_output_path(path, explicit_output_roots=self._output_roots)
        return False

    def skip(self, path, *, is_dir=False, check_project=True):
        return self.skip_normalized(_norm(path), is_dir=is_dir, check_project=check_project)

    def excludes_direct_files(self, directory: str) -> bool:
        """A mixed Agent home can have searchable children and excluded direct files."""
        return (os.path.basename(directory).casefold() in _AGENT_HOME_DIRS
                and self.skip(os.path.join(directory, "_")))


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


def invalidate_project_marker_cache() -> None:
    """A new full scan must see markers created since the previous scan."""
    with _known_project_roots_lock:
        _known_project_roots.clear()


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
