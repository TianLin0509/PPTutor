"""主窗口：搜索框 + 结果列表 + 右侧预览卡，左侧导航轨串起概览 / 版本 / 健康 / 报告 / 设置。

交互优先是这个文件的第一约束：搜索、翻页、打开文件永远不能被后台索引、
渲染或版本维护挡住——重活一律丢后台线程，主线程只做装配与状态切换。
"""
from __future__ import annotations

import datetime
import html
import logging
import math
import os
import re
from collections import deque

import sys
import time

from PySide6.QtCore import QEvent, QMimeData, QObject, QPoint, QPropertyAnimation, QRect, QRectF, QSize, Qt, QStringListModel, QTimer, QUrl, Signal
from PySide6.QtGui import QAction, QColor, QCursor, QDrag, QFontMetrics, QGuiApplication, QIcon, QImage, QKeySequence, QPainter, QPen, QPixmap, QShortcut
from PySide6.QtWidgets import (
    QAbstractSpinBox, QApplication, QComboBox, QCompleter, QDialog, QFrame, QGraphicsOpacityEffect, QHBoxLayout, QInputDialog, QLabel, QLineEdit, QListWidget,
    QListWidgetItem, QMainWindow, QMenu, QProgressBar, QPushButton, QScrollArea,
    QPlainTextEdit, QSizePolicy, QSplitter, QStackedWidget, QTextEdit, QToolButton, QVBoxLayout, QWidget,
)

try:
    import ctypes
    from ctypes import wintypes
    _WIN = sys.platform == "win32"
except Exception:  # noqa: BLE001
    _WIN = False

from .. import actions, db, history, hot_names, indexer as indexer_mod, namestore, renderer as renderer_mod, search as search_mod, __version__
from ..config import (
    DOCX_EXT, PDF_EXT, PPTX_EXT, PPT_EXTS, SUPPORTED_EXTS, db_path as cfg_db_path,
    enabled_index_exts as cfg_enabled_index_exts, ext_path,
    ensure_completed_index_feature_signature,
    feature_signature_needs_rescan,
    get_completed_index_feature_signature,
    get_document_search_enabled, get_font_family, get_font_scale, get_hotkey,
    get_index_all_files,
    get_search_exact_match, get_smart_grouping_enabled, get_theme,
    set_search_exact_match,
    GEOMETRY_VERSION, get_window_geometry, set_window_geometry,
    index_feature_signature,
    is_first_run, mark_welcomed,
    set_completed_index_feature_signature,
    set_theme as cfg_set_theme, update_base_url,
)
from ..models import FileResult
from ..path_policy import explicit_project_output_roots
from ..query_explain import explain_query, mode_label, suggestion_keys
from . import icons as _icons, theme, window_drag
from .bg_task import BackgroundTask
from .index_worker import IndexWorker
from .index_activity_bar import IndexActivityBar
from .live_indexer import LiveIndexer
from .path_helpers import ensure_pptx_suffix
from .render_worker import RenderWorker
from .result_utils import (
    facet_counts,
    facet_filter,
    group_by_time,
    sort_results as _sort_results,
    empty_suggestions as _empty_suggestions,  # noqa: F401  供测试从本模块 re-export
    time_bucket as _time_bucket,  # noqa: F401  供测试从本模块 re-export
)
from .search_worker import SearchWorker
from .detail_panel import DetailPanel
from .facet_panel import FacetPanel
from .aurora_bg import AuroraCentral
from .dashboard_view import DashboardView

_log = logging.getLogger(__name__)

# 冷启动延迟导入：这几个模块首屏用不到。updater 会连带拖进 urllib.request /
# http.client / email.*（实测占全应用导入时间的一大块），而更新检查要 4 秒后才跑；
# ppt_transfer 只在「插入到已打开的 PPT」时用。模块属性照旧可访问
# （``main_window.updater``、``monkeypatch.setattr(main_window.ppt_transfer, ...)``），
# 第一次访问时才真正导入；测试把属性整个换掉（setattr(main_window, "updater", x)）
# 也照样生效，因为代码里一律经 _lazy_module 先查模块全局。
_LAZY_MODULES = {
    "updater": "pptx_finder.updater",
    "ppt_transfer": "pptx_finder.ppt_transfer",
}


def _lazy_module(name: str):
    mod = globals().get(name)
    if mod is None:
        import importlib
        mod = importlib.import_module(_LAZY_MODULES[name])
        globals()[name] = mod
    return mod


def __getattr__(name: str):
    if name in _LAZY_MODULES:
        return _lazy_module(name)
    if name == "UpdateController":
        from .update_ui import UpdateController
        return UpdateController
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")


_INTERACTION_EVENTS = frozenset((QEvent.KeyPress, QEvent.MouseButtonPress, QEvent.Wheel))


def _is_frozen() -> bool:
    """与 updater.is_frozen 同口径，但不为了这一个判断就把 updater 整个导进来。"""
    mod = globals().get("updater")
    if mod is not None:
        return bool(mod.is_frozen())
    return bool(getattr(sys, "frozen", False))


def _presentation_running() -> bool:
    """本机 PowerPoint 正在全屏放映吗？纯 Win32 查窗口类，零 COM、零弹窗、亚毫秒。

    PowerPoint 放映窗口的类名是 ``screenClass``（各版本一致）。查不到或非 Windows
    一律当没在放映，绝不因为探测本身影响后台任务。
    """
    if sys.platform != "win32":
        return False
    try:
        import ctypes
        user32 = ctypes.windll.user32
        hwnd = user32.FindWindowW("screenClass", None)
        return bool(hwnd) and bool(user32.IsWindowVisible(hwnd))
    except Exception:  # noqa: BLE001
        return False


def _trim_process_heap() -> None:
    """把 C 运行库堆里已空闲的整块还给系统（Windows）。只动空闲块，不换出在用的页。"""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        ctypes.cdll.ucrtbase._heapmin()
    except Exception:  # noqa: BLE001
        pass


def _make_icon(draw, color: str = "#8A8A8A", size: int = 18) -> QIcon:
    # 按 3 倍分辨率画再声明缩放比：225% 缩放的屏幕上不再发虚
    ratio = 3.0
    pm = QPixmap(round(size * ratio), round(size * ratio))
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    p.scale(ratio, ratio)
    pen = QPen(QColor(color), max(1.7, size * 0.075))
    pen.setCapStyle(Qt.RoundCap)
    p.setPen(pen)
    p.setBrush(Qt.NoBrush)
    draw(p)
    p.end()
    pm.setDevicePixelRatio(ratio)
    return QIcon(pm)


def _icon_search(color: str = "#8A8A8A", size: int = 18) -> QIcon:
    scale = size / 18
    return _make_icon(
        lambda p: (
            p.drawEllipse(round(3 * scale), round(3 * scale), round(8 * scale), round(8 * scale)),
            p.drawLine(round(10 * scale), round(10 * scale), round(15 * scale), round(15 * scale)),
        ),
        color,
        size,
    )


def _icon_folder(color: str = "#8A8A8A", size: int = 18) -> QIcon:
    scale = size / 18
    return _make_icon(
        lambda p: (
            p.drawLine(round(2 * scale), round(6 * scale), round(7 * scale), round(6 * scale)),
            p.drawLine(round(7 * scale), round(6 * scale), round(9 * scale), round(8 * scale)),
            p.drawLine(round(9 * scale), round(8 * scale), round(16 * scale), round(8 * scale)),
            p.drawRect(round(2 * scale), round(8 * scale), round(14 * scale), round(8 * scale)),
        ),
        color,
        size,
    )


def _icon_theme(color: str = "#8A8A8A", size: int = 18) -> QIcon:
    scale = size / 18
    return _make_icon(
        lambda p: (
            p.drawEllipse(round(3 * scale), round(3 * scale), round(12 * scale), round(12 * scale)),
            p.drawLine(round(9 * scale), round(3 * scale), round(9 * scale), round(15 * scale)),
        ),
        color,
        size,
    )


def _icon_settings(color: str = "#8A8A8A", size: int = 18) -> QIcon:
    """齿轮简化：圆心 + 四向短齿。"""
    scale = size / 18

    def _draw(p):
        p.drawEllipse(round(5.5 * scale), round(5.5 * scale), round(7 * scale), round(7 * scale))
        for dx, dy in ((0, -1), (0, 1), (-1, 0), (1, 0)):
            p.drawLine(round((9 + dx * 5.2) * scale), round((9 + dy * 5.2) * scale),
                       round((9 + dx * 7.3) * scale), round((9 + dy * 7.3) * scale))

    return _make_icon(_draw, color, size)


def _icon_film(color: str = "#8A8A8A", size: int = 18) -> QIcon:
    """胶片框：外框 + 两侧齿孔轨。"""
    scale = size / 18
    return _make_icon(
        lambda p: (
            p.drawRect(round(2 * scale), round(4 * scale), round(14 * scale), round(10 * scale)),
            p.drawLine(round(5.5 * scale), round(4 * scale), round(5.5 * scale), round(14 * scale)),
            p.drawLine(round(12.5 * scale), round(4 * scale), round(12.5 * scale), round(14 * scale)),
        ),
        color,
        size,
    )


def _icon_dash(color: str = "#8A8A8A", size: int = 18) -> QIcon:
    """四宫格：库概览。"""
    scale = size / 18
    return _make_icon(
        lambda p: (
            p.drawRect(round(3 * scale), round(3 * scale), round(5 * scale), round(5 * scale)),
            p.drawRect(round(10 * scale), round(3 * scale), round(5 * scale), round(5 * scale)),
            p.drawRect(round(3 * scale), round(10 * scale), round(5 * scale), round(5 * scale)),
            p.drawRect(round(10 * scale), round(10 * scale), round(5 * scale), round(5 * scale)),
        ),
        color,
        size,
    )


def _icon_history(color: str = "#8A8A8A", size: int = 18) -> QIcon:
    """时钟：版本历史。"""
    scale = size / 18

    def _draw(p):
        p.drawEllipse(round(3 * scale), round(3 * scale), round(12 * scale), round(12 * scale))
        p.drawLine(round(9 * scale), round(5.5 * scale), round(9 * scale), round(9.5 * scale))
        p.drawLine(round(9 * scale), round(9.5 * scale), round(12 * scale), round(11 * scale))

    return _make_icon(_draw, color, size)


def _icon_health(color: str = "#8A8A8A", size: int = 18) -> QIcon:
    """心电脉冲：库体检。"""
    scale = size / 18

    def _draw(p):
        p.drawLine(round(2 * scale), round(9 * scale), round(5.5 * scale), round(9 * scale))
        p.drawLine(round(5.5 * scale), round(9 * scale), round(7.5 * scale), round(4 * scale))
        p.drawLine(round(7.5 * scale), round(4 * scale), round(10.5 * scale), round(14 * scale))
        p.drawLine(round(10.5 * scale), round(14 * scale), round(12.5 * scale), round(9 * scale))
        p.drawLine(round(12.5 * scale), round(9 * scale), round(16 * scale), round(9 * scale))

    return _make_icon(_draw, color, size)


def _icon_clear() -> QIcon:
    return _make_icon(lambda p: (p.drawLine(5, 5, 13, 13), p.drawLine(13, 5, 5, 13)))


def _asset_path(name: str) -> str:
    """资源文件路径：开发态取 repo/assets，冻结态取 _MEIPASS/assets（spec 已把它打进包）。"""
    base = getattr(sys, "_MEIPASS", None)
    if base:
        return os.path.join(base, "assets", name)
    return os.path.join(os.path.dirname(__file__), "..", "..", "..", "assets", name)


def _sqlite_file_path(conn) -> str | None:
    try:
        row = conn.execute("PRAGMA database_list").fetchone()
        if row is None:
            return None
        path = row["file"] if hasattr(row, "keys") else row[2]
        return path or None
    except Exception:  # noqa: BLE001
        return None


def _backend_supports(manager, name: str) -> bool:
    """Check lazy backend capabilities without running its factory on the UI thread."""
    supports = getattr(type(manager), "supports", None)
    if callable(supports):
        try:
            return bool(supports(manager, name))
        except Exception:  # noqa: BLE001 optional capability protocol
            return False
    return callable(getattr(manager, name, None))


def _backend_is_initialized(manager) -> bool:
    probe = getattr(type(manager), "is_initialized", None)
    if not callable(probe):
        return True
    try:
        return bool(probe(manager))
    except Exception:  # noqa: BLE001 diagnostics must stay non-blocking
        return False


def _volume_root_mounted(path: str) -> bool:
    drive, _ = os.path.splitdrive(path)
    if not drive:
        return True
    try:
        return os.path.isdir(drive + os.sep)
    except OSError:
        return False


def _scan_known_index_changes(
    conn_path: str,
    *,
    limit: int = 200,
    supported_exts: tuple[str, ...] | set[str] | None = None,
    extra_dirs: tuple[str, ...] | set[str] | None = None,
    capped_roots: tuple[str, ...] | set[str] | None = None,
    check_missing: bool = False,
    index_roots: tuple[str, ...] | list[str] | None = None,
    explicit_output_roots: tuple[str, ...] | set[str] | None = None,
) -> dict:
    """Cheap startup reconciliation that never walks the disks.

    Only stat paths already present in the index. Changed and missing paths are
    handed to ``LiveIndexer`` later, so this worker performs no parsing and
    cannot monopolise a CPU core like the former 24-hour full-drive scan.
    """
    from .. import config as config_mod
    from ..path_policy import IndexPathPolicy, is_project_output_path, is_temporary_file

    rconn = db.connect_readonly(conn_path, busy_timeout_ms=3000)
    now = time.time()
    candidates: list[str] = []
    pending_paths: list[str] = []
    mounted_cache: dict[str, bool] = {}
    explicit_out = tuple(explicit_output_roots or ())
    policy = IndexPathPolicy(index_roots) if index_roots else None
    try:
        allowed_exts = {
            ext.lower()
            for ext in (SUPPORTED_EXTS if supported_exts is None else supported_exts)
        }
        # SQL 侧先按扩展名收窄：全盘文件名盘点后 files 可能数百万行，
        # 全表拉进 Python 再过滤会拖垮启动 reconcile（内容口径不变，仍只看 allowed_exts）。
        qmarks = ",".join("?" * len(allowed_exts))
        rows = [
            row for row in rconn.execute(
                "SELECT path, ext, size, mtime, status, parse_failures, retry_after FROM files "
                f"WHERE lower(ext) IN ({qmarks})",
                tuple(sorted(allowed_exts)),
            ).fetchall()
            if str(row["ext"] or "").lower() in allowed_exts
        ]
        cursor = db.meta_value(rconn, db.META_KNOWN_RECONCILE_CURSOR, "")
        dir_cursor = db.meta_value(rconn, db.META_KNOWN_RECONCILE_DIR_CURSOR, "")
    finally:
        rconn.close()

    norm_roots: list[tuple[str, str]] = []
    paired_roots: list[tuple[str, str, str, str]] = []
    explicit_root_seeds: list[tuple[str, str]] = []
    if index_roots:
        for r in index_roots:
            if not r:
                continue
            abs_r = os.path.abspath(str(r))
            nr = os.path.normcase(abs_r).rstrip("\\/")
            if not nr:
                continue
            norm_roots.append((nr, nr + os.sep))
            explicit_root_seeds.append((nr, abs_r))
            try:
                rr = os.path.normcase(os.path.realpath(str(r))).rstrip("\\/")
            except OSError:
                rr = nr
            if rr:
                paired_roots.append((nr, nr + os.sep, rr, rr + os.sep))
    exact_root_set = {nr for nr, _ in norm_roots}
    reparse_cache: dict[str, bool] = {}
    dir_scope_cache: dict[str, bool] = {}

    def _lexical_inside_roots_norm(np: str) -> bool:
        if not norm_roots:
            return True
        return any(np == nr or np.startswith(nr_sep) for nr, nr_sep in norm_roots)

    def _is_blocked_reparse_dir(d: str, nd: str | None = None) -> bool:
        key = nd if nd is not None else os.path.normcase(os.path.abspath(d)).rstrip("\\/")
        if key in exact_root_set:
            # 用户显式将 Junction/Symlink 本身配置为索引根时放行根自身，仅阻断其内部子目录跳转（与 scanner.py 对齐）
            return False
        cached = reparse_cache.get(key)
        if cached is not None:
            return cached
        ep = ext_path(d)
        try:
            res = bool(
                os.path.islink(ep)
                or (hasattr(os.path, "isjunction") and os.path.isjunction(ep))
            )
        except OSError:
            res = False
        reparse_cache[key] = res
        return res

    def _dir_in_scope(d: str) -> bool:
        if not d:
            return False
        abs_d = os.path.abspath(d)
        nd = os.path.normcase(abs_d).rstrip("\\/")
        cached = dir_scope_cache.get(nd)
        if cached is not None:
            return cached
        # 先做零系统调用的纯字符串词法范围过滤：范围外目录不触发任何 isjunction / realpath 系统调用
        if not _lexical_inside_roots_norm(nd):
            dir_scope_cache[nd] = False
            return False
        # 递归校验父目录链（命中 dir_scope_cache O(1)）：一旦配置根之下的任意中间目录是非显式 Junction（如 A\J\kids），其后代一律阻断
        if nd not in exact_root_set:
            parent_d = os.path.dirname(abs_d.rstrip("\\/"))
            parent_nd = os.path.normcase(parent_d).rstrip("\\/") if parent_d else ""
            if parent_nd and parent_nd != nd and not _dir_in_scope(parent_d):
                dir_scope_cache[nd] = False
                return False
        if _is_blocked_reparse_dir(abs_d, nd):
            dir_scope_cache[nd] = False
            return False
        if paired_roots:
            try:
                rp = os.path.normcase(os.path.realpath(abs_d)).rstrip("\\/")
            except OSError:
                dir_scope_cache[nd] = True
                return True
            # 逐个配对核对：词法落入哪个配置根，其物理 realpath 就必须落入该配置根对应的物理根（而非所有配置根的并集）
            if not any(
                (nd == nr or nd.startswith(nr_sep)) and (rp == rr or rp.startswith(rr_sep))
                for nr, nr_sep, rr, rr_sep in paired_roots
            ):
                dir_scope_cache[nd] = False
                return False
        dir_scope_cache[nd] = True
        return True

    def _file_in_scope(p: str) -> bool:
        parent = os.path.dirname(p)
        if not _dir_in_scope(parent):
            return False
        if not norm_roots:
            return True
        np = os.path.normcase(os.path.abspath(p)).rstrip("\\/")
        if not _lexical_inside_roots_norm(np):
            return False
        if paired_roots:
            try:
                if os.path.islink(ext_path(p)):
                    rp = os.path.normcase(os.path.realpath(p)).rstrip("\\/")
                    return any(
                        (np == nr or np.startswith(nr_sep))
                        and (rp == rr or rp.startswith(rr_sep))
                        for nr, nr_sep, rr, rr_sep in paired_roots
                    )
            except OSError:
                return False
        return True

    def _can_descend_for_roots(d: str) -> bool:
        if not norm_roots:
            return True
        nd = os.path.normcase(os.path.abspath(d)).rstrip("\\/")
        nd_sep = nd + os.sep
        return any(
            nd == nr or nd.startswith(nr_sep) or nr.startswith(nd_sep)
            for nr, nr_sep in norm_roots
        )

    known_paths = {os.path.normcase(str(row["path"])) for row in rows}
    raw_row_dirs = {os.path.dirname(str(row["path"])) for row in rows}
    known_dirs = {d for d in raw_row_dirs if d and _dir_in_scope(d)}
    if extra_dirs:
        known_dirs.update(str(d) for d in extra_dirs if d and _dir_in_scope(str(d)))
    excluded_dir_names = config_mod.EXCLUDE_DIR_NAMES - {"temp", "tmp"}
    capped_walk_truncated = False
    if capped_roots:
        if "*" in capped_roots:
            capped_walk_truncated = True
        # 当溢出父目录数超过槽位上限（如 >512 个不同目录）时，按折叠后的公共祖先根做有界剪枝展开，
        # 严格限制在用户配置的 index_roots 边界内并阻断内部 NTFS junction / 符号链接及其全部后代越界；
        # 若被剪枝的目录或上层公共前缀覆盖了更深层的显式配置根（如配置 [A, A\J\kids\selected] 而输入 A\J\kids），
        # 直接将该显式后代配置根作为 BFS 种子入队，对未选的中间 Junction 后代保持零枚举（0 次 scandir）。
        bfs_q: deque[str] = deque()
        visited_capped: set[str] = set()
        queued_capped: set[str] = set()
        capped_dir_budget = 4096

        def _enqueue_capped_dir(target_dir: str, target_norm: str | None = None) -> None:
            nonlocal capped_walk_truncated
            tk = (
                target_norm
                if target_norm is not None
                else os.path.normcase(os.path.abspath(target_dir)).rstrip("\\/")
            )
            if not tk or tk in visited_capped or tk in queued_capped:
                return
            if len(visited_capped) + len(queued_capped) < capped_dir_budget:
                queued_capped.add(tk)
                bfs_q.append(target_dir)
            else:
                capped_walk_truncated = True

        def _seed_descendant_explicit_roots(prefix_norm: str) -> None:
            if not explicit_root_seeds:
                return
            p_sep = prefix_norm + os.sep
            for nr, raw_r in explicit_root_seeds:
                if nr.startswith(p_sep):
                    _enqueue_capped_dir(raw_r, nr)

        for init_r in sorted((str(r) for r in capped_roots if r and r != "*"), key=str.casefold):
            _enqueue_capped_dir(init_r)
        while bfs_q:
            cdir = bfs_q.popleft()
            abs_cdir = os.path.abspath(cdir)
            ck = os.path.normcase(abs_cdir).rstrip("\\/")
            queued_capped.discard(ck)
            if ck in visited_capped:
                continue
            visited_capped.add(ck)
            if not _can_descend_for_roots(abs_cdir):
                continue
            if not _lexical_inside_roots_norm(ck):
                _seed_descendant_explicit_roots(ck)
                continue
            if not _dir_in_scope(abs_cdir):
                _seed_descendant_explicit_roots(ck)
                continue
            if policy is not None:
                if policy.skip(cdir, is_dir=True):
                    _seed_descendant_explicit_roots(ck)
                    continue
            else:
                cleaf = os.path.basename(abs_cdir).casefold()
                if cleaf in excluded_dir_names:
                    _seed_descendant_explicit_roots(ck)
                    continue
            if is_project_output_path(cdir, explicit_output_roots=explicit_out):
                _seed_descendant_explicit_roots(ck)
                continue
            known_dirs.add(cdir)
            _seed_descendant_explicit_roots(ck)
            try:
                sub_entries = os.scandir(ext_path(cdir))
            except OSError:
                continue
            with sub_entries:
                for sub in sub_entries:
                    sub_path = os.path.join(cdir, sub.name)
                    if not _can_descend_for_roots(sub_path):
                        continue
                    sub_norm = os.path.normcase(os.path.abspath(sub_path)).rstrip("\\/")
                    is_explicit_root = sub_norm in exact_root_set
                    try:
                        if is_explicit_root:
                            is_sub_dir = sub.is_dir(follow_symlinks=True)
                        else:
                            is_reparse = bool(
                                sub.is_symlink()
                                or (hasattr(sub, "is_junction") and sub.is_junction())
                            )
                            is_sub_dir = (not is_reparse) and sub.is_dir(follow_symlinks=False)
                    except OSError:
                        continue
                    if not is_sub_dir or _is_blocked_reparse_dir(sub_path, sub_norm):
                        _seed_descendant_explicit_roots(sub_norm)
                        continue
                    if not _dir_in_scope(sub_path):
                        _seed_descendant_explicit_roots(sub_norm)
                        continue
                    if policy is not None:
                        if policy.skip(sub_path, is_dir=True):
                            _seed_descendant_explicit_roots(sub_norm)
                            continue
                    elif sub.name.casefold() in excluded_dir_names:
                        _seed_descendant_explicit_roots(sub_norm)
                        continue
                    if is_project_output_path(sub_path, explicit_output_roots=explicit_out):
                        _seed_descendant_explicit_roots(sub_norm)
                        continue
                    _enqueue_capped_dir(sub_path, sub_norm)
    for row in rows:
        path = str(row["path"])
        if not _file_in_scope(path):
            continue
        changed = False
        try:
            stat = os.stat(ext_path(path))
        except FileNotFoundError:
            # 冷启动时整盘/U 盘未挂载不能当成删除；但运行期 LiveIndexer 队列满载
            # 丢弃过事件后，所在盘符在线而文件消失就是真实删除，交给 index_single 清理。
            if check_missing:
                drive_key = os.path.normcase(os.path.splitdrive(path)[0])
                mounted = mounted_cache.get(drive_key)
                if mounted is None:
                    mounted = _volume_root_mounted(path)
                    mounted_cache[drive_key] = mounted
                if mounted:
                    candidates.append(path)
            continue
        except OSError:
            # Offline/cloud drives can make stat fail transiently. Treating
            # that as deletion would create a false-negative search result.
            continue
        else:
            if row["status"] == "pending":
                pending_paths.append(path)
                continue
            changed = (
                int(stat.st_size) != int(row["size"])
                or abs(float(stat.st_mtime) - float(row["mtime"])) > 1e-6
            )
            if not changed and row["status"] == "cloud_placeholder":
                # Hydration can flip only file attributes while preserving
                # logical size and mtime.
                changed = not indexer_mod._is_cloud_placeholder(path, stat)
            elif not changed and row["status"] == "error":
                changed = (
                    int(row["parse_failures"] or 0)
                    < indexer_mod.MAX_UNCHANGED_PARSE_FAILURES
                    and now >= float(row["retry_after"] or 0)
                )
        if changed:
            candidates.append(path)

    # Discover offline-created siblings without recursing across disks.
    # Pre-filter excluded/project-output directories and rotate directory cursor on
    # budget truncation so an early noisy folder can never starve later valid folders.
    cap = max(1, int(limit))
    new_scan_budget = max(cap * 2, 4096)
    scan_truncated = False
    last_scanned_dir = ""
    folders_checked = 0
    new_paths = 0
    sorted_dirs = sorted((d for d in known_dirs if d), key=str.casefold)
    if dir_cursor and sorted_dirs:
        if dir_cursor in sorted_dirs:
            d_start = (sorted_dirs.index(dir_cursor) + 1) % len(sorted_dirs)
        else:
            dc_key = dir_cursor.casefold()
            d_start = next(
                (i for i, d in enumerate(sorted_dirs) if d.casefold() > dc_key),
                0,
            )
        sorted_dirs = sorted_dirs[d_start:] + sorted_dirs[:d_start]
    excluded_dir_names = config_mod.EXCLUDE_DIR_NAMES - {"temp", "tmp"}
    for directory in sorted_dirs:
        if new_paths >= new_scan_budget:
            scan_truncated = True
            break
        if not _dir_in_scope(directory):
            continue
        if policy is not None:
            if policy.skip(directory, is_dir=True):
                continue
        else:
            leaf = os.path.basename(directory.rstrip("\\/")).casefold()
            if leaf in excluded_dir_names:
                continue
        if is_project_output_path(directory, explicit_output_roots=explicit_out):
            continue
        try:
            entries = os.scandir(ext_path(directory))
        except OSError:
            continue
        folders_checked += 1
        last_scanned_dir = directory
        with entries:
            for entry in entries:
                try:
                    is_file = entry.is_file(follow_symlinks=False)
                except OSError:
                    continue
                if entry.is_symlink():
                    continue
                if not is_file or is_temporary_file(entry.name):
                    continue
                if os.path.splitext(entry.name)[1].lower() not in allowed_exts:
                    continue
                path = os.path.join(directory, entry.name)
                if not _file_in_scope(path):
                    continue
                if os.path.normcase(path) in known_paths:
                    continue
                if policy is not None and policy.skip(path, is_dir=False):
                    continue
                if is_project_output_path(path, explicit_output_roots=explicit_out):
                    continue
                candidates.append(path)
                known_paths.add(os.path.normcase(path))
                new_paths += 1
                if new_paths >= new_scan_budget:
                    scan_truncated = True
                    break

    ordered = sorted(set(candidates), key=str.casefold)
    start = 0
    if cursor and ordered:
        if cursor in ordered:
            start = (ordered.index(cursor) + 1) % len(ordered)
        else:
            cursor_key = cursor.casefold()
            start = next(
                (i for i, path in enumerate(ordered) if path.casefold() > cursor_key),
                0,
            )
    rotated = ordered[start:] + ordered[:start]
    selected = rotated[:cap]
    remaining = max(0, len(ordered) - len(selected)) + (1 if scan_truncated else 0)
    try:
        wconn = db.connect(conn_path)
        try:
            if not ordered and not pending_paths and not scan_truncated:
                db.set_meta(wconn, db.META_LAST_KNOWN_RECONCILE_AT, str(now))
                db.delete_meta(wconn, db.META_KNOWN_RECONCILE_CURSOR)
                db.delete_meta(wconn, db.META_KNOWN_RECONCILE_DIR_CURSOR)
            else:
                if selected:
                    db.set_meta(wconn, db.META_KNOWN_RECONCILE_CURSOR, selected[-1])
                if scan_truncated and last_scanned_dir:
                    db.set_meta(wconn, db.META_KNOWN_RECONCILE_DIR_CURSOR, last_scanned_dir)
                elif not scan_truncated:
                    db.delete_meta(wconn, db.META_KNOWN_RECONCILE_DIR_CURSOR)
            wconn.commit()
        finally:
            wconn.close()
    except sqlite3.OperationalError:
        _log.debug("known reconcile cursor update skipped due to busy database", exc_info=True)
    return {
        "checked": len(rows),
        "paths": selected,
        "pending_paths": sorted(set(pending_paths), key=str.casefold),
        "remaining": remaining,
        "folders_checked": folders_checked,
        "new_paths": new_paths,
        "capped_walk_truncated": capped_walk_truncated,
    }


_ORIG_SCAN_KNOWN_INDEX_CHANGES = _scan_known_index_changes


def _count_inventory_leftovers(conn) -> int:
    """「索引所有文件」关闭状态下残留的非内容盘点行数（启动自检/收尾复检用）。"""
    keep = tuple(e.lower() for e in SUPPORTED_EXTS)
    qmarks = ",".join("?" * len(keep))
    return int(
        conn.execute(
            "SELECT COUNT(*) FROM files WHERE status='filename_only' "
            f"AND lower(ext) NOT IN ({qmarks})",
            keep,
        ).fetchone()[0]
    )

def _app_logo() -> QPixmap:
    """品牌 logo（学士帽 + 搜索），加载打包进包里的 assets/logo.png。

    四角透明就直接缩放：旧实现逐像素抠背景，约 47 万次 Python/Qt 调用，
    实测仅这一处就阻塞主线程约 0.84 秒。
    """
    pm = QPixmap(_asset_path("logo.png"))
    if not pm.isNull():
        img = pm.toImage().convertToFormat(QImage.Format_ARGB32)
        corners = [
            img.pixelColor(0, 0),
            img.pixelColor(max(0, img.width() - 1), 0),
            img.pixelColor(0, max(0, img.height() - 1)),
            img.pixelColor(max(0, img.width() - 1), max(0, img.height() - 1)),
        ]
        # 当前 logo 已自带透明背景。旧代码仍逐像素走约 47 万次 Python/Qt
        # 边界调用，实测仅这一处就阻塞主线程约 0.84 秒。四角透明即可直接缩放。
        if all(base.alpha() <= 0 for base in corners):
            return pm.scaled(28, 28, Qt.KeepAspectRatio, Qt.SmoothTransformation)
        for y in range(img.height()):
            for x in range(img.width()):
                c = img.pixelColor(x, y)
                if c.alpha() <= 0 or max(c.red(), c.green(), c.blue()) < 185:
                    continue
                if any(
                    base.alpha() > 0
                    and abs(c.red() - base.red()) <= 24
                    and abs(c.green() - base.green()) <= 24
                    and abs(c.blue() - base.blue()) <= 24
                    for base in corners
                ):
                    c.setAlpha(0)
                    img.setPixelColor(x, y, c)
        return QPixmap.fromImage(img).scaled(28, 28, Qt.KeepAspectRatio, Qt.SmoothTransformation)
    fb = QPixmap(28, 28)
    fb.fill(Qt.transparent)
    return fb


def _load_theme() -> str:
    # 主题持久化集中在 config.ui.json（与热键等共用一个文件，合并写不互相清键）。
    # 方案 D：新装用户默认晨雾玻璃；已存过主题的用户保持原选择。
    return get_theme(theme.DEFAULT_THEME)


def _save_theme(name: str) -> None:
    cfg_set_theme(name)


def _highlight(snippet: str, hlcss: str) -> str:
    """把片段里的【命中】转成半透明底高亮（不改字色、不加粗）。"""
    s = html.escape(snippet)
    s = s.replace("\u3010", f'<span style="{hlcss}">').replace("\u3011", "</span>")
    return s


def _fmt_mtime(ts: float) -> str:
    """修改时间：同年 'MM-DD HH:MM'，跨年 'YYYY-MM-DD'。"""
    try:
        dt = datetime.datetime.fromtimestamp(ts)
    except (OSError, OverflowError, ValueError):
        return ""
    if dt.year == datetime.datetime.now().year:
        return dt.strftime("%m-%d %H:%M")
    return dt.strftime("%Y-%m-%d")


def _fmt_size(n: int) -> str:
    """字节数转人类可读：'2.3 MB' / '456 KB' / '18 B'。"""
    if not n or n <= 0:
        return ""
    f = float(n)
    for u in ("B", "KB", "MB", "GB"):
        if f < 1024:
            return f"{int(f)} {u}" if u == "B" else f"{f:.1f} {u}"
        f /= 1024
    return f"{f:.1f} TB"


#: 每个词都原样找到了，只是不在同一处：一句话说清在哪儿找到的
_WHERE_FOUND = {
    "cross_name": ("文件名+正文", "你输入的几个词，一部分在文件名里，其余在正文或文件夹名里"),
    "cross_folder": ("文件夹名命中", "你输入的词有一部分写在所在文件夹的名字里"),
}


def _relaxed_badge(r) -> tuple[str, str]:
    """放宽找到的结果标什么：让人一眼知道和自己输入的差在哪。"""
    kind = getattr(r, "relaxed_kind", "")
    query = getattr(r, "relaxed_query", "")
    if kind == "split":
        return "拆词", f"没有整串原样出现；拆成「{query}」后都找到了"
    if kind == "pages":
        return "词在不同页", f"「{query}」都在这份稿子里，但不在同一页"
    if kind == "loose":
        missing = _elide_middle(getattr(r, "relaxed_missing", ""), 12)
        return f"缺「{missing}」", f"只找到「{query}」，没找到「{getattr(r, 'relaxed_missing', '')}」"
    return "联想", (f"原词未直接命中；按“{query}”补充召回" if query
                  else "原词未直接命中；这是近似联想结果")


def _elide_middle(s: str, maxlen: int = 72) -> str:
    """路径过长时省略中间，保留盘符与文件名两端。"""
    if len(s) <= maxlen:
        return s
    head = (maxlen - 1) * 2 // 3
    tail = maxlen - 1 - head
    return s[:head] + "\u2026" + s[-tail:]


def _file_mime_for_path(path: str) -> QMimeData:
    """「复制到剪贴板」和拖拽共用的文件数据包：只带文件（CF_HDROP），两者效果一致。

    不附带纯文本路径：聊天输入框同时拿到文件和文本时，可能插入一串路径而不是附件。
    """
    mime = QMimeData()
    clean = str(path or "")
    if clean:
        mime.setUrls([QUrl.fromLocalFile(clean)])
    return mime


# 底部状态栏「分类型索引进度」（设计 D）：每类一条迷你条 + x/y 计数。
# 颜色取各 Office 类型品牌色，一眼区分；浅/深主题下都可读。
_TYPE_BUCKETS: tuple[tuple[str, tuple[str, ...], str], ...] = (
    ("PPT", (PPTX_EXT, ".ppt"), "#D35230"),
    ("Word", (DOCX_EXT,), "#2B6CB0"),
    ("PDF", (PDF_EXT,), "#E04A3F"),
)

# 搜索范围里的 Everything 档。标签自带「仅文件名」四个字：这个范围下内容搜不了，
# 与其等用户搜不到再去帮助里找原因，不如把限制写在他做选择的那一刻。
ALL_FILES_SCOPE_LABEL = "全部文件（仅文件名）"

#: 排序下拉的中文标签 → result_utils 的键。「不叠加」不在表里 → 取到 None = 不叠加。
_SORT_LABELS = {
    "相关度": "relevance", "最近修改": "recent", "文件名": "name",
    "大小": "size", "路径": "path",
}

# 搜索行控件的（高度下限, 行高补白）。下限是从前写死的值，补白由 100% 倍率下的实测
# 行高倒推：19px 行高 + 15 = 34（搜索框）、+ 11 = 30（两个下拉），所以 100% 及以下
# 逐像素还是老样子，只有放大时才跟着长高。
_SEARCH_BOX_METRICS = (34, 15)
_SEARCH_CTRL_METRICS = (34, 15)  # 与搜索框同高（HUB-H 一行控件齐平；原 30 比搜索框矮 4px）


class _TypeBar(QWidget):
    """单类型迷你进度：上行「标签 x/y(✓)」+ 下行细进度条（填到 x/y 比例）。"""

    def __init__(self, label: str, color: str, parent=None) -> None:
        super().__init__(parent)
        self._label = label
        self._color = color
        self.setFixedWidth(88)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(2)
        self._cap = QLabel(f"{label} —")
        self._cap.setObjectName("typeBarCap")
        self._cap.setStyleSheet(f"font-size:10px;font-weight:700;color:{color};")
        lay.addWidget(self._cap)
        self._bar = QProgressBar()
        self._bar.setObjectName("typeBar")
        self._bar.setTextVisible(False)
        self._bar.setFixedHeight(5)
        self._bar.setRange(0, 1)
        self._bar.setValue(0)
        self._bar.setStyleSheet(
            "QProgressBar{background:rgba(140,140,140,0.22);border:0;border-radius:3px;}"
            f"QProgressBar::chunk{{background:{color};border-radius:3px;}}"
        )
        lay.addWidget(self._bar)

    def update_counts(self, built: int, total: int) -> None:
        if total <= 0:
            self._cap.setText(f"{self._label} —")
            self._bar.setRange(0, 1)
            self._bar.setValue(0)
            self.setToolTip(f"{self._label}：未发现此类文件")
            return
        tick = " ✓" if built >= total else ""
        self._cap.setText(f"{self._label} {built:,}/{total:,}{tick}")
        self._bar.setRange(0, total)
        self._bar.setValue(min(built, total))
        self.setToolTip(f"{self._label}：已建 {built:,} / 发现 {total:,}")


_TYPE_BADGE_COLORS = {
    ".pptx": ("#D24726", "P"), ".ppt": ("#D24726", "P"), ".pptm": ("#D24726", "P"),
    ".potx": ("#D24726", "P"), ".docx": ("#2B579A", "W"), ".doc": ("#2B579A", "W"),
    ".pdf": ("#E5252A", "PDF"), ".xlsx": ("#1D6F42", "X"), ".xls": ("#1D6F42", "X"),
}
_TYPE_BADGE_CACHE: dict[tuple, QPixmap] = {}


def _type_badge_pixmap(ext: str, is_dir: bool, w: int = 30, h: int = 36) -> QPixmap:
    """结果卡片左侧的文件类型徽标：一页折角纸 + 类型色 + 字母。

    不画封面缩略图（解码预算留给右侧大图），但给每行一个稳定的视觉锚点，
    PPT / Word / PDF 一眼可分。按 3 倍分辨率画，高分屏不糊。
    """
    key = ((ext or "").lower(), bool(is_dir), w, h)
    pm = _TYPE_BADGE_CACHE.get(key)
    if pm is not None:
        return pm
    ratio = 3.0
    pm = QPixmap(round(w * ratio), round(h * ratio))
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    p.scale(ratio, ratio)
    from PySide6.QtGui import QPainterPath, QFont
    if is_dir:
        color, text = QColor("#F2B233"), ""
        path = QPainterPath()
        path.moveTo(2, 9)
        path.lineTo(2, 7)
        path.quadTo(2, 5, 4, 5)
        path.lineTo(11, 5)
        path.lineTo(14, 8.5)
        path.lineTo(w - 4, 8.5)
        path.quadTo(w - 2, 8.5, w - 2, 10.5)
        path.lineTo(w - 2, h - 7)
        path.quadTo(w - 2, h - 5, w - 4, h - 5)
        path.lineTo(4, h - 5)
        path.quadTo(2, h - 5, 2, h - 7)
        path.closeSubpath()
        p.fillPath(path, color)
    else:
        hexcol, text = _TYPE_BADGE_COLORS.get((ext or "").lower(), ("#98A2B3", ""))
        color = QColor(hexcol)
        fold = 8
        path = QPainterPath()
        path.moveTo(4, 1)
        path.lineTo(w - 2 - fold, 1)
        path.lineTo(w - 2, 1 + fold)
        path.lineTo(w - 2, h - 4)
        path.quadTo(w - 2, h - 1, w - 5, h - 1)
        path.lineTo(5, h - 1)
        path.quadTo(2, h - 1, 2, h - 4)
        path.lineTo(2, 4)
        path.quadTo(2, 1, 5, 1)
        path.closeSubpath()
        light = QColor(color)
        light.setAlpha(34)
        p.fillPath(path, light)
        p.setPen(QPen(color, 1.2))
        p.drawPath(path)
        corner = QPainterPath()
        corner.moveTo(w - 2 - fold, 1)
        corner.lineTo(w - 2 - fold, 1 + fold)
        corner.lineTo(w - 2, 1 + fold)
        p.drawPath(corner)
        label = text or ((ext or "").lstrip(".")[:3].upper() or "?")
        f = QFont("Segoe UI")
        f.setBold(True)
        f.setPixelSize(12 if len(label) == 1 else 8)
        p.setFont(f)
        p.setPen(color)
        p.drawText(QRect(2, 12, w - 4, h - 14), Qt.AlignCenter, label)
    p.end()
    pm.setDevicePixelRatio(ratio)
    _TYPE_BADGE_CACHE[key] = pm
    return pm


class ResultItem(QWidget):
    """单条结果卡片：文件名 + 命中页码胶囊 + 高亮片段 + 修改时间。

    不加载封面图——一屏几十张缩略图会把解码预算从用户真正在看的右侧大图那里抢走。
    """

    activated = Signal()

    def __init__(self, r: FileResult, tok: dict, hlcss: str, ginfo: dict | None = None,
                 on_toggle_group=None, on_select=None):
        super().__init__()
        self.setAttribute(Qt.WA_StyledBackground, True)
        self._tok = tok
        self._sel = False
        self.path = r.path
        self._on_select = on_select
        self._drag_start_pos: QPoint | None = None
        # 版本组：ginfo 为组主卡时带 count（折叠起来的历史版本数）；为成员行时 member=True
        self._gid = ginfo.get("gid") if ginfo else None
        self._exp_btn = None  # 版本组展开器按钮（仅组主卡有），供就地切换文字 ▾/▴
        self._dup_badge = None
        self._dup_hint = None
        is_member = bool(ginfo and ginfo.get("member"))
        vcount = int(ginfo.get("count", 0)) if ginfo else 0
        dup_paths = [p for p in (r.duplicate_paths or []) if p]
        if len(dup_paths) > 1:
            self.setToolTip("同一文件存在于这些路径：\n" + "\n".join(dup_paths))

        outer = QHBoxLayout(self)
        outer.setContentsMargins(12 + (24 if is_member else 0), 10, 12, 10)  # 历史版本行左缩进，视觉归属上方组主卡
        outer.setSpacing(12)
        badge = QLabel()
        badge.setObjectName("typeBadge")
        badge.setPixmap(_type_badge_pixmap(r.ext or os.path.splitext(r.path)[1], bool(r.is_dir)))
        badge.setFixedSize(30, 36)
        outer.addWidget(badge, 0, Qt.AlignTop)
        lay = QVBoxLayout()
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(4)

        # 第 1 行：文件名 + 命中页徽章（P1 / P3 P8，最多 3 个）
        row = QHBoxLayout()
        row.setSpacing(6)
        if is_member:
            vtag = QLabel("历史版本")
            vtag.setStyleSheet(
                f"font-size:10px;font-weight:700;color:{tok['ink4']};"
                f"border:1px solid {tok['bd2']};border-radius:5px;padding:1px 6px;background:transparent;")
            row.addWidget(vtag, 0)
        fn = QLabel(html.escape(r.name))
        _fn_color = tok['ink2'] if is_member else tok['ink1']
        fn.setStyleSheet(f"font-size:14px;font-weight:600;color:{_fn_color};background:transparent;")
        fn.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        fn.setToolTip(r.name)  # 长文件名被裁时悬停可看全名
        row.addWidget(fn, 1)

        match_kind = getattr(r, "match_kind", "partial")
        if match_kind in {
            "filename_phrase", "content_phrase", "filename_exact", "content_exact"
        }:
            exact = QLabel("文件名全字" if match_kind.startswith("filename_") else "内容全字")
            exact.setObjectName("exactMatchBadge")
            exact.setStyleSheet(
                f"font-size:11px;font-weight:500;color:{tok['ink3']};"
                "background:transparent;border:none;padding:0 2px;"
            )
            row.addWidget(exact, 0)

        if r.hits:
            # \u547d\u4e2d\u9875\u7801\u5408\u5e76\u4e3a\u4e00\u679a\u7b49\u5bbd\u7070\u6807\u7b7e\uff08\u84dd\u8272\u9884\u7b97\u8ba9\u4f4d\u7ed9\u9009\u4e2d\u6001\u4e0e\u4e3b\u6309\u94ae\uff09\uff1b
            # \u53d6\u76f8\u5173\u5ea6\u524d\u4e09\uff0c\u518d\u6309\u9875\u7801\u5347\u5e8f\u5c55\u793a\uff08\u9875\u7801\u5373\u4f4d\u7f6e\uff0c\u6392\u5e8f\u66f4\u76f4\u89c9\uff09
            pages = " \u00b7 ".join(
                f"P{h.page_no}" for h in sorted(r.hits[:3], key=lambda h: h.page_no))
            if len(r.hits) > 3:
                pages += " \u2026"
            pg = QLabel(pages)
            pg.setStyleSheet(
                f"font-size:11.5px;font-weight:600;color:{tok['ink2']};"
                'font-family:"Consolas","Microsoft YaHei UI";'
                f"background:{tok['field']};border-radius:6px;padding:1px 8px;")
            pg.setToolTip("\u547d\u4e2d\u9875\u7801")
            row.addWidget(pg, 0)
        elif r.name_hit:
            nh = QLabel("\u6587\u4ef6\u540d\u547d\u4e2d")
            nh.setStyleSheet(
                f"font-size:10.5px;font-weight:600;color:{tok['ink3']};"
                f"background:{tok['field']};border:none;border-radius:5px;padding:2px 7px;")
            row.addWidget(nh, 0)
        if match_kind in _WHERE_FOUND:
            badge, tip = _WHERE_FOUND[match_kind]
            where = QLabel(badge)
            where.setObjectName("whereFoundBadge")
            where.setToolTip(tip)
            where.setStyleSheet(
                f"font-size:11px;font-weight:500;color:{tok['ink3']};"
                "background:transparent;border:none;padding:0 2px;")
            row.addWidget(where, 0)
        if r.relaxed:
            badge, tip = _relaxed_badge(r)
            relaxed = QLabel(badge)
            relaxed.setObjectName("relaxedBadge")
            relaxed.setToolTip(tip)
            relaxed.setStyleSheet(
                f"font-size:10px;font-weight:700;color:{'#6D4AFF' if tok['is_light'] else '#A78BFA'};"
                f"background:{tok['field']};border:1px solid {tok['bd2']};"
                "border-radius:5px;padding:1px 6px;"
            )
            row.addWidget(relaxed, 0)
        if r.status == "filename_only":
            # 按真实扩展名显示：.ppt 旧格式 / 任意文件盘点都走这个 badge
            ext = QLabel("文件夹" if r.is_dir else ((r.ext or "").lower() or "?"))
            ext.setStyleSheet(f"font-size:10px;color:{tok['ink4']};border:1px solid {tok['bd2']};border-radius:5px;padding:1px 6px;background:transparent;")
            row.addWidget(ext, 0)
        if r.hits and r.status not in ("ok", "filename_only"):
            stale = QLabel("上次索引")
            stale.setObjectName("staleIndexBadge")
            stale.setToolTip("当前文件尚未成功重建索引；命中来自最后一次成功解析的内容")
            stale.setStyleSheet(
                "font-size:10px;font-weight:700;color:#D97706;"
                f"border:1px solid {tok['bd2']};border-radius:5px;padding:1px 6px;background:transparent;"
            )
            row.addWidget(stale, 0)
        if vcount > 0 and on_toggle_group is not None:
            exp = QToolButton()
            exp.setObjectName("verExpand")
            _expanded = bool(ginfo.get("expanded"))
            exp.setText("▴ 收起版本" if _expanded else f"▾ {vcount} 个历史版本")
            exp.setCursor(Qt.PointingHandCursor)
            exp.setToolTip("同一文档的其它版本副本（按修改时间），折叠以减少结果刷屏")
            exp.clicked.connect(lambda _=False, g=self._gid: on_toggle_group(g))
            self._exp_btn = exp
            row.addWidget(exp, 0)
        if len(dup_paths) > 1:
            dup = QLabel(f"{len(dup_paths)} 个路径")
            dup.setObjectName("duplicatePathBadge")
            dup.setToolTip("同一文件的完全相同副本")
            dup.setStyleSheet(
                f"font-size:10.5px;font-weight:700;color:{tok['grn']};"
                f"border:1px solid {tok['bd2']};border-radius:6px;padding:1px 7px;background:transparent;")
            self._dup_badge = dup
            row.addWidget(dup, 0)
        lay.addLayout(row)

        # 第 2 行：高亮片段（内容命中）/ 老格式说明（.ppt）
        if r.hits and r.hits[0].snippet:
            sn = QLabel(_highlight(r.hits[0].snippet, hlcss))
            sn.setTextFormat(Qt.RichText)
            sn.setStyleSheet(f"font-size:12.5px;color:{tok['ink2']};background:transparent;")
            sn.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
            lay.addWidget(sn)
        elif r.status == "filename_only":
            if r.is_dir:
                sub = QLabel("\u6587\u4ef6\u5939 \u00b7 \u53cc\u51fb\u5728\u8d44\u6e90\u7ba1\u7406\u5668\u4e2d\u6253\u5f00")
            elif (r.ext or "").lower() == ".ppt":
                sub = QLabel("\u8001\u683c\u5f0f \u00b7 \u4ec5\u6587\u4ef6\u540d\u641c\u7d22\u4e0e\u9884\u89c8")
            elif r.relaxed:
                shown = _elide_middle(r.relaxed_query or r.name, 24)
                sub = QLabel(f"联想命中 · 按“{shown}”找到")
            else:
                sub = QLabel("仅文件名收录 · 未解析内容")
            sub.setStyleSheet(f"font-size:11.5px;color:{tok['ink4']};background:transparent;")
            lay.addWidget(sub)

        # 第 3 行：修改时间 · 大小 · 所在位置
        # Everything 的结果表里这三列一直都在。只给文件名和时间的话，「找到了但不知道
        # 在哪、多大」——尤其在「全部文件」范围里，同名文件散落在十几个目录是常态。
        tm = _fmt_mtime(r.mtime)
        meta = [tm] if tm else []
        if not r.is_dir and r.size > 0:
            meta.append(_fmt_size(r.size))
        location = os.path.dirname(r.path)
        if location:
            meta.append(_elide_middle(location, 52))
        tm = " · ".join(meta)
        if tm:
            if len(dup_paths) > 1:
                tm = f"{tm} · 同一文件 · {len(dup_paths)} 个位置"
            t = QLabel(tm)
            t.setStyleSheet(f"font-size:12px;color:{tok['ink3']};background:transparent;")
            # 位置那段是省略过的，悬停给完整路径（多副本时列全部位置）
            t.setToolTip("\n".join(dup_paths) if len(dup_paths) > 1 else r.path)
            lay.addWidget(t)
        if len(dup_paths) > 1:
            primary_path = dup_paths[0]
            other_count = max(0, len(dup_paths) - 1)
            hint = QLabel(f"当前打开：{_elide_middle(primary_path, 64)} · 另有 {other_count} 个完全相同副本")
            hint.setObjectName("duplicatePathHint")
            hint.setStyleSheet(f"font-size:10.5px;color:{tok['ink4']};background:transparent;")
            hint.setToolTip("\n".join(dup_paths))
            self._dup_hint = hint
            lay.addWidget(hint)
        outer.addLayout(lay, 1)
        # 富文本 QLabel 默认接管鼠标移动（为链接交互），移动事件就到不了卡片，拖拽永远起不来。
        # 卡片上的字没有链接也不需要选中，统一交还给卡片；悬停提示不受影响。
        for label in self.findChildren(QLabel):
            label.setTextInteractionFlags(Qt.NoTextInteraction)
        self._apply("normal", True)

    def set_version_expanded(self, expanded: bool, count: int) -> None:
        """切换组主卡展开器的文字（就地展开/折叠后调用，不重建卡片）。"""
        if self._exp_btn is not None:
            self._exp_btn.setText("▴ 收起版本" if expanded else f"▾ {count} 个历史版本")

    def enterEvent(self, e):  # noqa: N802
        if not self._sel:
            self._apply("hover", True)

    def leaveEvent(self, e):  # noqa: N802
        if not self._sel:
            self._apply("normal", True)

    def mousePressEvent(self, e):  # noqa: N802
        if e.button() == Qt.LeftButton:
            self._drag_start_pos = e.position().toPoint()
            if callable(self._on_select):
                self._on_select()
            e.accept()
            return
        super().mousePressEvent(e)

    def mouseMoveEvent(self, e):  # noqa: N802
        if self._drag_start_pos is not None and e.buttons() & Qt.LeftButton:
            delta = e.position().toPoint() - self._drag_start_pos
            if delta.manhattanLength() >= QApplication.startDragDistance():
                self._drag_start_pos = None
                self._start_file_drag()
                e.accept()
                return
        super().mouseMoveEvent(e)

    def mouseReleaseEvent(self, e):  # noqa: N802
        if e.button() == Qt.LeftButton:
            self._drag_start_pos = None
        super().mouseReleaseEvent(e)

    def mouseDoubleClickEvent(self, e):  # noqa: N802
        if e.button() == Qt.LeftButton:
            self.activated.emit()
            e.accept()
            return
        super().mouseDoubleClickEvent(e)

    def _start_file_drag(self) -> None:
        if not self.path:
            return
        drag = QDrag(self)
        drag.setMimeData(_file_mime_for_path(self.path))
        pm = self.grab()
        if not pm.isNull():
            if pm.width() > 280:
                pm = pm.scaledToWidth(280, Qt.SmoothTransformation)
            drag.setPixmap(pm)
            drag.setHotSpot(QPoint(min(24, pm.width()), min(24, pm.height())))
        drag.exec(Qt.CopyAction)

    def set_selected(self, sel: bool, active: bool = True) -> None:
        self._sel = sel
        self._apply("sel" if sel else "normal", active)

    def _state_colors(self, state: str, active: bool) -> tuple[str, str]:
        t = self._tok
        if state == "sel":
            bg = t["sel"] if active else t["selblur"]
            bar = f"rgba({t['hl_r']},{t['hl_g']},{t['hl_b']},0.28)" if active else t["bd"]
        elif state == "hover":
            bg, bar = t["hover"], "transparent"
        else:
            bg, bar = "transparent", "transparent"
        return bg, bar

    def _apply(self, state: str, active: bool) -> None:
        bg, bar = self._state_colors(state, active)
        # HUB-H 列表项：12px 圆角 + 细描边（原 3px 左粗线在 Qt 里会把圆角切出尖角）。
        # 四种状态的样式一次写进卡片自己的样式表，切换时只改动态属性、只重新套用卡片本身：
        # 以前每次 setStyleSheet 会让卡片连同十来个子标签整棵重新解析样式（实测每次约 4 ms，
        # 上下键切一条要两张卡、鼠标划过列表每张卡两次），快速翻列表时明显发黏。画法仍走样式表，像素不变。
        key = (bg, bar)
        if key == getattr(self, "_paint_key", None):
            return
        self._paint_key = key
        sheets = getattr(self, "_state_sheets", None)
        if sheets is None or key not in sheets:
            sheets = dict(sheets or {})
            for st_key in (key, *(self._state_colors(n, a) for n, a in
                                  (("normal", True), ("hover", True), ("sel", True), ("sel", False)))):
                sheets.setdefault(st_key, f"s{len(sheets)}")
            self._state_sheets = sheets
            self.setStyleSheet("".join(
                f'ResultItem[rstate="{name}"]{{background:{b};border-radius:12px;border:1px solid {c};}}'
                for (b, c), name in sheets.items()))
        self.setProperty("rstate", sheets[key])
        st = self.style()
        st.unpolish(self)
        st.polish(self)
        self.update()


class _PopupHideFilter(QObject):
    """历史下拉关闭（选中/Esc/点别处）即回调卸载 completer：打字期间搜索框不挂 completer。"""

    def __init__(self, on_hide) -> None:
        super().__init__()
        self._on_hide = on_hide

    def eventFilter(self, obj, ev):  # noqa: N802 - Qt 命名约定
        if ev.type() == QEvent.Hide:
            self._on_hide()
        return False


class MainWindow(QMainWindow):
    #: LiveIndexer 积压溢出（可能在任意线程发出，排队切回主线程处理）
    _live_overflow_signal = Signal()
    #: 实时内容解析队列容量上限：超出不再入队，改由一次合并的已知文件对账兜底
    _LIVE_MAX_PENDING = 4096
    #: 自动全扫失败退避（秒）：首败 5 分钟，逐次翻倍，封顶 60 分钟
    _FULL_SCAN_BACKOFF_BASE_SEC = 300.0
    _FULL_SCAN_BACKOFF_MAX_SEC = 3600.0
    _SEARCH_SLOW_HINT_MS = 1000
    _AUTO_PREVIEW_DELAY_MS = 420
    _RESIZE_PREVIEW_DELAY_MS = 45
    _HISTORY_HINT_DELAY_MS = 900
    _UI_LOOP_INTERVAL_MS = 1000
    _UI_LOOP_SLOW_GAP_MS = 250
    _RECENT_CACHE_MS = 1000
    _LIVE_FLUSH_BATCH = 64
    _LIVE_FLUSH_YIELD_MS = 1
    _LIVE_REFRESH_DEBOUNCE_MS = 2500
    _EMPTY_REFRESH_DEBOUNCE_MS = 300
    _LIVE_STATUS_REFRESH_MS = 1500
    _DETAIL_UPDATE_DELAY_MS = 80
    _DETAIL_DOT_DELAY_MS = 80
    _VERSION_SHIELD_REFRESH_MS = 250
    _INDEX_PROGRESS_UI_MS = 100
    _INDEX_STATUS_CACHE_MS = 1000
    _KNOWN_RECONCILE_INTERVAL_SEC = 24 * 60 * 60
    # F1 后台重搜节流：live 刷新驱动的重搜最小间隔；用户手动搜索不经过此节流
    _BG_RESEARCH_MIN_INTERVAL_SEC = 15.0
    # 手动搜刚保存的稿件可以打断 USN 的 3 秒等待。连续输入合并到一次保存防抖期。
    _SEARCH_WAKE_INTERVAL_SEC = 1.5
    # 用户刚改过查询词的宽限期，期间后台重搜不抢跑（用户主动操作永不节流）
    _USER_INPUT_GRACE_SEC = 5.0
    _EMPTY_INPUT_GRACE_SEC = 1.0
    _FULL_COVERAGE_INTERVAL_SEC = 7 * 24 * 60 * 60
    # 盘点目录对账节拍（窗口在前台时）：15 秒一轮。新文件靠热层 1 秒内可搜，
    # 这一轮主要收「目录级」变化（删除、整目录改名）并把热层并进增量层。
    _INVENTORY_RECONCILE_INTERVAL_MS = 15_000
    # ---- 托盘待机双态（2026-12-07）----
    # 99% 的时间窗口躺在托盘里没人搜。此时热层落盘、增量层整份重写都是白烧：
    # 黄区一轮对账 1.2 秒 CPU、20 万条增量层每 15~100 秒整份重写一次。
    # 待机态把落盘合并到几分钟一次；刚记账未落盘的路径由搜索线程的「内存热层」
    # 直接参与检索（SearchWorker.set_hot_overlay），唤起即搜、结果逐条一致。
    # 只有真正进过托盘（hideEvent）才进入待机态：构造后从没 show 过的窗口
    # （测试、启动早期）保持原来的 1 秒节拍。
    _STANDBY_HOT_WRITE_MS = 180_000          # 待机态热层落盘合并窗口
    _STANDBY_HOT_PENDING_MAX = 2_000         # 未落盘条目攒满这么多就提前落一次盘
    _STANDBY_RECONCILE_INTERVAL_MS = 600_000  # 待机态增量层对账：10 分钟一轮
    _STANDBY_WAKE_HOT_WRITE_MS = 10_000       # 唤起后补落一次热层（内存热层先兜着可搜性）
    _STANDBY_SLIM_DELAY_MS = 90_000          # 隐藏满 90 秒仍没唤起 → 内存瘦身一次
    _SLIM_SECOND_GC_DELAY_MS = 3_000
    # 礼让：PowerPoint 全屏放映或用户 30 秒内在本窗口打字/翻页时，非紧急的增量层
    # 对账往后推（它在后台线程里跑纯 Python 循环，会抢 GIL 让界面掉帧）；
    # 最多推 2 分钟，免得一直在用就一直不对账。
    _INTERACTION_QUIET_SEC = 30.0
    _RECONCILE_MAX_DEFER_SEC = 120.0
    _UPDATER_INIT_DELAY_MS = 1_500
    _INVENTORY_DIRS_MAX = 20_000   # 脏目录集合上限；溢出即放弃增量，交给下次完整扫描
    _INVENTORY_DIRS_PER_ROUND = 300  # 每轮最多对账多少个目录（有界后台任务）
    _HOT_WRITE_DEBOUNCE_MS = 1000    # 热层落盘防抖：存盘风暴合成一次写
    _HOT_METADATA_DEBOUNCE_MS = 30_000  # 已可搜的普通文件，仅大小/时间变化合并刷新
    _HOT_FOLD_MIN_ENTRIES = 2000     # 没有脏目录时，热层攒到这么多也开一轮并入增量层
    # 脏目录溢出后补一次全盘校准，但离上次完整扫描至少隔这么久。v2.0.3 及以前
    # 溢出就立刻重扫：一轮全盘扫描要 8 分钟，这期间临时目录、浏览器缓存照样在变，
    # 扫完又溢出，于是 50 秒后再扫一轮，真机日志里一整夜每 9 分钟一轮，
    # 进程常驻 1.3 GB。没赶上校准的目录照样走增量对账，只是超出上限的那部分要等。
    _OVERFLOW_RESCAN_MIN_SEC = 24 * 60 * 60
    _FULL_COVERAGE_DELAY_MS = 30_000
    _FULL_COVERAGE_RETRY_MS = 5_000
    _BG_LIGHT_SHUTDOWN_WAIT_MS = 250
    _BG_LIGHT_SHUTDOWN_TOTAL_WAIT_MS = 1000
    _SEARCH_SHUTDOWN_WAIT_MS = 500
    _BG_HEAVY_SHUTDOWN_WAIT_MS = 3000
    _PPT_TRANSFER_QUIT_WAIT_SEC = 10.0
    _FILE_QUIT_WAIT_SEC = 30.0  # cold PowerPoint attachment alone can take 20 s
    _FILE_OPS = {"open", "restore", "export"}
    _BG_HEAVY_LABELS = {
        "open", "restore", "export", "version-restore", "version-export", "version-recover",
        "version-restore-prepare",
        "ppt-slim-analyze", "ppt-slim-create", "ppt-transfer",
    }

    def __init__(self, conn=None, render_worker=None, thumb_worker=None, version_mgr=None,
                 do_index=True, roots: list[str] | None = None, workers: int | None = None,
                 document_search_enabled: bool | None = None,
                 smart_grouping_enabled: bool | None = None,
                 index_all_files_enabled: bool | None = None):
        super().__init__()
        self.setWindowTitle(f"PPT Doctor · PPT 查询助手   v{__version__}")
        app_icon = QApplication.instance().windowIcon()
        if app_icon.isNull():
            app_icon = QIcon(_asset_path("app.ico"))
        self.setWindowIcon(app_icon)
        self._restore_window_geometry()
        self._title_h = 64  # 自绘顶栏高度（搜索行；空白处可按住拖动窗口）
        self.setWindowFlag(Qt.FramelessWindowHint, True)  # 无边框 → 自绘玻璃标题栏
        window_drag.forbid_native_siblings()  # 原生子窗口会截走命中测试 → 拖不动

        self._theme = _load_theme()
        self._tok = theme.tok(self._theme)
        self._document_search_enabled = (
            get_document_search_enabled()
            if document_search_enabled is None else bool(document_search_enabled)
        )
        self._smart_grouping_enabled = (
            get_smart_grouping_enabled()
            if smart_grouping_enabled is None else bool(smart_grouping_enabled)
        )
        self._index_all_files_enabled = (
            get_index_all_files()
            if index_all_files_enabled is None else bool(index_all_files_enabled)
        )
        ensure_completed_index_feature_signature(self._current_index_feature_signature())
        self._feature_change_cb = None
        self._db_path = str(cfg_db_path())
        if conn is None:
            self._conn = db.open_search_index(self._db_path)
        else:
            self._conn = conn
            db.init_db(self._conn)
        self._index_roots = self._resolve_index_roots(roots)
        self._explicit_output_roots = explicit_project_output_roots(self._index_roots)

        self._results: list[FileResult] = []
        self._results_raw: list[FileResult] = []
        self._render_gen = 0
        self._bg_tasks: list[BackgroundTask] = []
        self._settings_dialogs: list = []
        self._active_heavy_op: str | None = None
        self._closing = False  # 关窗中：后台任务回调不再碰 UI（防触达已销毁控件）
        # deleteLater / owner teardown can destroy the C++ window without an
        # accepted closeEvent. Existing queued callbacks still hold Python
        # wrappers. Mark the window closed before its children disappear.
        import weakref

        def mark_destroyed(*_args, ref=weakref.ref(self)):
            window = ref()
            if window is not None:
                window._closing = True

        self.destroyed.connect(mark_destroyed)
        self._showing_recent = False
        self._recent_keep_selection = False
        self._recent_cache: list[FileResult] | None = None
        self._recent_cache_at = 0.0
        self._recent_load_inflight_token: int | None = None
        self._status_refresh_inflight_token: int | None = None
        self._index_status_cache: dict | None = None
        self._index_status_cache_at = 0.0
        self._cur: FileResult | None = None
        self._cur_item_widget: ResultItem | None = None
        self._search_seq = 0
        self._search_pending_req: int | None = None
        self._last_query_text = ""            # 最近已落地结果的查询文本（识别后台重搜）
        self._search_keep_selection = False   # 本次搜索是否「文本未变的后台重搜」（保留选中用）
        self._browse_restore_state = None
        self._pending_search_key = None  # (request id, key)：仅在对应新结果到达后执行
        self._zoom_preview_key = None
        self._sort_refresh_pending = False
        self._search_worker: SearchWorker | None = None
        self._async_search = conn is None and do_index
        self._live_refresh_after_search = False
        self._live_refresh_pending = False  # watcher 已写库、当前视图尚未完成一次尾刷新
        self._last_bg_research_ts = 0.0   # 上次后台重搜时刻（monotonic，F1）
        self._last_user_input_ts = 0.0    # 用户最近一次改查询词时刻（monotonic，F1）
        self._last_feed_wake_ts = float("-inf")
        self._live_deferred_paths: set[str] = set()
        self._search_slow_hint_req_id = 0
        self._search_slow_hint_query = ""
        self._auto_preview_token = 0
        self._auto_preview_seq = 0
        self._clipboard_copy_token = 0
        self._page_text_copy_token = 0
        self._detail_update_token = 0
        self._detail_update_force = False
        self._detail_load_inflight_token: int | None = None
        self._detail_load_inflight_path: str | None = None
        self._detail_load_inflight_file_id: int | None = None
        # F3：detail 面板当前数据对应的文件/mtime 与版本+大纲缓存；
        # 后台重搜按原 path 恢复选中时免重载，面板被重建清空则用缓存同步回填
        self._detail_loaded_path: str | None = None
        self._detail_loaded_mtime: float = 0.0
        self._detail_loaded_payload: dict | None = None
        self._version_preview_inflight: set[str] = set()
        self._restore_diff_inflight: set[tuple[str, str]] = set()
        self._detail_dot_token = 0
        self._detail_dot_inflight_token: int | None = None
        self._detail_dot_inflight_path: str | None = None
        self._detail_dot_has = False  # 最近一次红点检查结果（切 Tab 时复用，不重复查库）
        self._detail_hint_token = 0
        self._detail_hint_inflight_token: int | None = None
        self._detail_hint_inflight_path: str | None = None
        self._recent_load_token = 0
        self._status_refresh_token = 0
        self._empty_status_token = 0
        self._empty_status_inflight_token: int | None = None
        self._empty_status_inflight_mode: str | None = None
        self._empty_suggest_token = 0
        self._empty_suggest_inflight_token: int | None = None
        self._empty_query_suggestion = ""
        self._startup_index_token = 0
        self._startup_index_check_started_at = 0.0
        self._startup_index_check_last_ms = 0.0
        self._startup_index_check_last_files = 0
        self._startup_index_check_last_pages = 0
        self._startup_index_check_last_pending = 0
        self._startup_index_check_decision = "pending"
        self._startup_index_check_error = ""
        self._startup_known_checked = 0
        self._startup_known_changed = 0
        self._startup_known_remaining = 0
        self._startup_pending_queue: deque[str] = deque()
        self._startup_pending_timer: QTimer | None = None
        self._index_rebuild_reason = ""
        self._version_shield_token = 0
        self._version_shield_inflight_token: int | None = None
        self._suppress_select_preview = False
        self._preview_deferred_due_to_busy = False
        self._index_started_at = 0.0
        self._index_search_ready = False
        self._index_last_done = 0
        self._index_last_total = 0
        self._index_last_current = ""
        self._index_last_summary: dict | None = None
        self._name_index_error = ""
        self._index_progress_last_ui_at = 0.0
        self._index_progress_last_phase: str | None = None
        self._index_rate_ema = 0.0
        self._index_rate_last_done = 0
        self._index_rate_last_at = 0.0
        self._hit_idx = 0
        self._view_page = 1  # 当前预览页（原始页序，滚轮可脱离命中页自由翻）
        self._preview_direction = 1  # 最近一次翻页方向；邻页预取优先沿该方向
        self._req_id = 0
        self._req_path: str | None = None  # 当前 req_id 渲染请求的源文件 path（迟到渲染校验用）
        # F2 预览去重：成功态与在途态分离；失败/取消只释放在途 key，成功态继续挡重复 COM。
        self._last_preview_key: tuple | None = None
        self._inflight_preview_key: tuple | None = None
        self._cur_pixmap: QPixmap | None = None
        self._zoom = 1.0  # 预览缩放：1.0=适配窗口，>1 放大看细节
        self._to_tray_on_close = False
        self._thumb_btns: list[QToolButton] = []
        self._last_result_activate_at = 0.0
        # 版本组折叠（#1）：默认折叠同一 MinHash 组的历史副本为一条，点「N 个历史版本」就地展开
        self._expanded_groups: set[int] = set()              # 当前已展开的 group_id
        self._group_others: dict[int, list] = {}             # group_id -> [(idx, FileResult), ...] 隐藏的历史版本
        self._group_primary_item: dict[int, QListWidgetItem] = {}   # group_id -> 组主卡列表项
        self._group_member_items: dict[int, list] = {}       # group_id -> 已插入的成员列表项（折叠时移除）
        self._open_settings_cb = None                        # app.py 注入：状态栏热键标签点击 → 打开设置（#2）
        self._open_version_cb = None                         # app.py 注入：搜索结果 → 版本历史窗口（D6）
        self._history_hint_query = ""                        # 跨版本搜命中提示对应的 query（D3）
        self._history_hint_pending_query = ""
        self._render_plan: list = []
        self._render_plan_pos = 0
        self._render_plan_hlcss = ""
        self._render_more_item: QListWidgetItem | None = None

        self._render = render_worker or RenderWorker(self)
        if hasattr(self._render, "rendered_result"):
            self._render.rendered_result.connect(self._on_rendered)
        else:
            self._render.rendered.connect(self._on_rendered)
        self._owns_render = render_worker is None
        if self._owns_render:
            self._render.start()

        # ``thumb_worker`` remains a compatibility argument for callers on the
        # previous API. Result cards are text-only, so it is never started or used.
        self._version_mgr = version_mgr  # 版本管理（app.py 注入，详情面板用；可 None）
        self._version_backend = version_mgr
        self._facet_filters: dict[str, set] = {}  # 当前 facet 筛选（08）

        self._debounce = QTimer(self)
        self._debounce.setSingleShot(True)
        self._debounce.setInterval(280)
        self._debounce.timeout.connect(self._on_debounce_timeout)
        # 后台重搜被推迟时置位：用户不在搜索页就只记一笔，回到搜索页再刷
        self._search_stale = False
        # 托盘待机期间被拦下的后台刷新：概览 / 状态栏各记一笔，唤起时各补一次
        self._dashboard_stale = False
        self._status_stale = False
        self._passive_search = False  # 为真时本次 _do_search 是后台被动重搜（不切页）
        self._search_slow_hint_timer = QTimer(self)
        self._search_slow_hint_timer.setSingleShot(True)
        self._search_slow_hint_timer.setInterval(self._SEARCH_SLOW_HINT_MS)
        self._search_slow_hint_timer.timeout.connect(
            lambda: self._show_search_slow_hint(
                self._search_slow_hint_req_id,
                self._search_slow_hint_query,
            )
        )
        self._auto_preview_timer = QTimer(self)
        self._auto_preview_timer.setSingleShot(True)
        self._auto_preview_timer.setInterval(self._AUTO_PREVIEW_DELAY_MS)
        self._auto_preview_timer.timeout.connect(
            lambda: self._run_auto_preview(self._auto_preview_token, self._auto_preview_seq)
        )
        self._resize_preview_timer = QTimer(self)
        self._resize_preview_timer.setSingleShot(True)
        self._resize_preview_timer.setInterval(self._RESIZE_PREVIEW_DELAY_MS)
        self._resize_preview_timer.timeout.connect(lambda: self._update_pixmap())
        self._history_hint_timer = QTimer(self)
        self._history_hint_timer.setSingleShot(True)
        self._history_hint_timer.setInterval(self._HISTORY_HINT_DELAY_MS)
        self._history_hint_timer.timeout.connect(self._run_history_hint_search)
        self._detail_update_timer = QTimer(self)
        self._detail_update_timer.setSingleShot(True)
        self._detail_update_timer.setInterval(self._DETAIL_UPDATE_DELAY_MS)
        self._detail_update_timer.timeout.connect(
            lambda: self._run_detail_update(self._detail_update_token)
        )
        self._detail_dot_timer = QTimer(self)
        self._detail_dot_timer.setSingleShot(True)
        self._detail_dot_timer.setInterval(self._DETAIL_DOT_DELAY_MS)
        self._detail_dot_timer.timeout.connect(
            lambda: self._run_detail_dot_refresh(self._detail_dot_token)
        )
        # live 索引刷新去抖：watcher 在 OneDrive/PowerPoint 反复存盘时会风暴式触发
        # _after_live_index；每次都同步重跑 _do_search 会把主线程糊死（实测 maxgap
        # 7.89s 未响应）。合并成一次延迟刷新：风暴 N 个事件 → 最多 1 次搜索。
        self._live_refresh = QTimer(self)
        self._live_refresh.setSingleShot(True)
        self._live_refresh.setInterval(self._LIVE_REFRESH_DEBOUNCE_MS)
        self._live_refresh.timeout.connect(self._do_live_refresh)
        self._live_status_refresh = QTimer(self)
        self._live_status_refresh.setSingleShot(True)
        self._live_status_refresh.setInterval(self._LIVE_STATUS_REFRESH_MS)
        self._live_status_refresh.timeout.connect(lambda: self._refresh_status())
        self._version_shield_refresh_timer = QTimer(self)
        self._version_shield_refresh_timer.setSingleShot(True)
        self._version_shield_refresh_timer.setInterval(self._VERSION_SHIELD_REFRESH_MS)
        self._version_shield_refresh_timer.timeout.connect(
            lambda: self._run_version_shield_refresh(self._version_shield_token)
        )
        self._ui_loop_samples = 0
        self._ui_loop_last_tick = time.monotonic()
        self._ui_loop_last_gap_ms = 0.0
        self._ui_loop_max_gap_ms = 0.0
        self._ui_loop_slow_gaps = 0
        self._ui_loop_timer = QTimer(self)
        self._ui_loop_timer.setInterval(self._UI_LOOP_INTERVAL_MS)
        self._ui_loop_timer.timeout.connect(self._record_ui_loop_tick)
        self._render_cache_maintenance_timer = QTimer(self)
        self._render_cache_maintenance_timer.setSingleShot(True)
        self._render_cache_maintenance_timer.setInterval(60_000)
        self._render_cache_maintenance_timer.timeout.connect(
            self._schedule_render_cache_maintenance
        )

        self._build_ui()
        self._apply_theme(self._theme, persist=False)
        if self._async_search:
            self._search_worker = SearchWorker(self._db_path, self)
            self._search_worker.searched.connect(self._on_search_done)
            self._search_worker.start()

        self._indexer: IndexWorker | None = None
        self._coverage_scan_roots: list[str] | None = None
        self._coverage_scan_reason = ""
        self._starting_automatic_coverage = False
        self._coverage_scan_timer = QTimer(self)
        self._coverage_scan_timer.setSingleShot(True)
        self._coverage_scan_timer.setInterval(self._FULL_COVERAGE_DELAY_MS)
        self._coverage_scan_timer.timeout.connect(self._run_scheduled_coverage_scan)
        # 实时索引后台线程：保存事件不在主线程 parse/写库（防 UI 冻结）。
        # do_index=False 的测试无此线程，走 _index_file_live 的同步兜底。
        self._live: LiveIndexer | None = None
        self._live_overflow_extra_dirs: dict[str, str] = {}
        self._live_overflow_signal.connect(self._on_live_overflow, Qt.QueuedConnection)
        if do_index:
            self._live = LiveIndexer(
                self._db_path,
                allowed_exts_provider=self._enabled_index_exts,
                compute_content_hash_provider=lambda: self._smart_grouping_enabled,
                explicit_output_roots_provider=self.explicit_output_roots,
                index_all_files_provider=lambda: self._index_all_files_enabled,
                max_pending=self._LIVE_MAX_PENDING,
                # 溢出与泄压都在后台/任意线程触发：只发信号，排队切回主线程再处理
                on_overflow=self._live_overflow_signal.emit,
                on_overflow_drained=self._live_overflow_signal.emit,
            )
            self._live.indexed.connect(self._on_live_indexed)
            self._live.start()
        # 「索引所有文件」的目录级实时对账：watcher 只上报「有非内容文件变动的目录」，
        # 这里合并去重 + 定时批量 scandir 对账。成本与事件数无关，只与目录内条目数
        # 有关，浏览器缓存那种一分钟几千次 churn 会被折叠成一个目录名。
        # 用 dict 当有序集合：先来先对账。set.pop() 顺序随机，churn 目录多时
        # 用户刚存文件的那个目录可能一直轮不到（2026-11-21 真机：5 分钟仍搜不到）
        self._dirty_inventory_dirs: dict[str, None] = {}
        self._inventory_dirs_overflowed = False
        self._doc_coverage_pending = False
        self._doc_coverage_pending_reason = ""
        self._live_overflow_capped_roots: dict[str, str] = {}
        # 文件名热层：流水账逐条报上来的路径，1 秒内单独落一份小索引（hot_names.py）
        self._hot_names = hot_names.HotNames()
        self._hot_write_inflight = False
        self._hot_write_again = False
        self._hot_write_timer = QTimer(self)
        self._hot_write_timer.setSingleShot(True)
        self._hot_write_timer.setInterval(self._HOT_WRITE_DEBOUNCE_MS)
        self._hot_write_timer.timeout.connect(self._write_hot_layer)
        self._hot_write_failures = 0
        self._tray_standby = False
        self._standby_entered_at = 0.0
        self._standby_stats = {"entered": 0, "hot_writes": 0, "reconciles": 0,
                               "slimmed": 0, "deferred_reconciles": 0}
        self._last_interaction_ts = 0.0
        self._reconcile_deferred_since = 0.0
        self._preview_slimmed = False
        self._standby_slim_timer = QTimer(self)
        self._standby_slim_timer.setSingleShot(True)
        self._standby_slim_timer.setInterval(self._STANDBY_SLIM_DELAY_MS)
        self._standby_slim_timer.timeout.connect(self._slim_hidden_memory)
        self._use_policy_roots = bool(do_index or roots is not None)
        if self._index_all_files_enabled:
            try:
                if self._use_policy_roots:
                    try:
                        # 生产启动或显式指定 roots 时顺手剔掉已被索引规则排除的路径（旧数据自净）
                        self._hot_names.restore_from_disk(index_roots=self._index_roots)
                    except TypeError:
                        self._hot_names.restore_from_disk()
                else:
                    self._hot_names.restore_from_disk()
                if getattr(self._hot_names, "needs_disk_cleanup", False):
                    self._hot_write_timer.start()   # 剔过条目：重写一次热层文件
            except Exception:  # noqa: BLE001 热层坏了就当空的，不影响启动
                _log.warning("hot name layer restore failed", exc_info=True)
        if do_index and self._db_path:
            QTimer.singleShot(12_000, self._schedule_background_fts_verify)
        self._last_full_scan_wall = 0.0  # 上次完整扫描成功结束的时间（time.time）
        # 已知文件对账单飞：最多 1 轮在途 + 1 轮尾随，断档风暴不再一次建十几个线程
        self._known_reconcile_inflight = False
        self._known_reconcile_pending = False
        self._known_reconcile_pending_token = 0
        # 自动全扫失败退避：5 → 10 → 20 → 60 分钟封顶；手动重扫不受限并清零
        self._full_scan_failures = 0
        self._full_scan_backoff_until = 0.0
        self._current_scan_automatic = False
        self._inventory_reconcile_inflight = False
        self._inventory_reconcile_timer = QTimer(self)
        self._inventory_reconcile_timer.setInterval(self._INVENTORY_RECONCILE_INTERVAL_MS)
        self._inventory_reconcile_timer.timeout.connect(self._run_inventory_reconcile)
        if do_index and self._index_all_files_enabled:
            self._inventory_reconcile_timer.start()
        self._overlay_purge_retried = False
        if do_index and self._index_all_files_enabled and self._overlay_purge_supported():
            # 启动后延后做一次空批净化：把历史增量层里已被排除规则覆盖的旧条目清掉
            QTimer.singleShot(self._OVERLAY_PURGE_DELAY_MS, self._run_overlay_purge)
        if do_index:
            self._schedule_startup_index_check(self._index_roots, workers)
            self._render_cache_maintenance_timer.start()
        else:
            self._refresh_status()
        self._show_recent()  # 启动即列最近文件（空搜索默认视图，无需先输入再清空）
        self._welcome = None  # 首次欢迎覆盖层（app.py 在 show 后调 maybe_show_welcome）
        self._enable_native_frame()  # 无边框窗口找回系统缩放/Snap/最大化/Win11 圆角
        # 增量自动更新：仅打包态后台静默检查；发现新版在标题栏给非模态 chip。dev/测试不联网不打扰
        self._updater = None
        if do_index and _is_frozen():
            # 首屏画出来之后再导入更新模块（连带 urllib/http/email），检查时刻不变：
            # 原来 2.5 秒提示上次更新结果、4 秒开始检查，这里 1.5 秒建好后再各等 1/2.5 秒。
            QTimer.singleShot(self._UPDATER_INIT_DELAY_MS, self._init_updater)
        QTimer.singleShot(0, self._start_ui_loop_monitor)
        app = QApplication.instance()
        if app is not None:
            app.installEventFilter(self)

    def _init_updater(self) -> None:
        if self._closing or self._updater is not None:
            return
        from .update_ui import UpdateController
        self._updater = UpdateController(
            self.update_chip, update_base_url(), self.force_quit, self)
        QTimer.singleShot(4000 - self._UPDATER_INIT_DELAY_MS, self._updater.start_check)
        # 有没看过的新版本 → 侧栏「设置」挂红点；侧栏版本号可点开更新中心
        # 有新版本时红点亮在侧栏「更新」上（入口从设置挪到侧栏左下角）
        self._updater.state_changed.connect(self._refresh_update_rail)
        self._updater.unread_changed.connect(lambda *_a: self._refresh_update_rail())
        if getattr(self, "gt_ver", None) is not None:
            self.gt_ver.setCursor(Qt.PointingHandCursor)
            self.gt_ver.setToolTip("点击检查更新")
            self.gt_ver.installEventFilter(self)
        # 上次一键更新的结果（成功 / 已回滚）只提示一次
        QTimer.singleShot(2500 - self._UPDATER_INIT_DELAY_MS,
                          lambda: self._updater is not None
                          and self._updater.announce_last_result(self._toast))
        self._refresh_update_rail()

    def _record_ui_loop_tick(self, now: float | None = None) -> None:
        now = time.monotonic() if now is None else now
        expected = self._UI_LOOP_INTERVAL_MS / 1000.0
        gap_ms = max(0.0, (now - self._ui_loop_last_tick - expected) * 1000.0)
        self._ui_loop_last_tick = now
        self._ui_loop_samples += 1
        self._ui_loop_last_gap_ms = gap_ms
        self._ui_loop_max_gap_ms = max(self._ui_loop_max_gap_ms, gap_ms)
        if gap_ms >= self._UI_LOOP_SLOW_GAP_MS:
            self._ui_loop_slow_gaps += 1

    def _start_ui_loop_monitor(self) -> None:
        if self._closing:
            return
        self._ui_loop_last_tick = time.monotonic()
        if not self._ui_loop_timer.isActive():
            self._ui_loop_timer.start()

    def _schedule_render_cache_maintenance(self) -> None:
        """Trim old page PNGs in a background lane, never on preview response."""
        if self._closing:
            return
        if (
            (self._indexer is not None and self._indexer.isRunning())
            or self._search_pending_req is not None
            or self._active_heavy_op is not None
        ):
            self._render_cache_maintenance_timer.start(60_000)
            return
        task = BackgroundTask(
            renderer_mod.maintain_render_cache,
            "render-cache-maintenance",
        )
        self._bg_tasks.append(task)
        task.finished.connect(
            lambda task=task: self._bg_tasks.remove(task)
            if task in self._bg_tasks else None
        )
        task.start()

    def diagnostic_lines(self) -> list[str]:
        lines = [
            "index_roots: " + (" | ".join(self._index_roots) or "(none)"),
            "explicit_project_outputs: "
            + (" | ".join(self._explicit_output_roots) or "(none)"),
            "ui_loop: "
            f"samples={self._ui_loop_samples} "
            f"last_gap={self._ui_loop_last_gap_ms:.0f} ms "
            f"max_gap={self._ui_loop_max_gap_ms:.0f} ms "
            f"slow_gaps={self._ui_loop_slow_gaps} "
            f"threshold={self._UI_LOOP_SLOW_GAP_MS} ms"
        ]
        indexer_running = self._indexer is not None and self._indexer.isRunning()
        if indexer_running:
            elapsed_ms = max(0.0, (time.monotonic() - self._index_started_at) * 1000.0) if self._index_started_at else 0.0
            phase = "search-ready" if self._index_search_ready else "scanning"
            lines.append(
                "index_active: "
                f"phase={phase} elapsed={elapsed_ms:.0f} ms "
                f"done={self._index_last_done} total={self._index_last_total} "
                f"current={os.path.basename(self._index_last_current or '') or '-'} "
                f"deferred_live={len(self._live_deferred_paths)}")
        elif self._index_last_summary is not None:
            summary = self._index_last_summary
            lines.append(
                "index_last: "
                f"indexed={summary.get('indexed', 0)} "
                f"deleted={summary.get('deleted', 0)} "
                f"error={summary.get('error', '') or '-'}")
        elif self._live_deferred_paths:
            lines.append(f"index_deferred_live: {len(self._live_deferred_paths)}")
        lines.append(
            "startup_index_check: "
            f"decision={self._startup_index_check_decision} "
            f"last_ms={self._startup_index_check_last_ms:.0f} "
            f"files={self._startup_index_check_last_files} "
            f"pages={self._startup_index_check_last_pages} "
            f"pending={self._startup_index_check_last_pending} "
            f"known_checked={self._startup_known_checked} "
            f"known_changed={self._startup_known_changed} "
            f"known_remaining={self._startup_known_remaining} "
            f"pending_resume_queued={len(self._startup_pending_queue)} "
            f"rebuild={self._index_rebuild_reason or '-'} "
            f"error={self._startup_index_check_error or '-'}"
        )
        if self._version_mgr is not None:
            if not _backend_is_initialized(self._version_mgr):
                lines.append("version_reconcile: backend=starting")
            elif _backend_supports(self._version_mgr, "diagnostic_lines"):
                try:
                    lines.extend(self._version_mgr.diagnostic_lines())
                except Exception as exc:  # noqa: BLE001
                    lines.append(f"version_reconcile: diagnostic_error={type(exc).__name__}")
        feature_runtime = getattr(self, "_feature_runtime", None)
        if feature_runtime is not None and hasattr(feature_runtime, "diagnostic_lines"):
            try:
                lines.extend(feature_runtime.diagnostic_lines())
            except Exception as exc:  # noqa: BLE001
                lines.append(f"feature_runtime: diagnostic_error={type(exc).__name__}")
        for name, worker in (("render_worker", self._render),):
            if worker is not None and hasattr(worker, "diagnostic_lines"):
                try:
                    lines.extend(worker.diagnostic_lines())
                except Exception as exc:  # noqa: BLE001
                    lines.append(f"{name}: diagnostic_error={type(exc).__name__}")
        if hasattr(renderer_mod, "diagnostic_lines"):
            lines.extend(renderer_mod.diagnostic_lines())
        return lines

    @staticmethod
    def _resolve_index_roots(roots: list[str] | None) -> list[str]:
        selected = list(roots or ())
        if not selected:
            from ..config import _clean_index_roots, get_index_roots
            custom = list(get_index_roots())
            env = os.environ.get("PPTX_FINDER_ROOTS", "").strip()
            # env 根与自定义根同口径清洗（去空白/尾分隔符/normcase 去重）：
            # 不清洗时尾分隔符变体会成为独立根，同一棵树被重复扫描
            env_roots = list(_clean_index_roots(env.split(os.pathsep))) if env else []
            if custom:
                # 自定义根是增量语义：本地固定盘照索，env 作为追加，按 normcase 去重
                from ..scanner import fixed_drives
                seen: set[str] = set()
                for root in custom + fixed_drives() + env_roots:
                    key = os.path.normcase(root)
                    if key not in seen:
                        seen.add(key)
                        selected.append(root)
            elif env_roots:
                # 无自定义根时保留旧行为：env 单独存在仍是完整索引范围（脚本靠它限定）
                selected = env_roots
        if not selected:
            from ..scanner import fixed_drives
            selected = fixed_drives()
        return [
            root if os.path.isabs(root) else os.path.abspath(root)
            for root in selected
        ]

    def index_roots(self) -> list[str]:
        """The one root contract shared by scans, live events, and versions."""
        return list(self._index_roots)

    def explicit_output_roots(self) -> tuple[str, ...]:
        return tuple(self._explicit_output_roots)

    # ---------- UI ----------
    def _build_ui(self) -> None:
        central = AuroraCentral(self)  # 自绘极光底（读 self._tok），objectName 为 "central"
        self._central = central
        # v2.0 白色工作台：左侧整高侧栏（品牌 + 导航 + 工具 + 主题），右侧是顶栏与页面
        outer = QHBoxLayout(central)
        # HUB-H 冷白工作室：灰画布上浮起白色导航岛与内容面板，彼此留 10px 缝
        self._outer_layout = outer
        outer.setContentsMargins(10, 10, 10, 6)
        outer.setSpacing(10)
        right_col = QWidget()
        right_col.setObjectName("mainColumn")
        right_col.setAttribute(Qt.WA_StyledBackground, True)
        root = QVBoxLayout(right_col)
        # 内缩 5px：子控件是方角的同色底，贴边会把面板 16px 圆角盖成直角
        root.setContentsMargins(5, 5, 5, 5)
        self._column_layout = root
        root.setSpacing(0)

        root.addWidget(self._build_glass_title())  # 无边框窗口的自绘顶栏（搜索 + 窗口按钮）

        # 合一工具栏后，topBar 仅承载搜索语法提示行（hint 隐藏时高度为 0）
        top = QWidget()
        top.setObjectName("topBar")
        tl = QVBoxLayout(top)
        tl.setContentsMargins(2, 0, 2, 0)
        tl.setSpacing(0)
        self.query_hint = QLabel("")
        self.query_hint.setObjectName("queryHint")
        self.query_hint.setWordWrap(True)
        self.query_hint.hide()
        tl.addWidget(self.query_hint)
        root.addWidget(top)

        split = QSplitter(Qt.Horizontal)
        split.setObjectName("mainSplit")
        split.setHandleWidth(5)
        left = QWidget()
        left.setObjectName("listPane")
        ll = QVBoxLayout(left)
        ll.setContentsMargins(0, 0, 0, 0)
        ll.setSpacing(0)
        self.list_head = QWidget()
        self.list_head.setObjectName("listHeadBar")
        head_rows = QVBoxLayout(self.list_head)
        head_rows.setContentsMargins(12, 6, 10, 4)
        head_rows.setSpacing(6)
        hr = QHBoxLayout()
        hr.setSpacing(8)
        hr2 = QHBoxLayout()
        hr2.setSpacing(8)
        head_rows.addLayout(hr)
        head_rows.addLayout(hr2)
        # 左侧条件行：已选 facet 条件 chip（点 ✕ 移除）+ 虚线「+ 筛选」浮层入口，
        # 随 listHeadBar 一起显隐；零选中时只剩「+ 筛选」
        self.facet_bar = QWidget()
        self.facet_bar.setObjectName("facetBar")
        fb = QHBoxLayout(self.facet_bar)
        fb.setContentsMargins(0, 0, 0, 0)
        fb.setSpacing(6)
        self.facet_add_chip = QPushButton("+ 筛选")
        self.facet_add_chip.setObjectName("facetAdd")
        self.facet_add_chip.setCursor(Qt.PointingHandCursor)
        self.facet_add_chip.setAccessibleName("筛选")
        self.facet_add_chip.setToolTip("按时间 / 类型 / 页数 / 文件夹筛选")
        self.facet_add_chip.clicked.connect(self._toggle_facet)
        fb.addWidget(self.facet_add_chip)
        hr2.addWidget(self.facet_bar, 0)
        hr2.addStretch(1)
        self._retry_search_btn = QPushButton("重试搜索")
        self._retry_search_btn.setObjectName("suggBtn")
        self._retry_search_btn.clicked.connect(self._do_search)
        self._retry_search_btn.hide()
        hr2.addWidget(self._retry_search_btn)
        self.result_count = QLabel("")
        self.result_count.setObjectName("listHead")
        hr.addWidget(self.result_count, 1)
        self.sort_combo = QComboBox()
        self.sort_combo.setObjectName("sortCombo")
        self.sort_combo.addItems(["相关度", "最近修改", "文件名", "大小", "路径"])
        self.sort_combo.setToolTip("第一排序条件")
        self.sort_combo.currentIndexChanged.connect(self._on_sort_changed)
        hr.addWidget(self.sort_combo, 0)
        self.sort_secondary = QComboBox()
        self.sort_secondary.setObjectName("sortSecondary")
        self.sort_secondary.addItems(
            ["不叠加", "最近修改", "文件名", "相关度", "大小", "路径"])
        self.sort_secondary.setToolTip("第二排序条件；例如先按文件名，再按最近修改")
        self.sort_secondary.currentIndexChanged.connect(self._on_sort_changed)
        hr.addWidget(self.sort_secondary, 0)
        self.sort_desc_btn = QPushButton("↓")
        self.sort_desc_btn.setObjectName("chip")
        self.sort_desc_btn.setCheckable(True)
        self.sort_desc_btn.setAccessibleName("反向排序")
        self.sort_desc_btn.setToolTip("反向排序（把当前顺序整个倒过来）")
        self.sort_desc_btn.setFixedWidth(30)
        self.sort_desc_btn.toggled.connect(self._on_sort_direction_changed)
        hr.addWidget(self.sort_desc_btn, 0)
        self.match_mode_combo = QComboBox()
        # 复用排序下拉的样式名：外观本就该一致；另起名字就得改 theme.py，而样式表逐字节
        # 守卫（test_scale_1_byte_safe_vs_git_head）比的是 HEAD，合并闸门里必然失败
        self.match_mode_combo.setObjectName("sortCombo")
        self.match_mode_combo.addItems(["模糊匹配", "精确匹配"])
        self.match_mode_combo.setAccessibleName("匹配方式")
        self.match_mode_combo.setToolTip(
            "模糊匹配（默认）：先按原词找；结果很少时自动联想错别字、别名，"
            "联想结果排在后面并标「联想」\n"
            "精确匹配：只认原词，英文/数字按完整单词（RAN 不再命中 brand），不联想")
        if get_search_exact_match():
            self.match_mode_combo.setCurrentIndex(1)
        self.match_mode_combo.currentIndexChanged.connect(self._on_match_mode_changed)
        hr2.addWidget(self.match_mode_combo, 0)
        self.case_sensitive_btn = QPushButton("Aa 大小写")
        self.case_sensitive_btn.setObjectName("chip")
        self.case_sensitive_btn.setCheckable(True)
        self.case_sensitive_btn.setChecked(False)
        self.case_sensitive_btn.setAccessibleName("区分大小写")
        self.case_sensitive_btn.setToolTip(
            "区分英文大小写；默认关闭。开启后 AI 不再匹配 ai"
        )
        self.case_sensitive_btn.toggled.connect(self._on_case_sensitive_changed)
        hr2.addWidget(self.case_sensitive_btn, 0)
        # 窄窗口时排序/匹配下拉可以收窄，结果计数可以省略号截断，不把整窗最小宽度顶高
        for w in (self.sort_combo, self.sort_secondary, self.match_mode_combo):
            w.setMinimumWidth(92)
            w.setMinimumHeight(28)       # 只给下限：应用字号放大时允许长高，不裁字
        self.sort_desc_btn.setFixedWidth(28)
        self.sort_desc_btn.setMinimumHeight(28)
        self.case_sensitive_btn.setMinimumHeight(28)
        self.facet_add_chip.setMinimumHeight(28)
        # 「模糊匹配」四个字在 100px 里会被裁掉一截：按最长项实际字宽给足（含箭头留白）
        fm = self.match_mode_combo.fontMetrics()
        self.match_mode_combo.setMinimumWidth(
            max(120, max(fm.horizontalAdvance(t) for t in ("模糊匹配", "精确匹配")) + 48))
        self.result_count.setMinimumWidth(40)
        self.result_count.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        self.list_head.hide()
        ll.addWidget(self.list_head)
        self.result_list = QListWidget()
        self.result_list.setObjectName("resultList")
        # 方案 D：结果列表不出横向滚动条（路径已中间省略 + 悬停看全路径）
        self.result_list.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.result_list.currentItemChanged.connect(self._on_select)
        self.result_list.itemActivated.connect(self._on_activate)
        self.result_list.itemDoubleClicked.connect(self._on_activate)
        self.result_list.setContextMenuPolicy(Qt.CustomContextMenu)
        self.result_list.customContextMenuRequested.connect(self._context_menu)
        result_scroll = self.result_list.verticalScrollBar()
        result_scroll.actionTriggered.connect(
            lambda _action: QTimer.singleShot(0, self._load_more_if_near_bottom))
        ll.addWidget(self.result_list, 1)
        self._history_hint = QLabel("")
        self._history_hint.setObjectName("listHead")
        self._history_hint.setCursor(Qt.PointingHandCursor)
        self._history_hint.setWordWrap(True)
        self._history_hint.setContentsMargins(12, 2, 12, 6)
        self._history_hint.hide()
        self._history_hint.mousePressEvent = lambda _e: self._open_history_hint()
        ll.addWidget(self._history_hint)
        self._build_empty_hint(ll)
        # 主区页面化后，列表区 left（含 result_list 及全部信号绑定）直接做 splitter 左栏；
        # 原 listStack 二选一容器退役，仪表盘提升为顶层页。
        self._list_pane = left
        # facet 不再占 splitter 栏位：改为「+ 筛选」chip 呼出的非模态浮层（点外面自动关闭）
        self.facet_panel = FacetPanel(self._tok, parent=self)
        self.facet_panel.setWindowFlags(Qt.Popup | Qt.FramelessWindowHint)
        self.facet_panel.setMinimumWidth(240)
        self.facet_panel.setMaximumHeight(460)
        self.facet_panel.filters_changed.connect(self._apply_facet)
        self.facet_panel.filters_changed.connect(self._refresh_facet_chips)
        self.facet_panel.installEventFilter(self)
        self.facet_panel.hide()
        split.addWidget(left)
        split.addWidget(self._build_preview())
        # 详情区嵌入预览卡（四 Tab：预览/大纲/版本/详情，在 _build_preview 内构造）；信号接线不变
        self.detail_panel.restore_requested.connect(self._act_restore_version)
        self.detail_panel.export_requested.connect(self._act_export_version)
        self.detail_panel.preview_requested.connect(self._request_version_preview)
        self.detail_panel.page_requested.connect(self._act_goto_page)
        self.detail_panel.slim_requested.connect(self._open_slim_window)
        self.detail_panel.copy_path_requested.connect(
            lambda p: self._copy_text_with_toast(p, "已复制完整路径"))
        self.detail_panel.open_folder_requested.connect(self._open_folder_path)
        split.setStretchFactor(0, 5)
        split.setStretchFactor(1, 6)
        split.setSizes([520, 660])
        self._split = split

        # 主区四页一个栈：搜索（splitter 原样）/ 概览（DashboardView 全宽）/
        # 版本 + 健康（懒加载容器，首次切入才构造嵌入窗口）
        self.dashboard = DashboardView(self)
        # 概览页套一层滚动区，否则它 652px 的内容高度会变成**整个窗口的最小高度**。
        # 实测：不套时窗口缩不到 1280x747 以下，而 1920x1080@150% 的可用高度只有
        # 约 672 —— 窗口比工作区还高 75px，下边缘压在任务栏下面抓不到，这正是
        # 用户说的「尺寸不可控」里比写死 resize 更深的那一层。
        dash_scroll = QScrollArea()
        dash_scroll.setObjectName("dashScroll")
        dash_scroll.setWidgetResizable(True)
        dash_scroll.setFrameShape(QFrame.NoFrame)
        dash_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        dash_scroll.setWidget(self.dashboard)
        self._dash_scroll = dash_scroll
        self._version_page_win = None
        self._health_page_win = None
        self._page_stack = QStackedWidget()
        self._page_stack.setObjectName("pageStack")
        self._pages: dict[str, QWidget] = {"search": split, "dashboard": dash_scroll}
        # 「素材」一级页：首次切入才构造（合同 §3.1：有 MaterialTabWidget 就挂，没有就放占位）
        self._material_tab = None
        self._material_status = ""
        mat_page = QWidget()
        mat_page.setObjectName("page_material")
        mat_lay = QVBoxLayout(mat_page)
        mat_lay.setContentsMargins(0, 0, 0, 0)
        mat_lay.setSpacing(0)
        self._pages["material"] = mat_page
        self._material_page_lay = mat_lay
        for key in ("version", "health"):
            container = QWidget()
            container.setObjectName(f"page_{key}")
            cl = QVBoxLayout(container)
            cl.setContentsMargins(16, 10, 16, 10)
            cl.setSpacing(0)
            self._pages[key] = container
        self._version_page_lay = self._pages["version"].layout()
        self._health_page_lay = self._pages["health"].layout()
        for key in ("search", "material", "dashboard", "version", "health"):
            self._page_stack.addWidget(self._pages[key])
        self._page_stack.setCurrentWidget(dash_scroll)  # 启动默认页 = 概览

        wrap = QWidget()
        wrap.setObjectName("contentWrap")
        wl = QVBoxLayout(wrap)
        wl.setContentsMargins(0, 0, 0, 0)  # 白色工作台：面板贴边铺满，用细分隔线区分
        wl.addWidget(self._page_stack)
        root.addWidget(wrap, 1)

        outer.addWidget(self._build_nav_rail())
        outer.addWidget(right_col, 1)

        self.setCentralWidget(central)

        self.status = self.statusBar()
        self.status.setObjectName("statusBar")
        self.index_phase_label = QLabel("")
        self.index_phase_label.setObjectName("indexPhase")
        self.index_phase_label.hide()
        self.status.addWidget(self.index_phase_label)
        self.index_bar = IndexActivityBar()
        self.index_bar.setObjectName("indexBar")
        self.index_bar.set_accent_color(self._tok["acc"])
        self.index_bar.hide()
        self.status.addWidget(self.index_bar)
        self.index_count_label = QLabel("")
        self.index_count_label.setObjectName("indexCount")
        self.index_count_label.hide()
        self.status.addWidget(self.index_count_label)
        self.pct_label = QLabel("")
        self.pct_label.setObjectName("pctLabel")
        self.pct_label.hide()
        self.status.addWidget(self.pct_label)
        self.type_rail = self._build_type_rail()  # 分类型索引进度迷你条（设计 D）
        self.status.addWidget(self.type_rail)
        self.type_rail.hide()
        self._type_conn = None          # 分类型计数用的独立只读连接（懒开，避免主线程抢写锁）
        self._type_rail_last_at = 0.0   # 分类型条刷新节流时间戳
        self.status_dot = QLabel("●")
        self.status_dot.setObjectName("statusDot")
        self.status_dot.hide()
        self.status.addWidget(self.status_dot)
        self.status_label = QLabel("准备中…")
        self.status.addWidget(self.status_label)
        self.name_index_retry_btn = QPushButton("重试")
        self.name_index_retry_btn.setToolTip("重新查找文件并建立索引，查找期间仍可搜索已有结果")
        self.name_index_retry_btn.clicked.connect(lambda: self._request_full_rescan())
        self.name_index_retry_btn.hide()
        self.status.addWidget(self.name_index_retry_btn)
        # 无权限文件夹静默跳过、只记日志（2026-11-25 田哥：状态栏不再显示「N 个文件夹无权限，可能有遗漏」）
        self._scan_unreadable_dirs = 0
        self.last_index_label = QLabel("")
        self.last_index_label.setObjectName("lastIndexLabel")
        self.last_index_label.setToolTip("上次全量索引完成时间；实时增量索引持续进行中")
        self.last_index_label.hide()  # 首次全量索引完成后才显示
        self.status.addWidget(self.last_index_label)
        self.version_shield = QLabel("")
        self.version_shield.setObjectName("verShield")
        self.version_shield.hide()  # 有版本后才显示
        self.status.addPermanentWidget(self.version_shield)
        self.hotkey_label = QLabel(f"全局热键 {get_hotkey()}")
        self.hotkey_label.setObjectName("hotkeyLabel")
        self.hotkey_label.setCursor(Qt.PointingHandCursor)
        self.hotkey_label.setToolTip("点击修改全局唤起热键")
        self.hotkey_label.installEventFilter(self)  # 点击 → 打开设置（#2 热键可改）
        self.status.addPermanentWidget(self.hotkey_label)

        self._init_toast()
        self._init_spinner()
        self._install_shortcuts()

    # ---------- 左侧导航轨（方案 D：悬浮药丸，图标在上、文字在下） ----------
    _RAIL_W = 72
    #: 窄于 _RAIL_COMPACT_BELOW 时只留图标（1280 逻辑宽仍保留文字）
    _RAIL_COMPACT_W = 60
    _RAIL_COMPACT_BELOW = 1180
    #: 矮于这个高度（如 1920×1080@150% 的 672）也收成纯图标，11 个入口才放得下
    _RAIL_COMPACT_BELOW_H = 760
    #: 工作页（顺序即侧栏顺序）
    _RAIL_PAGES = (("search", "搜索", "搜索 PPT 内容与文件名", "search"),
                   ("material", "素材", "团队素材与我的收藏", "materials"),
                   ("dashboard", "概览", "库概览", "dashboard"),
                   ("health", "健康", "库体检与运行诊断", "health"),
                   ("version", "版本", "版本管理", "version"))

    def _build_nav_rail(self) -> QWidget:
        """悬浮药丸导航轨：Logo / 工作页（搜索·素材·概览·健康·版本）/ 浮窗工具（截图·转字·报告，
        带角标）/ 底部（更新·设置·深浅）。装饰容器本身不设 tooltip、不接鼠标事件，空白处仍可拖窗。"""
        rail = QWidget()
        rail.setObjectName("navRail")
        rail.setAttribute(Qt.WA_StyledBackground, True)
        rail.setFixedWidth(self._RAIL_W)
        lay = QVBoxLayout(rail)
        lay.setContentsMargins(6, 14, 6, 12)
        lay.setSpacing(4)
        # 轨的按钮高度不反推整窗最小高度：1280×672 这类矮窗先能缩下来，再由 resizeEvent 收成纯图标
        lay.setSizeConstraint(QVBoxLayout.SetNoConstraint)
        rail.setMinimumHeight(0)
        rail.setSizePolicy(QSizePolicy.Fixed, QSizePolicy.Ignored)

        logo = QLabel()
        logo.setObjectName("railLogo")
        logo_pm = QPixmap(_asset_path("logo.png"))
        if not logo_pm.isNull():
            ratio = 3.0
            logo_pm = logo_pm.scaled(round(36 * ratio), round(36 * ratio),
                                     Qt.KeepAspectRatio, Qt.SmoothTransformation)
            logo_pm.setDevicePixelRatio(ratio)
            logo.setPixmap(logo_pm)
        logo.setFixedSize(36, 36)
        logo.setAlignment(Qt.AlignCenter)
        lay.addWidget(logo, 0, Qt.AlignHCenter)
        # 品牌文字与版本号收进 Logo 下方的隐藏标签（保留属性供更新提示等复用）
        name = QLabel("PPT Doctor", rail)
        name.setObjectName("gtName")
        name.hide()
        ver = QLabel(f"v{__version__}", rail)
        if getattr(sys, 'frozen', False):
            from ..editions import current_edition, LABELS
            ver.setText(f'v{__version__} · {LABELS[current_edition()]}')
        ver.setObjectName("gtVer")
        ver.hide()
        self.gt_ver = ver
        self._rail_brand_text = ()
        lay.addSpacing(10)

        self._rail_page_btns: dict[str, QToolButton] = {}
        for key, label, tip, _icon in self._RAIL_PAGES:
            btn = self._mk_rail_btn(label, tip)
            btn.setCheckable(True)
            btn.clicked.connect(lambda _checked=False, k=key: self._on_rail_page_clicked(k))
            lay.addWidget(btn, 0, Qt.AlignHCenter)
            self._rail_page_btns[key] = btn
        self.rail_material_btn = self._rail_page_btns["material"]
        self.rail_material_btn.setAccessibleName("素材库")
        lay.addSpacing(6)
        sep = QFrame()
        sep.setObjectName("railSep")
        sep.setFixedSize(36, 1)
        lay.addWidget(sep, 0, Qt.AlignHCenter)
        lay.addSpacing(6)
        # 浮窗工具：在桌面上直接操作，不占主窗口；右上角小角标表示「另开浮窗」
        self.rail_screenshot_btn = self._mk_rail_btn(
            "截图", "截图（浮窗）：普通截图、滚动截图、小图模式（每张 ≤50 KB）、录制 GIF", popout=True)
        self.rail_screenshot_btn.setAccessibleName("截图")
        self.rail_screenshot_btn.clicked.connect(self._open_screenshot_from_rail)
        lay.addWidget(self.rail_screenshot_btn, 0, Qt.AlignHCenter)
        self.rail_imgtext_btn = self._mk_rail_btn("转字", "图片转可编辑文字", popout=True)
        self.rail_imgtext_btn.setAccessibleName("图片转可编辑文字")
        self.rail_imgtext_btn.clicked.connect(self._open_imgtext_from_rail)
        lay.addWidget(self.rail_imgtext_btn, 0, Qt.AlignHCenter)
        self.rail_report_btn = self._mk_rail_btn("报告", "我的胶片报告（浮窗）", popout=True)
        self.rail_report_btn.setAccessibleName("打开胶片报告")
        self.rail_report_btn.clicked.connect(self._open_report_from_rail)
        lay.addWidget(self.rail_report_btn, 0, Qt.AlignHCenter)
        lay.addStretch(1)
        # 「更新」常驻侧栏底部（v2.0.3 田哥要求：原来入口藏在设置里、找不到）：
        # 平时显示「更新」，有新版本 / 下载中 / 待重启时文字跟着变，并亮红点。
        self.rail_update_btn = self._mk_rail_btn("检查更新", "检查更新、查看下载进度")
        self.rail_update_btn.setAccessibleName("软件更新")
        self.rail_update_btn.clicked.connect(self._open_update_center)
        lay.addWidget(self.rail_update_btn, 0, Qt.AlignHCenter)
        self._update_dot = QLabel(self.rail_update_btn)
        self._update_dot.setObjectName("railDot")
        self._update_dot.setFixedSize(8, 8)
        self._update_dot.setAttribute(Qt.WA_TransparentForMouseEvents)
        self._update_dot.hide()
        self.rail_settings_btn = self._mk_rail_btn("设置", "打开设置")
        self.rail_settings_btn.setAccessibleName("设置")
        self.rail_settings_btn.clicked.connect(self._open_settings_from_button)
        lay.addWidget(self.rail_settings_btn, 0, Qt.AlignHCenter)
        # 设置上的未读红点：有新版本、用户还没看过时亮（同一版本只自动弹一次窗）
        self._settings_dot = QLabel(self.rail_settings_btn)
        self._settings_dot.setObjectName("railDot")
        self._settings_dot.setFixedSize(8, 8)
        self._settings_dot.setAttribute(Qt.WA_TransparentForMouseEvents)
        self._settings_dot.hide()
        # 深浅快捷切换：晨雾 ⇄ 暗夜、静白 ⇄ 静黑；右键弹出全部主题
        self.theme_btn = self._mk_rail_btn("深色", "切换深浅")
        self.theme_btn.setAccessibleName("主题")
        self.theme_btn.clicked.connect(self._toggle_dark_light)
        self.theme_btn.setContextMenuPolicy(Qt.CustomContextMenu)
        self.theme_btn.customContextMenuRequested.connect(lambda _p: self._show_theme_menu())
        lay.addWidget(self.theme_btn, 0, Qt.AlignHCenter)
        cur = self._current_page_key()
        for k, btn in self._rail_page_btns.items():
            btn.setChecked(k == cur)
        self._sync_version_rail_btn()
        self._sync_theme_rail_btn()
        self._refresh_rail_icons()
        self._nav_rail = rail
        return rail

    def _set_rail_compact(self, compact: bool) -> None:
        """导航轨两种形态：标准（图标 + 下方文字）/ 窄（只有图标，悬停出说明）。"""
        rail = getattr(self, "_nav_rail", None)
        if rail is None or getattr(self, "_rail_compact", None) == compact:
            return
        self._rail_compact = compact
        rail.setFixedWidth(self._RAIL_COMPACT_W if compact else self._RAIL_W)
        for btn in getattr(self, "_rail_all_btns", ()):
            self._apply_rail_btn_form(btn)
        if getattr(self, "_settings_dot", None) is not None and self._settings_dot.isVisible():
            self.set_settings_unread(True, getattr(self, "_settings_unread_version", ""))
        self._refresh_update_rail()

    def _apply_rail_btn_form(self, btn) -> None:
        compact = bool(getattr(self, "_rail_compact", False))
        short = btn.property("railShort") or btn.property("railLabel") or ""
        btn.setText("" if compact else short)
        btn.setToolButtonStyle(Qt.ToolButtonIconOnly if compact else Qt.ToolButtonTextUnderIcon)
        btn.setFixedSize(*((48, 44) if compact else (60, 52)))
        btn.setProperty("compact", compact)
        badge = getattr(btn, "_rail_badge", None)
        if badge is not None:
            badge.move(btn.width() - badge.width() - 4, 4)

    def _mk_rail_btn(self, label: str, tip: str, *, popout: bool = False) -> QToolButton:
        """导航轨条目：图标在上、文字在下；选中态底色由 QSS #railBtn 承担。
        popout=True 的是浮窗工具，右上角画一枚「↗」角标（不接鼠标事件）。"""
        b = QToolButton()
        b.setObjectName("railBtn")
        b.setProperty("railLabel", label)
        b.setProperty("railShort", label)
        self._rail_all_btns = getattr(self, "_rail_all_btns", []) + [b]
        b.setToolTip(tip)
        b.setCursor(Qt.PointingHandCursor)
        b.setIconSize(QSize(20, 20))
        b.setFocusPolicy(Qt.TabFocus)  # 鼠标点完不留焦点框，键盘 Tab 仍可达
        b.setAutoRaise(True)
        if popout:
            badge = QLabel(b)
            badge.setObjectName("railBadge")
            badge.setFixedSize(10, 10)
            badge.setAttribute(Qt.WA_TransparentForMouseEvents)
            b._rail_badge = badge
        self._apply_rail_btn_form(b)
        return b

    def _sync_theme_rail_btn(self) -> None:
        """深浅按钮的文字 / 提示跟当前主题：浅色主题显示「深色」，深色主题显示「浅色」。"""
        btn = getattr(self, "theme_btn", None)
        if btn is None:
            return
        dark = not self._tok.get("is_light", False)
        btn.setProperty("railShort", "浅色" if dark else "深色")
        btn.setProperty("railLabel", "浅色" if dark else "深色")
        self._apply_rail_btn_form(btn)
        theme_label = dict(theme.THEMES).get(self._theme, self._theme)
        btn.setToolTip(f"切换界面主题 · 当前：{theme_label}（点一下切深浅，右键选全部主题）")

    def _toggle_dark_light(self) -> None:
        """深浅快捷切换：晨雾 ⇄ 暗夜、静白 ⇄ 静黑；旧 10 套按明暗切到晨雾 / 暗夜。"""
        pair = theme.DARK_LIGHT_PAIR.get(self._theme)
        if pair is None:
            pair = "mist_glass" if not self._tok.get("is_light", False) else "night_glass"
        self._apply_theme(pair)

    def show_materials_page(self) -> None:
        """侧栏 / 托盘 / 快捷入口统一进「素材」一级页。"""
        self._switch_page("material")

    def set_settings_unread(self, unread: bool, version: str = "") -> None:
        """设置入口的红点：有没看过的新版本时亮。"""
        dot = getattr(self, "_settings_dot", None)
        btn = getattr(self, "rail_settings_btn", None)
        if dot is None or btn is None:
            return
        self._settings_unread_version = version if unread else ""
        if unread:
            dot.move(btn.width() - 14, 6)
            dot.show()
            dot.raise_()
            btn.setToolTip(f"打开设置 · 有新版本 v{version}" if version else "打开设置 · 有新版本")
        else:
            dot.hide()
            btn.setToolTip("打开设置")

    def _open_update_center(self) -> None:
        """侧栏「更新」：打开更新窗口（没查过就当场查）。开发版不联网，给一句说明。"""
        upd = getattr(self, "_updater", None)
        if upd is None:
            self._toast("开发版不联网检查更新；安装版会在这里显示新版本")
            return
        upd.open_dialog()

    def _refresh_update_rail(self) -> None:
        """侧栏「更新」的文字与红点跟着更新状态走。"""
        btn = getattr(self, "rail_update_btn", None)
        if btn is None:
            return
        upd = getattr(self, "_updater", None)
        snap = upd.snapshot() if upd is not None else {"phase": "idle"}
        phase, latest = snap.get("phase"), snap.get("latest") or ""
        pct = ""
        st = snap.get("status") or {}
        if st.get("total"):
            pct = f" {int(min(1.0, (st.get('received') or 0) / st['total']) * 100)}%"
        label, tip, dot = {
            "available": (f"新版本 v{latest}", f"有新版本 v{latest}，点击查看并更新", True),
            "downloading": (f"下载中{pct}", "正在下载新版本，点击查看进度", False),
            "ready": ("重启以更新", f"v{latest} 已下载好，点击「立即重启」完成更新", True),
            "applying": ("正在更新…", "正在启动更新程序", False),
            "error": ("更新失败", "更新没有完成，点击查看原因并重试", True),
            "checking": ("正在检查…", "正在查询最新版本", False),
        }.get(phase, ("检查更新", f"当前 v{__version__}，点击检查更新", False))
        btn.setProperty("railLabel", label)
        # 轨上只放得下短字；完整说明（含版本号、进度）在 railLabel 与悬停提示里
        short = {"available": "新版本", "downloading": f"下载{pct.strip() or '中'}", "ready": "重启更新",
                 "applying": "更新中", "error": "更新失败", "checking": "检查中"}.get(phase, "更新")
        btn.setProperty("railShort", short)
        self._apply_rail_btn_form(btn)
        btn.setToolTip(tip)
        mark = getattr(self, "_update_dot", None)
        if mark is not None:
            if dot:
                mark.move(btn.width() - 14, 6)
                mark.show()
                mark.raise_()
            else:
                mark.hide()

    def _refresh_rail_icons(self) -> None:
        """侧栏图标色跟随主题与选中态：选中用强调色，其余用次级灰。"""
        btns = getattr(self, "_rail_page_btns", None)
        if not btns:
            return
        # 方案 D 浮卡玻璃：选中项是实心深蓝胶囊 + 白图标；其余主题沿用淡底 + 强调色图标
        on = "#FFFFFF" if theme.float_glass(self._theme) else self._tok["acc"]
        ink = self._tok["ink3"]
        for key, _label, _tip, name in self._RAIL_PAGES:
            btn = btns.get(key)
            if btn is not None:
                btn.setIcon(_icons.icon(name, on if btn.isChecked() else ink, 20))
        dark = not self._tok.get("is_light", False)
        for attr, name in (("rail_screenshot_btn", "screenshot"), ("rail_imgtext_btn", "imgtext"),
                           ("rail_report_btn", "report"),
                           ("rail_settings_btn", "settings"), ("rail_update_btn", "update"),
                           ("theme_btn", "sun" if dark else "moon")):
            btn = getattr(self, attr, None)
            if btn is not None:
                btn.setIcon(_icons.icon(name, ink, 20))
                badge = getattr(btn, "_rail_badge", None)
                if badge is not None:
                    badge.setPixmap(_icons.icon("popout", self._tok["ink4"], 10, 2.0).pixmap(10, 10))

    def _open_screenshot_from_rail(self) -> None:
        from .screenshot_window import open_screenshot
        open_screenshot(self)

    def _open_materials_from_rail(self) -> None:
        """旧入口名保留：现在直接切到主窗「素材」一级页。"""
        self.show_materials_page()

    def _open_material_window_fallback(self) -> None:
        """素材页占位（MaterialTabWidget 未合入时）里的按钮：打开原素材库窗口。"""
        from ..app import _open_material_window
        _open_material_window(self)

    def _open_imgtext_from_rail(self) -> None:
        """rail「转字」：与托盘菜单同一条路径，保证「重复点击只把已开的窗带到前台」。"""
        from ..app import _open_imgtext_window
        _open_imgtext_window(self)

    def _open_report_from_rail(self) -> None:
        """rail「报告」：打开胶片报告浮层（逻辑全在 stats_entry，盖主窗语义不变）。"""
        from . import stats_entry
        if self._debounce.isActive():
            # 刚敲完词（或刚清空词）就点「报告」：作废在途防抖并记脏，免得报告还在生成时被拽去搜索页
            self._debounce.stop()
            self._search_stale = True
        stats_entry._open_report(self)

    def _version_feature_enabled(self) -> bool:
        """版本功能开关：生产经 app.py 注入 _feature_runtime；测试直造主窗时看 _version_mgr。"""
        runtime = getattr(self, "_feature_runtime", None)
        if runtime is not None:
            return bool(getattr(runtime, "version_enabled", False))
        return getattr(self, "_version_mgr", None) is not None

    def _sync_version_rail_btn(self) -> None:
        """rail「版本」跟随版本功能开关：关掉即隐藏（实现成本最低）；设置里改 flag 后
        经 set_version_manager 回到主窗即反映。当前正停在版本页时回落概览页。"""
        btn = getattr(self, "_rail_page_btns", {}).get("version")
        if btn is None:
            return
        enabled = self._version_feature_enabled()
        btn.setVisible(enabled)
        if not enabled and self._current_page_key() == "version":
            self._switch_page("dashboard")

    # —— 分类型索引进度迷你条（设计 D）——
    def _build_type_rail(self) -> QFrame:
        rail = QFrame()
        rail.setObjectName("typeRail")
        rail.setSizePolicy(QSizePolicy.Maximum, QSizePolicy.Fixed)
        lay = QHBoxLayout(rail)
        lay.setContentsMargins(2, 0, 4, 0)
        lay.setSpacing(10)
        self._type_bars: dict[str, _TypeBar] = {}
        for label, _exts, color in _TYPE_BUCKETS:
            bar = _TypeBar(label, color)
            bar.setVisible(label == "PPT" or self._document_search_enabled)
            lay.addWidget(bar)
            self._type_bars[label] = bar
        rail.hide()
        return rail

    def _read_type_counts(self) -> dict[str, tuple[int, int]] | None:
        """取分类型 (已建, 总数)。文件库走独立只读连接（不抢索引器的写锁）；
        内存库（测试）无并发写者，直接读主连接。失败返 None，状态栏退化即可。"""
        try:
            conn_path = _sqlite_file_path(self._conn)
            if conn_path:
                if self._type_conn is None:
                    self._type_conn = db.connect_readonly(conn_path)
                conn = self._type_conn
            else:
                conn = self._conn
            return db.type_counts(conn)
        except Exception as e:  # noqa: BLE001
            _log.debug("type_counts failed: %s", e)
            return None

    def _update_type_rail(self, *, force: bool = False) -> None:
        """按 _TYPE_BUCKETS 分桶刷新各类型迷你条；节流约 0.6s（避免高频建库 tick 反复查库）。"""
        now = time.monotonic()
        if not force and (now - self._type_rail_last_at) < 0.6:
            self.type_rail.show()
            return
        self._type_rail_last_at = now
        per_ext = self._read_type_counts()
        if per_ext is None:
            return
        for label, exts, _color in self._enabled_type_buckets():
            built = sum(per_ext.get(e.lower(), (0, 0))[0] for e in exts)
            total = sum(per_ext.get(e.lower(), (0, 0))[1] for e in exts)
            self._type_bars[label].update_counts(built, total)
        self.type_rail.show()

    def _close_type_conn(self) -> None:
        if getattr(self, "_type_conn", None) is not None:
            try:
                self._type_conn.close()
            except Exception:  # noqa: BLE001
                pass
            self._type_conn = None

    def _install_shortcuts(self) -> None:
        """键盘补全（#4）：命中页跳转 + 聚焦搜索框。
        刻意用 Ctrl 修饰而非裸 n/N——搜索框默认持焦点，裸字母会被当成输入。"""
        QShortcut(QKeySequence("Ctrl+Down"), self, activated=lambda: self._step_hit(1))
        QShortcut(QKeySequence("Ctrl+Up"), self, activated=lambda: self._step_hit(-1))
        QShortcut(QKeySequence("Ctrl+L"), self, activated=self._focus_search)
        # 和资源管理器一致：选中结果按 Ctrl+C 复制文件本体（可直接粘贴到邮件/聊天），Ctrl+Shift+C 复制路径
        copy_file = QShortcut(QKeySequence.Copy, self.result_list, activated=self._act_copy_clipboard)
        copy_file.setContext(Qt.WidgetWithChildrenShortcut)
        copy_path = QShortcut(QKeySequence("Ctrl+Shift+C"), self.result_list, activated=self._act_copy_path)
        copy_path.setContext(Qt.WidgetWithChildrenShortcut)
        # activated 在下拉选择完成后发出；包括再次选中原值，也要归还键盘焦点。
        for combo in (self.sort_combo, self.sort_secondary, self.match_mode_combo, self.type_filter, self.mode):
            combo.activated.connect(lambda _index: QTimer.singleShot(0, self._restore_search_focus))

    def _restore_search_focus(self) -> None:
        if (not self._closing and self.facet_panel.isHidden()
                and self._current_page_key() in ("search", "dashboard")
                and not self._overlay_active()
                and not self._other_input_has_focus()):
            self.search_box.setFocus(Qt.OtherFocusReason)

    def _overlay_active(self) -> bool:
        """主窗上盖着（或马上要盖上）胶片报告 / 欢迎页这类整窗浮层时为真：
        后台事件不许切页、不许抢它的焦点。报告在后台生成期间也算。"""
        if getattr(self, "_stats_report_loading", False):
            return True
        for name in ("_stats_overlay", "_welcome"):
            ov = getattr(self, name, None)
            if ov is None:
                continue
            try:
                if ov.isVisible() and not getattr(ov, "_closing", False):
                    return True
            except RuntimeError:  # 浮层已被 Qt 回收
                continue
        return False

    def _in_overlay(self, widget) -> bool:
        """widget 是否落在当前可见的整窗浮层里（浮层自己处理按键，主窗不越俎代庖）。"""
        if widget is None or not self._overlay_active():
            return False
        for name in ("_stats_overlay", "_welcome"):
            ov = getattr(self, name, None)
            try:
                if ov is not None and (widget is ov or ov.isAncestorOf(widget)):
                    return True
            except (RuntimeError, TypeError):
                continue
        return False

    def _other_input_has_focus(self, widget=None) -> bool:
        widget = widget if widget is not None else QApplication.focusWidget()
        return widget is not self.search_box and isinstance(
            widget, (QLineEdit, QPlainTextEdit, QTextEdit, QAbstractSpinBox))

    def _focus_search(self) -> None:
        self.focus_search()

    def focus_search(self) -> None:
        """显式唤起搜索框（Ctrl+L / 全局热键）：聚焦 + 全选，空文本时补弹历史下拉。
        同时让变更流水账马上追平一轮：用户此刻最在乎刚存的文件能不能搜到。
        setFocus 产生的 FocusIn 不再自动弹历史（见 eventFilter），这里显式补一次。"""
        self._wake_change_feed()
        ov = getattr(self, "_stats_overlay", None)
        if ov is not None:
            try:
                if ov.isVisible():
                    ov.close()  # 热键 / Ctrl+L = 要搜索：别把光标塞进被浮层盖住的输入框
            except RuntimeError:
                pass
        if self._current_page_key() not in ("search", "dashboard"):
            # 素材 / 健康 / 版本页的页头不放搜索框：先回到能看见搜索框的页再聚焦
            self._switch_page("search" if self.search_box.text().strip() else "dashboard")
        self.search_box.setFocus()
        self.search_box.selectAll()
        self.show_history_popup()

    def _wake_change_feed(self) -> None:
        runtime = getattr(self, "_feature_runtime", None)
        wake = getattr(runtime, "wake_change_feed", None)
        if callable(wake):
            wake()
            self._last_feed_wake_ts = time.monotonic()

    def set_hotkey_status(self, spec: str, ok: bool) -> None:
        """状态栏全局热键标签（#2）：成功显示热键；失败标黄「点此改」。app.py 注册后回调。"""
        if not hasattr(self, "hotkey_label"):
            return
        if ok:
            self.hotkey_label.setText(f"全局热键 {spec}")
            self.hotkey_label.setToolTip("点击修改全局唤起热键")
        else:
            self.hotkey_label.setText(f"⚠ 热键 {spec} 被占用 · 点此改")
            self.hotkey_label.setToolTip("该热键注册失败（可能被占用），点击修改")

    def _build_preview(self) -> QWidget:
        panel = QWidget()
        panel.setObjectName("previewPanel")
        self._preview_panel = panel
        lay = QVBoxLayout(panel)
        lay.setContentsMargins(12, 10, 12, 12)
        lay.setSpacing(8)

        # 顶栏：完整路径（可复制）+ 文件元信息（大小 · 页数 · 修改时间）
        head = QWidget()
        head.setObjectName("previewHeadBar")
        hv = QVBoxLayout(head)
        hv.setContentsMargins(4, 2, 2, 2)
        hv.setSpacing(4)
        pr = QHBoxLayout()
        pr.setSpacing(8)
        self.path_label = QLabel("← 选中左侧结果查看预览")
        self.path_label.setObjectName("pathLabel")
        self.path_label.setTextFormat(Qt.PlainText)  # 文件名里的 & < > 原样显示
        self.path_label.setTextInteractionFlags(Qt.TextSelectableByMouse)
        self.path_label.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        pr.addWidget(self.path_label, 1)
        self.copy_text_btn = QPushButton(" 复制本页文字")
        self.copy_text_btn.setObjectName("headerBtn")
        self.copy_text_btn.setToolTip("仅复制当前页的纯文本（取自已索引内容，无需打开 PowerPoint）；整张幻灯片请用底部「复制本页」")
        self.copy_text_btn.clicked.connect(self._act_copy_page_text)
        self.copy_text_btn.hide()
        self.copy_path_btn = QPushButton(" 复制路径")
        self.copy_path_btn.setObjectName("headerBtn")
        self.copy_path_btn.clicked.connect(self._act_copy_path)
        self.copy_path_btn.hide()
        # 头部动作收敛为一行：两枚文字链；详情/大纲/版本入口已并入下方 Tab 条
        pr.addWidget(self.copy_text_btn, 0)
        pr.addWidget(self.copy_path_btn, 0)
        hv.addLayout(pr)
        # 元信息（大小 · 页数 · 修改时间 · 所在文件夹）紧跟文件名，Tab 之上
        self.meta_label = QLabel("")
        self.meta_label.setObjectName("metaLabel")
        self.meta_label.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        hv.addWidget(self.meta_label)
        lay.addWidget(head)

        # Tab1「预览」内容体：metaLabel + 原图画布 + 命中页分段缩略图 + 命中导航 + 操作行
        body = QWidget()
        bl = QVBoxLayout(body)
        bl.setContentsMargins(0, 0, 0, 0)
        bl.setSpacing(10)

        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setFrameShape(QFrame.NoFrame)
        self.image_label = QLabel(
            f'<div style="font-size:15px;font-weight:600;color:{self._tok["ink2"]}">选择一个搜索结果</div>'
            f'<div style="color:{self._tok["ink4"]};font-size:12px;margin-top:8px">这里会显示命中页的 PowerPoint 原图</div>')
        self.image_label.setObjectName("previewImage")
        self.image_label.setAlignment(Qt.AlignCenter)
        self.scroll.setWidget(self.image_label)
        # 预览区的点击/双击/滚轮都有含义（缩放、翻页），整块不参与按住拖窗
        self.scroll.setProperty(window_drag.NO_DRAG_PROP, True)
        # 预览区滚轮 = 按原始页序翻页（看前几页判断是不是要找的 PPT）
        self.scroll.viewport().installEventFilter(self)
        self.image_label.installEventFilter(self)
        bl.addWidget(self.scroll, 1)

        self.preview_error_actions = QWidget()
        error_actions = QHBoxLayout(self.preview_error_actions)
        error_actions.setContentsMargins(0, 0, 0, 0)
        error_actions.addStretch()
        self.preview_retry_btn = QPushButton("重试")
        self.preview_retry_btn.clicked.connect(self._retry_preview)
        error_actions.addWidget(self.preview_retry_btn)
        self.preview_powerpoint_btn = QPushButton("检测 PowerPoint")
        self.preview_powerpoint_btn.clicked.connect(lambda: self.open_settings_page("PowerPoint"))
        error_actions.addWidget(self.preview_powerpoint_btn)
        self.preview_error_open_btn = QPushButton("打开文件")
        self.preview_error_open_btn.setToolTip("用默认程序打开整份文件")
        self.preview_error_open_btn.clicked.connect(self._act_open)
        error_actions.addWidget(self.preview_error_open_btn)
        error_actions.addStretch()
        bl.addWidget(self.preview_error_actions)
        self.preview_error_actions.hide()
        # 原图出不来时，用已索引的本页文字兜底，至少能判断是不是要找的那页
        self.preview_error_text = QLabel("")
        self.preview_error_text.setObjectName("dashSub")
        self.preview_error_text.setWordWrap(True)
        self.preview_error_text.setTextInteractionFlags(Qt.TextSelectableByMouse)
        self.preview_error_text.setMaximumHeight(150)
        self.preview_error_text.setAlignment(Qt.AlignLeft | Qt.AlignTop)
        bl.addWidget(self.preview_error_text)
        self.preview_error_text.hide()
        self._preview_error_text_token = 0

        # 命中页缩略图条
        self.thumb_row = QHBoxLayout()
        self.thumb_row.setSpacing(7)
        self.thumb_row.setAlignment(Qt.AlignCenter)
        thumb_wrap = QWidget()
        thumb_wrap.setLayout(self.thumb_row)
        bl.addWidget(thumb_wrap)

        nav = QHBoxLayout()
        self.prev_btn = QPushButton(" 上一命中页")
        self.prev_btn.setObjectName("navBtn")
        self.prev_btn.setToolTip("上一处命中页　(Ctrl+↑)")
        self.prev_btn.clicked.connect(lambda: self._step_hit(-1))
        self.page_label = QLabel("—")
        self.page_label.setObjectName("pageLabel")
        self.page_label.setAlignment(Qt.AlignCenter)
        self.next_btn = QPushButton(" 下一命中页")
        self.next_btn.setObjectName("navBtn")
        self.next_btn.setLayoutDirection(Qt.RightToLeft)  # 箭头在文字右侧
        self.next_btn.setToolTip("下一处命中页　(Ctrl+↓)")
        self.next_btn.clicked.connect(lambda: self._step_hit(1))
        nav.addWidget(self.prev_btn)
        nav.addWidget(self.page_label, 1)
        nav.addWidget(self.next_btn)
        bl.addLayout(nav)

        ops = QHBoxLayout()
        self.goto_btn = QPushButton(" 打开并跳到此页")
        self.goto_btn.setObjectName("primary")
        self.goto_btn.clicked.connect(self._act_goto)
        self.open_btn = QPushButton("")
        self.open_btn.setAccessibleName("打开文件")
        self.open_btn.setToolTip("打开文件（用默认程序打开整份文件）")
        self.open_btn.clicked.connect(self._act_open)
        # 方案 D 操作行：主「打开并跳到此页」/ 次「插入到当前 PPT」/ 图标「复制本页」「打开文件」/ 更多
        self.copy_slide_btn = QPushButton("")
        self.copy_slide_btn.setAccessibleName("复制本页")
        self.copy_slide_btn.setToolTip("复制本页：复制整张幻灯片，保留图形与版式。需先在 PowerPoint 中打开目标文稿，复制后在其左侧缩略图栏按 Ctrl+V 粘贴")
        self.copy_slide_btn.clicked.connect(self._act_copy_slide)
        self.insert_slide_btn = QPushButton("插入到当前 PPT")
        self.insert_slide_btn.setToolTip("需先在 PowerPoint 中打开目标文稿；将当前预览页直接插到所选文稿末尾，不自动保存")
        self.insert_slide_btn.clicked.connect(self._act_insert_slide)
        self.more_btn = QPushButton("更多")
        more = QMenu(self.more_btn)
        more.setToolTipsVisible(True)
        self.folder_btn = QAction("打开文件夹", more)
        self.folder_btn.triggered.connect(self._act_folder)
        self.clip_btn = QAction("复制文件", more)
        self.clip_btn.setToolTip("复制整个文件到剪贴板，可直接粘贴到邮件 / 聊天 / 资源管理器")
        self.clip_btn.triggered.connect(self._act_copy_clipboard)
        more.addAction(self.folder_btn)
        more.addAction(self.clip_btn)
        self.more_btn.setMenu(more)
        for b in (self.goto_btn, self.insert_slide_btn, self.copy_slide_btn, self.open_btn, self.more_btn):
            b.setMinimumHeight(34)       # 下限 34；大字号时随字体长高
            # 窄窗口时允许按钮收窄，避免操作行把整窗最小宽度顶到 1400+；图标按钮 38 宽。
            b.setMinimumWidth(38 if b in (self.copy_slide_btn, self.open_btn) else 64)
            b.setIconSize(QSize(16, 16))
            b.setCursor(Qt.PointingHandCursor)
            ops.addWidget(b)
        bl.addLayout(ops)
        # 预览卡 = 头部 + 四 Tab（预览/大纲/版本/详情）；详情数据管线沿用 _update_detail
        self.detail_panel = DetailPanel(self._tok)
        self.detail_panel.set_preview_widget(body)
        self.detail_panel.tabs.currentChanged.connect(self._on_detail_tab_changed)
        # 红点挂在 Tab 条上：选中文件有历史版本时指向「版本」Tab
        self._detail_dot = QLabel("●", self.detail_panel.tabs.tabBar())
        self._detail_dot.setObjectName("navDot")
        self._detail_dot.setAttribute(Qt.WA_TransparentForMouseEvents)
        self._detail_dot.hide()
        lay.addWidget(self.detail_panel, 1)
        self._set_ops_enabled(False)
        return panel

    # ---------- 玻璃标题栏（无边框窗口自绘） ----------
    def _mk_title_icon_btn(self, tip: str, checkable: bool = False) -> QPushButton:
        """合一工具栏的 32px 方形图标按钮：图标色由 _apply_theme 统一刷新。"""
        b = QPushButton()
        b.setObjectName("iconBtn")
        b.setFixedSize(32, 32)
        b.setIconSize(QSize(16, 16))
        b.setCursor(Qt.PointingHandCursor)
        b.setToolTip(tip)
        b.setCheckable(checkable)
        return b

    def _build_glass_title(self) -> QWidget:
        tb = QWidget()
        tb.setObjectName("glassTitle")
        tb.setFixedHeight(self._title_h)
        lay = QHBoxLayout(tb)
        lay.setContentsMargins(20, 0, 0, 0)
        lay.setSpacing(10)
        self.gt_theme = QLabel(dict(theme.THEMES).get(self._theme, self._theme), tb)
        self.gt_theme.setObjectName("gtTheme")
        self.gt_theme.hide()  # 当前主题名已在侧栏「主题」按钮的提示里
        # 非搜索类页面的页头：本页标题 + 一行说明（切页时与搜索胶囊互换，不残留搜索词）
        head = QWidget()
        head.setObjectName("pageHead")
        hl = QHBoxLayout(head)
        hl.setContentsMargins(4, 0, 0, 0)
        hl.setSpacing(12)
        self._page_head_title = QLabel("")
        self._page_head_title.setObjectName("pageHeadTitle")
        self._page_head_sub = QLabel("")
        self._page_head_sub.setObjectName("pageHeadSub")
        self._page_head_sub.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        hl.addWidget(self._page_head_title)
        hl.addWidget(self._page_head_sub, 1)
        head.hide()
        self._page_head = head
        lay.addWidget(head, 1)

        # —— 搜索框是顶栏的主角 ——
        self.search_box = QLineEdit()
        self.search_box.setObjectName("searchBox")
        self.search_box.setPlaceholderText("搜索 PPT 内容 / 文件名…")
        self.search_box.setToolTip(
            '多词完整短语优先；空格 = 同时含；"引号" = 只搜短语'
        )
        self.search_box.setFixedHeight(_SEARCH_BOX_METRICS[0])  # 见 _sync_search_bar_metrics
        self.search_box.setMaximumWidth(760)
        self._search_icon_act = self.search_box.addAction(_icon_search(), QLineEdit.LeadingPosition)
        self._clear_act = self.search_box.addAction(_icon_clear(), QLineEdit.TrailingPosition)
        self._clear_act.setVisible(False)
        self._clear_act.setToolTip("清空")
        self._clear_act.triggered.connect(self._clear_search_now)
        self.search_box.textChanged.connect(lambda: self._debounce.start())
        self.search_box.textChanged.connect(lambda t: self._clear_act.setVisible(bool(t)))
        self.search_box.textChanged.connect(self._note_user_query_input)
        self.search_box.installEventFilter(self)
        self._history_model = QStringListModel(self)
        self._completer = QCompleter(self._history_model, self)
        self._completer.setCompletionMode(QCompleter.UnfilteredPopupCompletion)
        self._completer.setCaseSensitivity(Qt.CaseInsensitive)
        self._completer.activated.connect(self._accept_history_completion)
        # B4：completer 只在显式唤起历史时瞬时挂载（show_history_popup），关闭即卸。
        # 常驻挂载会让 QLineEdit 每次 textEdited 都自动弹历史，抢走 Enter/Esc/方向键。
        # 打字卸载推迟到事件循环空闲：textEdited 信号内同步 setCompleter(None) 会重入崩溃
        self._history_detach_inflight = False
        self._history_detach_scheduled = False
        self.search_box.textEdited.connect(self._on_history_text_edited)
        self._history_popup_filter = _PopupHideFilter(self._schedule_history_detach)
        self._completer.popup().installEventFilter(self._history_popup_filter)
        self._completer.popup().setObjectName("historyPopup")
        lay.addWidget(self.search_box, 1)

        self.type_filter = QComboBox()
        self.type_filter.setObjectName("typeFilter")
        self.type_filter.setToolTip(
            "搜索范围（默认 PPT）。\n"
            "PPT / Word / PDF：搜文件名，也搜里面的内容。\n"
            f"{ALL_FILES_SCOPE_LABEL}：全盘任意文件，只按文件名找。"
        )
        self._rebuild_type_filter()
        self.type_filter.currentIndexChanged.connect(self._on_scope_changed)
        self.type_filter.setFixedHeight(_SEARCH_CTRL_METRICS[0])
        self.type_filter.setMinimumWidth(96)
        lay.addWidget(self.type_filter)
        self.mode = QComboBox()
        self._rebuild_mode_filter()
        self.mode.setFixedHeight(_SEARCH_CTRL_METRICS[0])
        self.mode.setMinimumWidth(110)
        self.mode.currentIndexChanged.connect(self._do_search)
        lay.addWidget(self.mode)
        self.search_btn = QPushButton("搜索")
        self.search_btn.setObjectName("primary")
        self.search_btn.setCursor(Qt.PointingHandCursor)
        self.search_btn.setToolTip("立即搜索（输入时也会自动搜索）")
        self.search_btn.setFixedHeight(_SEARCH_CTRL_METRICS[0])
        self.search_btn.setMinimumWidth(78)
        self.search_btn.clicked.connect(self._do_search)
        lay.addWidget(self.search_btn)
        self._sync_mode_for_scope()
        self._sync_search_bar_metrics()  # 大字号下不让搜索行把字切掉半截
        self._search_title_widgets = (self.search_box, self.type_filter, self.mode, self.search_btn)
        lay.addStretch(0)
        lay.addSpacing(12)
        # 下载中 / 已就绪才出现的更新提示（「有新版本」改由一次性弹窗 + 设置红点提醒）
        self.update_chip = QPushButton("")
        self.update_chip.setObjectName("updateChip")
        self.update_chip.setCursor(Qt.PointingHandCursor)
        self.update_chip.hide()
        lay.addWidget(self.update_chip)

        # —— 右上角窗口按钮：矢量图标，整列贴顶 ——
        win_box = QWidget()
        win_box.setObjectName("winBox")
        wl = QHBoxLayout(win_box)
        wl.setContentsMargins(0, 0, 0, 0)
        wl.setSpacing(0)
        self._win_btns: dict[str, QPushButton] = {}
        for icon_name, slot, oid, tip in (("minimize", self.showMinimized, "winMin", "最小化"),
                                          ("maximize", self._win_toggle_max, "winMax", "最大化 / 还原"),
                                          ("close", self.close, "winClose", "关闭")):
            btn = QPushButton()
            btn.setObjectName(oid)
            btn.setFixedSize(46, 36)
            btn.setIconSize(QSize(14, 14))
            btn.setFocusPolicy(Qt.NoFocus)
            btn.setCursor(Qt.PointingHandCursor)
            btn.setToolTip(tip)
            btn.clicked.connect(slot)
            wl.addWidget(btn)
            self._win_btns[oid] = btn
        lay.addWidget(win_box, 0, Qt.AlignVCenter)
        return tb

    def _refresh_window_buttons(self) -> None:
        btns = getattr(self, "_win_btns", None)
        if not btns:
            return
        ink = self._tok["ink3"]
        btns["winMin"].setIcon(_icons.icon("minimize", ink, 14, 1.5))
        btns["winMax"].setIcon(_icons.icon("restore" if self.isMaximized() else "maximize", ink, 14, 1.5))
        btns["winClose"].setIcon(_icons.icon("close", ink, 14, 1.5))

    def _win_toggle_max(self) -> None:
        self.showNormal() if self.isMaximized() else self.showMaximized()

    def _enable_native_frame(self) -> None:
        """无边框窗口找回系统能力：可拖拽缩放 / 最大化 / 最小化 / Win11 圆角。"""
        if not _WIN:
            return
        try:
            hwnd = int(self.winId())
            GWL_STYLE = -16
            WS_THICKFRAME = 0x00040000
            WS_MAXIMIZEBOX = 0x00010000
            WS_MINIMIZEBOX = 0x00020000
            u = ctypes.windll.user32
            style = u.GetWindowLongW(hwnd, GWL_STYLE)
            u.SetWindowLongW(hwnd, GWL_STYLE,
                             style | WS_THICKFRAME | WS_MAXIMIZEBOX | WS_MINIMIZEBOX)
            # DWMWA_WINDOW_CORNER_PREFERENCE=33, value 2=ROUND（Win11；旧系统静默失败）
            ctypes.windll.dwmapi.DwmSetWindowAttribute(
                hwnd, 33, ctypes.byref(ctypes.c_int(2)), 4)
        except Exception:  # noqa: BLE001
            pass

    def nativeEvent(self, et, message):  # noqa: N802
        """WM_NCHITTEST：空白处回 HTCAPTION（按住拖动、双击最大化、贴边 Snap），四边与角回缩放码。

        判定逻辑在 window_drag：坐标取自消息本身而不是 QCursor.pos，空白 = 光标下不是交互控件。
        """
        if _WIN and et in ("windows_generic_MSG", b"windows_generic_MSG"):
            hit = window_drag.native_hit_test(self, message)
            if hit is not None:
                return hit
        return super().nativeEvent(et, message)

    # ---------- 主区页面切换（导航轨 + _show_* 统一入口） ----------
    def _switch_page(self, key: str) -> None:
        """顶层页切换唯一入口：rail 点击与内部 _show_* 都经此，保证 checked 态一致。
        版本/健康页首次切入时懒加载构造；版本功能未开时版本页不可进。"""
        stack = getattr(self, "_page_stack", None)
        page = getattr(self, "_pages", {}).get(key)
        if stack is None or page is None:
            return
        if key == "version" and not self._ensure_version_page():
            self._toast("版本管理未启用，可在设置中开启")
            return
        if key == "health":
            self._ensure_health_page()
        if key == "material":
            self._ensure_material_page()
        stack.setCurrentWidget(page)
        self._sync_title_for_page(key)
        for k, btn in getattr(self, "_rail_page_btns", {}).items():
            btn.setChecked(k == key)
        self._refresh_rail_icons()
        # 搜索语法解释行只属于搜索页：切到概览/版本/健康页时收起，回来再按当前词重建
        hint = getattr(self, "query_hint", None)
        if hint is not None:
            if key == "search":
                self._update_query_hint(self.search_box.text().strip())
            else:
                hint.hide()
        if key == "search" and getattr(self, "_search_stale", False) and not getattr(self, "_closing", False):
            # 离开期间攒下的后台变更或被作废的清空防抖：回到搜索页这一刻补一次
            self._search_stale = False
            self._run_passive_search()
        if (
            key == "dashboard"
            and getattr(self, "_dashboard_stale", False)
            and not getattr(self, "_tray_standby", False)
            and not getattr(self, "_closing", False)
        ):
            self._dashboard_stale = False
            self._show_recent(dashboard_force_refresh=True, recent_force_refresh=True)
        if key == "health":
            win = self._health_page_win
            if win is not None:
                # 进入健康页：库没变就沿用上次体检，不再每次闪「正在体检…」、锁按钮；
                # 变了在后台静默重扫。「重新体检」按钮仍是立即重扫。
                win.refresh_if_stale()
            self._refresh_health_diagnostics()
        if key == "material":
            tab = self._material_tab
            if tab is not None and hasattr(tab, "refresh_library"):
                try:
                    tab.refresh_library()
                except Exception:  # noqa: BLE001 —— 素材页刷新失败只记日志，不挡切页
                    _log.exception("material tab refresh failed")

    # —— 页头：搜索 / 概览页是搜索胶囊（概览 = 搜索首页），其余页换成本页标题 ——
    _PAGE_HEADS = {
        "material": ("素材库", "团队素材只读 · 我的收藏可改名、移出、导出"),
        "health": ("健康", "库体检与运行诊断 · 全部离线检查，不联网"),
        "version": ("版本", "每次保存自动留一版 · 恢复前先给当前版留底"),
    }

    def _sync_title_for_page(self, key: str) -> None:
        head = getattr(self, "_page_head", None)
        if head is None:
            return
        searchy = key in ("search", "dashboard") or key not in self._PAGE_HEADS
        for w in getattr(self, "_search_title_widgets", ()):
            w.setVisible(searchy)
        head.setVisible(not searchy)
        if not searchy:
            title, sub = self._PAGE_HEADS[key]
            if key == "material" and self._material_status:
                sub = self._material_status
            self._page_head_title.setText(title)
            self._page_head_sub.setText(sub)

    def _ensure_material_page(self) -> None:
        """首次进入素材页：能导入 MaterialTabWidget 就挂上，否则放一个说明 + 打开素材库窗口的占位。"""
        lay = getattr(self, "_material_page_lay", None)
        if lay is None or lay.count():
            return
        tab = None
        try:
            from .material_tab import MaterialTabWidget
        except ImportError:
            MaterialTabWidget = None
        if MaterialTabWidget is not None:
            try:
                tab = MaterialTabWidget(self._pages["material"],
                                        theme_tokens=theme.contract_tokens(self._theme))
            except Exception:  # noqa: BLE001 —— 素材页构造失败退回占位，主窗照常
                _log.exception("MaterialTabWidget init failed")
                tab = None
        if tab is not None:
            sig = getattr(tab, "toastRequested", None)
            if sig is not None:
                sig.connect(lambda msg, _level="info": self._toast(msg))
            sig = getattr(tab, "statusTextChanged", None)
            if sig is not None:
                sig.connect(self._on_material_status)
            compact = getattr(tab, "set_header_compact", None)
            if callable(compact):
                compact(True)   # 标题与状态由主窗页头显示，控件只留右侧操作按钮
            self._material_tab = tab
            lay.addWidget(tab, 1)
            return
        lay.addWidget(self._build_material_placeholder(), 1)

    def _on_material_status(self, text: str) -> None:
        self._material_status = text or ""
        if self._current_page_key() == "material":
            self._sync_title_for_page("material")

    def _build_material_placeholder(self) -> QWidget:
        box = QWidget()
        box.setObjectName("pageIsland")
        box.setAttribute(Qt.WA_StyledBackground, True)
        v = QVBoxLayout(box)
        v.setContentsMargins(40, 40, 40, 40)
        v.setSpacing(10)
        v.addStretch(1)
        title = QLabel("团队素材库")
        title.setObjectName("emptyTitle")
        title.setAlignment(Qt.AlignCenter)
        tip = QLabel("内置精选可离线浏览，分类、搜索、一键插入到当前 PPT。\n"
                     "这一版先在素材库窗口里使用：")
        tip.setObjectName("emptyTip")
        tip.setAlignment(Qt.AlignCenter)
        btn = QPushButton("打开素材库")
        btn.setObjectName("primary")
        btn.setCursor(Qt.PointingHandCursor)
        btn.clicked.connect(self._open_material_window_fallback)
        self._material_open_btn = btn
        v.addWidget(title)
        v.addWidget(tip)
        row = QHBoxLayout()
        row.addStretch(1)
        row.addWidget(btn)
        row.addStretch(1)
        v.addLayout(row)
        v.addStretch(2)
        return box

    def _current_page_key(self) -> str:
        stack = getattr(self, "_page_stack", None)
        if stack is None:
            return ""
        cur = stack.currentWidget()
        for key, page in getattr(self, "_pages", {}).items():
            if page is cur:
                return key
        return ""

    def _prompt_version_storage(self) -> None:
        from ..config import (get_vault_storage_confirmed, get_vault_storage_prompted,
                              set_vault_storage_prompted)
        from .vault_storage_dialog import VaultStorageDialog, supports_storage
        manager = getattr(self, '_version_mgr', None)
        if (getattr(self, '_version_storage_prompted', False) or get_vault_storage_prompted()
                or get_vault_storage_confirmed() or not supports_storage(manager)):
            return
        self._version_storage_prompted = True
        # v2.0.3：只问一次。原来点「暂不调整」不留记录，每次重启后第一次点「版本」都会再弹，
        # 而且要等扫完整个版本库才放人——用户感受是「点版本经常先卡半天」。之后改位置去设置 → 版本库。
        set_vault_storage_prompted()
        # Cancelling the setup must never hide the user's existing history.
        VaultStorageDialog(manager, self).exec()

    def _ensure_version_page(self) -> bool:
        """版本页懒加载：首次进入才构造嵌入的 VersionWindow（parent=主窗，随主窗关闭）。"""
        if self._version_page_win is not None:
            return True
        mgr = getattr(self, "_version_mgr", None)
        if mgr is None:
            return False
        from .version_window import VersionWindow
        win = VersionWindow(mgr, self, embedded=True)
        self._version_page_lay.addWidget(win)
        self._version_page_win = win
        # 先把版本页显示出来，再（只问一次地）询问版本库位置，别让弹窗挡在页面前面
        QTimer.singleShot(0, self._prompt_version_storage)
        return True

    def _ensure_health_page(self):
        """健康页懒加载：首次进入才构造嵌入的 HealthWindow（构造即 refresh 的语义保留）。"""
        if self._health_page_win is not None:
            return self._health_page_win
        from .. import health
        from .health_window import HealthWindow

        db_path = self._health_db_path()

        def _scan():
            conn = db.connect_readonly(db_path)
            try:
                return health.scan_health(conn)
            finally:
                conn.close()

        def _fingerprint():
            # 体检报告只取决于 files 表：条数、最大行号、各列合计任何一项变了都会重扫。
            # 一条聚合查询走 C 层，几千份 PPT 不到几毫秒，远比整份体检便宜。
            conn = db.connect(db_path)
            try:
                return tuple(conn.execute(
                    "SELECT count(*), coalesce(max(id), 0), total(mtime), total(size),"
                    " total(indexed_at), total(page_count), sum(coalesce(status, 'ok') != 'ok')"
                    " FROM files").fetchone())
            finally:
                conn.close()

        win = HealthWindow(
            self._tok, _scan, self._recycle_health_paths_and_sync_index, self,
            embedded=True, fingerprint_fn=_fingerprint,
        )
        self._health_page_lay.addWidget(win)
        self._health_page_win = win
        self._refresh_health_diagnostics()
        return win

    def _refresh_health_diagnostics(self, *, fetch: bool = True) -> None:
        """健康页底部 4 盏离线诊断灯：只读已有状态，不联网、不启动 PowerPoint。

        索引统计要扫整张 files 表，以前每次切进健康页都在界面线程同步算（大库几十毫秒）。
        现在先用上次的数字立即画灯，统计放后台重算，数字真变了才再画一遍。"""
        win = getattr(self, "_health_page_win", None)
        if win is None or not hasattr(win, "set_diagnostics"):
            return
        if fetch:
            self._start_health_index_stats()
        items = []
        st = getattr(self, "_health_index_stats", None)
        if st is None:
            items.append(("索引", "idle", "正在统计索引…", "", None))
        elif st == "error":
            items.append(("索引", "warn", "暂时读不到索引统计", "重新扫描", self._request_full_rescan))
        else:
            items.append(("索引", "ok", f"{st[0]:,} 份 PPT · {st[1]:,} 页", "", None))
        if self._version_feature_enabled():
            items.append(("版本库", "ok", "版本留存已开启", "", None))
        else:
            items.append(("版本库", "idle", "版本留存未开启", "去开启",
                          lambda: self.open_settings_page("功能")))
        items.append(("PowerPoint", "idle", "预览与插入依赖本机 PowerPoint", "检测",
                      lambda: self.open_settings_page("PowerPoint")))
        upd = getattr(self, "_updater", None)
        snap = upd.snapshot() if upd is not None else None
        if snap is None:
            items.append(("内源更新", "idle", "开发版不联网检查", "", None))
        else:
            phase = snap.get("phase")
            if phase in ("available", "ready"):
                items.append(("内源更新", "warn", f"有新版本 v{snap.get('latest') or ''}", "查看",
                              self._open_update_center))
            elif phase == "error":
                items.append(("内源更新", "warn", "上次检查没有成功", "重试", self._open_update_center))
            else:
                items.append(("内源更新", "ok", "当前已是最新", "检查", self._open_update_center))
        win.set_diagnostics(items, copy_fn=lambda: self.open_settings_page("健康诊断"))

    def _start_health_index_stats(self) -> None:
        if getattr(self, "_health_stats_inflight", False) or getattr(self, "_closing", False):
            return
        db_path = self._health_db_path()

        def run():
            try:
                # 只读连接：不发 journal_mode 等写 PRAGMA，也不排写锁（写锁竞争时普通连接可等 8 秒）
                try:
                    conn = db.connect_readonly(db_path)
                except Exception:  # noqa: BLE001 只读打不开（内存库等）就退回普通连接
                    conn = db.connect(db_path)
                try:
                    st = db.stats(conn, exts=PPT_EXTS)
                finally:
                    conn.close()
                return (int(st["file_count"]), int(st["page_count"]))
            except Exception:  # noqa: BLE001
                _log.warning("health index stats failed", exc_info=True)
                return "error"

        self._health_stats_inflight = True
        task = BackgroundTask(run, "health-index-stats")
        self._bg_tasks.append(task)
        task.done.connect(self._on_health_index_stats)
        task.finished.connect(lambda task=task: self._finish_health_index_stats(task))
        task.start()

    def _finish_health_index_stats(self, task) -> None:
        self._health_stats_inflight = False
        if task in self._bg_tasks:
            self._bg_tasks.remove(task)

    def _on_health_index_stats(self, stats: object) -> None:
        if getattr(self, "_closing", False):
            return
        if stats == getattr(self, "_health_index_stats", None):
            return
        self._health_index_stats = stats
        self._refresh_health_diagnostics(fetch=False)

    def _on_rail_page_clicked(self, key: str) -> None:
        """导航轨点页：这是用户显式选页，选了哪页就稳稳停在哪页。

        - 还没到点的输入防抖作废（否则 280ms 后 _do_search 会把人拽回搜索页），只记脏；
        - 离开搜索页时把键盘焦点从搜索框移到目标页：导航按钮是 TabFocus，不移的话
          焦点黏在框里，方向键 / 回车仍会被当成「进结果列表」而切回搜索页。
        """
        if key != "search" and self._debounce.isActive():
            self._debounce.stop()
            self._search_stale = True
        self._switch_page(key)
        if key != "search" and self._current_page_key() == key:
            self._move_focus_to_page(key)

    def _move_focus_to_page(self, key: str) -> None:
        page = getattr(self, "_pages", {}).get(key)
        if page is None or self._overlay_active():
            return
        focus = QApplication.focusWidget()
        if focus is not None and focus is not self.search_box and page.isAncestorOf(focus):
            return  # 焦点已经在目标页里（例如素材页自己的输入框），不动
        if page.focusPolicy() == Qt.NoFocus:
            page.setFocusPolicy(Qt.ClickFocus)
        page.setFocus(Qt.OtherFocusReason)

    def _on_debounce_timeout(self) -> None:
        """输入防抖到点：只有搜索框还摆在用户眼前（搜索 / 概览页、无浮层）才切去搜索。"""
        if self._closing:
            return
        if self._current_page_key() in ("search", "dashboard") and not self._overlay_active():
            self._do_search()
            return
        if self.search_box.text().strip():
            self._search_stale = True
        else:
            self._run_passive_search()  # 清空搜索词不切页，照常回到「最近修改」

    def _refresh_search_passive(self) -> None:
        """后台被动重搜（文件变动 / 索引完成 / 回收站同步 / 设置切换 / 排序补跑）。

        只在用户正看着搜索页时就地刷新；人在概览、素材、健康、版本页时绝不切页，
        只记脏，等用户自己回到搜索页再补一次。浮层盖在搜索页上时就地刷新但不碰焦点。
        """
        if self._closing:
            return
        if getattr(self, "_tray_standby", False):
            # 托盘待机没人在看：不重搜（否则会把刚瘦身放掉的名称索引映射重新打开），唤起时补一次
            self._search_stale = True
            return
        if self._current_page_key() != "search" or self._overlay_active():
            # 浮层盖着搜索页时也不重建列表 / 预览：演示中不在浮层背后闪，关浮层再补
            self._search_stale = True
            return
        self._run_passive_search()

    def _run_passive_search(self) -> None:
        """以后台口径跑一次 _do_search（不切页、不抢焦点）；保持 _do_search 无参可调。"""
        self._passive_search = True
        try:
            self._do_search()
        finally:
            self._passive_search = False

    def _on_overlay_closed(self) -> None:
        """整窗浮层关掉后：停在搜索页且攒了后台变更，就静默补刷一次。"""
        if self._closing or self._overlay_active():
            return
        if getattr(self, "_search_stale", False) and self._current_page_key() == "search":
            self._search_stale = False
            self._run_passive_search()

    # ---------- 列表 / 仪表盘首屏切换 ----------
    def _show_dashboard(self, *, force_refresh: bool = False) -> None:
        """切到仪表盘页（空搜索时的默认视图）。不动 result_list 本身。"""
        if getattr(self, "dashboard", None) is not None:
            self._switch_page("dashboard")
            self.dashboard.schedule_refresh(force=force_refresh)

    def _show_list(self) -> None:
        """切到结果列表页（有搜索词 / 有结果时）。"""
        self._switch_page("search")

    def _set_ops_enabled(self, on: bool) -> None:
        on = on and self._active_heavy_op is None and self._search_pending_req is None
        for w in (self.open_btn, self.folder_btn, self.clip_btn, self.more_btn,
                  self.copy_path_btn, self.copy_text_btn,
                  self.prev_btn, self.next_btn):
            w.setEnabled(on)
        has_text = self._cur is not None and not self._cur.is_dir and self._cur.status != "filename_only" and self._cur.file_id > 0
        self.copy_text_btn.setEnabled(on and has_text)
        self.copy_text_btn.setToolTip(
            "仅复制当前页的纯文本（无需打开 PowerPoint）；整张幻灯片请用底部「复制本页」"
            if has_text else "当前结果仅登记文件名，没有可复制的正文；请打开文件查看内容。")
        can_goto = on and self._cur is not None and (self._cur.ext or "").lower() in PPT_EXTS
        is_ppt = self._cur is not None and not self._cur.is_dir and (self._cur.ext or "").lower() in PPT_EXTS
        for button in (self.copy_slide_btn, self.insert_slide_btn):
            button.setVisible(is_ppt)
            button.setEnabled(on and is_ppt)
        # 非 PPT（不能跳页、不能插入）时「打开文件」就是主操作，带上文字；PPT 时收成图标按钮
        if self._active_heavy_op is None:
            self.open_btn.setText("" if (is_ppt or self._cur is None) else " 打开文件")
        self.goto_btn.setEnabled(can_goto)
        self.goto_btn.setToolTip(
            "用 PowerPoint 打开并跳到当前页"
            if can_goto else "此文件类型不支持自动跳页；可使用“打开文件”"
        )
        for b in getattr(self, "_thumb_btns", []):
            b.setEnabled(on)
        panel = getattr(self, "detail_panel", None)
        set_detail_actions = getattr(panel, "set_file_actions_enabled", None)
        if callable(set_detail_actions):
            set_detail_actions(on)

    def _set_result_refine_enabled(self, enabled: bool) -> None:
        for w in (
            self.sort_combo,
            self.sort_secondary,
            self.match_mode_combo,
            self.case_sensitive_btn,
            self.facet_bar,
            self.facet_panel,
        ):
            w.setEnabled(enabled)

    def _clear_stale_result_context(self) -> None:
        self._last_query_text = ""
        self._results_raw = []
        self._results = []
        self._cur = None
        self._cur_item_widget = None
        self._preview_deferred_due_to_busy = False
        self._clear_detail_load_inflight()
        self.detail_panel.clear_selection()
        self._invalidate_preview_request()
        self._update_preview_header(None)
        self._clear_preview_empty()
        self.result_list.clear()
        self._set_ops_enabled(False)

    def _refresh_preview_icons(self) -> None:
        """预览区按钮的线条图标跟随主题；主按钮用白色。"""
        t = getattr(self, "_tok", None)
        if t is None:
            return
        ink = t["ink2"]
        for attr, name, color in (("copy_text_btn", "copy", ink), ("copy_path_btn", "link", ink),
                                  ("prev_btn", "arrow_left", ink), ("next_btn", "arrow_right", ink),
                                  ("goto_btn", "open", t["acctext"]), ("open_btn", "file", ink),
                                  ("copy_slide_btn", "copy", ink),
                                  ("folder_btn", "folder", ink), ("clip_btn", "clipboard", ink)):
            btn = getattr(self, attr, None)
            if btn is not None:
                btn.setIcon(_icons.icon(name, color, 16))
                if isinstance(btn, QPushButton):
                    btn.setIconSize(QSize(16, 16))

    def _update_preview_header(self, r: FileResult | None) -> None:
        """预览顶栏：完整路径（可复制）+ 大小 · 页数 · 修改时间。"""
        if r is None:
            self.path_label.setText("← 选中左侧结果查看预览")
            self.path_label.setToolTip("")
            self.meta_label.setText("")
            self._hit_idx = 0
            self._view_page = 1
            self._zoom = 1.0
            if getattr(self, "thumb_row", None) is not None:
                self._populate_thumbs()
            if getattr(self, "page_label", None) is not None:
                self.page_label.setText("—")
            self.copy_path_btn.hide()
            self.copy_text_btn.hide()
            return
        # 文件名作标题——一眼先看到「哪份 PPT」；所在文件夹放到下方元信息行
        d, f = os.path.split(r.path)
        self.path_label.setText(f)
        self.path_label.setToolTip(r.path)
        self.copy_path_btn.show()
        self.copy_text_btn.show()
        has_text = not r.is_dir and r.status != "filename_only" and r.file_id > 0
        if not has_text:
            self.copy_text_btn.setEnabled(False)
        self.copy_text_btn.setToolTip(
            "仅复制当前页的纯文本（无需打开 PowerPoint）；整张幻灯片请用底部「复制本页」"
            if has_text else "当前结果仅登记文件名，没有可复制的正文；请打开文件查看内容。")
        parts = []
        sz = _fmt_size(r.size)
        if sz:
            parts.append(sz)
        if r.page_count:
            parts.append(f"共 {r.page_count} 页")
        tm = _fmt_mtime(r.mtime)
        if tm:
            parts.append(f"修改于 {tm}")
        if d:
            parts.append(_elide_middle(d, 60))
        self.meta_label.setText("  ·  ".join(parts))

    # ---------- 主题 ----------
    def showEvent(self, e):  # noqa: N802
        super().showEvent(e)
        if not self.isMinimized():
            self._exit_tray_standby()
        if getattr(self, "_restore_maximized_on_show", False):
            # 只补一次，且推到事件循环里做：showEvent 里直接改窗口状态容易递归。
            self._restore_maximized_on_show = False
            QTimer.singleShot(0, self.showMaximized)
        self._start_ui_loop_monitor()
        self._apply_titlebar_theme()  # 窗口显示后系统标题栏才接受深色属性
        if not getattr(self, "_did_fade", False):
            self._did_fade = True
            from .spotlight import animations_enabled
            if animations_enabled():  # 尊重系统「减弱动态效果」，关则直接显示
                self.setWindowOpacity(0.0)
                self._fade = QPropertyAnimation(self, b"windowOpacity", self)
                self._fade.setDuration(200)
                self._fade.setStartValue(0.0)
                self._fade.setEndValue(1.0)
                self._fade.start()
        self._maybe_show_version_intro()  # 有「首次留版」待告知且窗口已露脸则补弹

    def hideEvent(self, e):  # noqa: N802
        # 托盘常驻时不需要每秒唤醒 GUI 做卡顿采样；重新显示时 showEvent 会恢复。
        self._ui_loop_timer.stop()
        super().hideEvent(e)
        if not self._closing and (not self.isVisible() or self.isMinimized()):
            self._enter_tray_standby()

    # ---------- 托盘待机双态 ----------
    def _enter_tray_standby(self) -> None:
        """进托盘：热层落盘与增量层对账改为低频，挂一个闲置瘦身定时器。"""
        if self._tray_standby or self._closing:
            return
        self._tray_standby = True
        self._standby_entered_at = time.monotonic()
        self._standby_stats["entered"] += 1
        # 隐藏期间不再自动拉起 PowerPoint。只取消队列和界面回包，不中断正在执行的 COM。
        if self._auto_preview_timer.isActive() or self._inflight_preview_key is not None:
            self._cancel_auto_preview()
            self._invalidate_preview_request(clear_deferred=False)
            self._show_preview_pending()
            self._preview_slimmed = True
        clear = getattr(self._render, "clear", None)
        if callable(clear):
            clear()
        self._resize_preview_timer.stop()
        # 已排着的后台视图刷新 / 状态栏查库一并撤下，转记脏标记，唤起时各补一次
        live_refresh = getattr(self, "_live_refresh", None)
        if (live_refresh is not None and live_refresh.isActive()) or getattr(
                self, "_live_refresh_pending", False):
            if live_refresh is not None:
                live_refresh.stop()
            self._mark_view_stale_for_standby()
        self._live_refresh_pending = False
        status_refresh = getattr(self, "_live_status_refresh", None)
        if status_refresh is not None and status_refresh.isActive():
            status_refresh.stop()
            self._status_stale = True
        timer = getattr(self, "_inventory_reconcile_timer", None)
        if timer is not None:
            timer.setInterval(self._STANDBY_RECONCILE_INTERVAL_MS)
            if timer.isActive():
                timer.start()            # 按新间隔重新计时
        if (self._hot_write_timer.isActive()
                and self._hot_names.unpublished_count() < self._STANDBY_HOT_PENDING_MAX):
            # 已排着的 1 秒落盘推到待机窗口末尾：内存热层已能搜到它们，没人搜的时候不必急着写盘
            self._hot_write_timer.setInterval(self._STANDBY_HOT_WRITE_MS)
            self._hot_write_timer.start()
        self._standby_slim_timer.start(self._STANDBY_SLIM_DELAY_MS)

    def _exit_tray_standby(self) -> None:
        """唤起：恢复前台节拍；未落盘的热层与积压的脏目录各补一轮（异步，不挡首帧）。"""
        self._standby_slim_timer.stop()
        if not self._tray_standby:
            return
        self._tray_standby = False
        # 托盘唤起也让变更流水账马上追平一轮（以前只有热键 / Ctrl+L 才追）：
        # 待机期间流水账可以放慢读，唤起这一刻把刚存的文件立刻收进来。
        self._wake_change_feed()
        timer = getattr(self, "_inventory_reconcile_timer", None)
        if timer is not None:
            timer.setInterval(self._INVENTORY_RECONCILE_INTERVAL_MS)
            if timer.isActive():
                # 按前台节拍重新计时，不在唤起瞬间补跑：唤起后头几秒正是用户打字搜索的时候，
                # 一轮 20 万条的增量层重写会在后台线程里抢 GIL，实测把唤起首搜拖慢约 0.4 秒。
                # 新文件由内存热层兜着可搜，目录级变化（删除/整目录改名）晚 15 秒并无可见差别。
                timer.start()
        if not self._hot_write_timer.isActive():
            self._hot_write_timer.setInterval(self._HOT_WRITE_DEBOUNCE_MS)   # 待机设的长间隔不残留
        if len(self._hot_names) or self._hot_write_timer.isActive():
            # 未落盘的热层同理：内存热层已能搜到，落盘稍后再做，免得唤起首搜撞上换索引。
            # 热层非空就补一次：待机期间落盘沿用了旧值，这次按前台口径全量核实，
            # 把待机里被删走/挪走的旧条目从热层文件撤下（2026-12-09 评审 P3-1）。
            self._hot_write_timer.setInterval(self._STANDBY_WAKE_HOT_WRITE_MS)
            self._hot_write_timer.start()
        if self._index_all_files_enabled:
            worker = getattr(self, "_search_worker", None)
            warm = getattr(worker, "warmup_name_store", None)
            if callable(warm):
                warm()   # 非阻塞：搜索线程空闲时提前打开名称索引，唤起首搜不再冷建
        if self._preview_slimmed:
            self._preview_slimmed = False
            if self._cur is not None and self._cur_pixmap is None:
                # 瘦身时放掉了内存里的预览大图；磁盘缓存还在，重新请求一次毫秒级恢复
                self._last_preview_key = None
                QTimer.singleShot(0, self._request_preview)
        self._catch_up_after_standby()

    def _mark_view_stale_for_standby(self) -> None:
        """托盘待机时被拦下的一次视图刷新：按当前视图记到搜索或概览的脏标记上。"""
        query = self.search_box.text().strip()
        if query or self._current_page_key() == "search":
            self._search_stale = True
        if not query and getattr(self, "_showing_recent", False):
            self._dashboard_stale = True

    def _catch_up_after_standby(self) -> None:
        """唤起瞬间把待机期间攒下的刷新各补一次（搜索请求本身是异步的，不挡首帧）。"""
        if self._closing:
            return
        if getattr(self, "_status_stale", False):
            self._status_stale = False
            celebrate = bool(getattr(self, "_pending_index_celebrate", False))
            self._pending_index_celebrate = False
            self._refresh_status(celebrate=celebrate)
        query = self.search_box.text().strip()
        page = self._current_page_key()
        if getattr(self, "_search_stale", False) and page == "search" and not self._overlay_active():
            self._search_stale = False
            if query:
                self._run_passive_search()
            else:
                dash_force = bool(getattr(self, "_dashboard_stale", False))
                self._dashboard_stale = False
                self._show_recent(dashboard_force_refresh=dash_force, recent_force_refresh=True)
            return
        if getattr(self, "_dashboard_stale", False) and not query and page in ("", "dashboard"):
            self._dashboard_stale = False
            self._show_recent(dashboard_force_refresh=True, recent_force_refresh=True)

    def _slim_hidden_memory(self) -> None:
        """隐藏满 90 秒仍没唤起：放掉只为「正在看」服务的内存（磁盘缓存一律不动）。"""
        if self._closing or not self._tray_standby:
            return
        self._standby_stats["slimmed"] += 1
        # 1) 预览大图（原图 + 缩放图，2560px 一张约 15~20 MB）
        if self._cur_pixmap is not None:
            self._cur_pixmap = None
            self._preview_slimmed = True
            try:
                self.image_label.setPixmap(QPixmap())
            except RuntimeError:
                pass
        try:
            from PySide6.QtGui import QPixmapCache
            QPixmapCache.clear()
        except Exception:  # noqa: BLE001
            pass
        # 2) 搜索线程的名称索引映射、路径键表、内存热层与只读连接（不必等 600 秒）
        worker = getattr(self, "_search_worker", None)
        release = getattr(worker, "release_idle_resources", None)
        if callable(release):
            release()
        elif worker is not None and hasattr(worker, "invalidate_name_store"):
            worker.invalidate_name_store()
        # 3) 主连接的 SQLite 页缓存
        conn = getattr(self, "_conn", None)
        if conn is not None:
            try:
                conn.execute("PRAGMA shrink_memory")
            except Exception:  # noqa: BLE001
                pass
        self._recent_cache = None
        # 3.5) 整窗极光底图缓存（只为窗口可见时局部重绘服务）
        central = self.centralWidget()
        release_bg = getattr(central, "release_cache", None)
        if callable(release_bg):
            release_bg()
        # 4) Python 垃圾与 C 运行库空闲堆。搜索线程是在自己线程里异步关映射的，
        #    马上 collect 会赶在它之前；收两次：现在一次、等它放完再一次。
        self._collect_garbage()
        QTimer.singleShot(self._SLIM_SECOND_GC_DELAY_MS, self._collect_garbage)

    def _collect_garbage(self) -> None:
        if self._closing or not self._tray_standby:
            return
        import gc
        gc.collect()
        _trim_process_heap()

    def _note_interaction(self) -> None:
        self._last_interaction_ts = time.monotonic()

    def _background_should_yield(self) -> bool:
        """非紧急后台活（增量层对账）此刻要不要礼让：放映中，或用户刚在本窗口操作过。"""
        if _presentation_running():
            return True
        last = self._last_interaction_ts
        return bool(last) and time.monotonic() - last < self._INTERACTION_QUIET_SEC

    def _push_hot_overlay(self, *, invalidate_disk: bool = False) -> None:
        worker = getattr(self, "_search_worker", None)
        setter = getattr(worker, "set_hot_overlay", None)
        paths = self._hot_names.unpublished_paths()
        if callable(setter):
            try:
                setter(paths, invalidate_disk=invalidate_disk)
                return
            except TypeError:
                setter(paths)
        if invalidate_disk:
            self._invalidate_name_store()

    def standby_diagnostics(self) -> dict:
        d = dict(self._standby_stats)
        d["standby"] = self._tray_standby
        d["hot_pending"] = self._hot_names.unpublished_count()
        return d

    def _apply_islands_layout(self) -> None:
        """实色主题：灰画布上浮卡片、彼此留缝；玻璃主题：贴边铺满（见 theme.ISLAND_THEMES）。"""
        outer = getattr(self, "_outer_layout", None)
        col = getattr(self, "_column_layout", None)
        if outer is None or col is None:
            return
        on = theme.islands(self._theme)
        glass = theme.float_glass(self._theme)
        if glass:
            # 方案 D：页头胶囊、列表、预览各自是一块玻璃岛，缝里透出同一个 AuroraCentral
            outer.setContentsMargins(14, 14, 14, 6)
            outer.setSpacing(14)
            col.setContentsMargins(0, 0, 0, 0)
            col.setSpacing(12)
        else:
            outer.setContentsMargins(*((10, 10, 10, 6) if on else (0, 0, 0, 0)))
            outer.setSpacing(10 if on else 0)
            col.setContentsMargins(*((5, 5, 5, 5) if on else (0, 0, 0, 0)))
            col.setSpacing(0)
        split = getattr(self, "_split", None)
        if split is not None:
            split.setHandleWidth(12 if glass else 5)

    def _apply_titlebar_theme(self) -> None:
        """Windows 系统标题栏深浅跟随主题（深色主题 → 深色标题栏，消除白条割裂）。"""
        try:
            import ctypes
            # 跟随主题明暗（修复：旧硬编码清单含不存在的 "raycast"、漏了 ocean/cyber 等深色主题，
            # 导致深海极光等的系统标题栏没深色化）。统一用 token 的 is_light 标志判定。
            dark = not self._tok.get("is_light", False)
            val = ctypes.c_int(1 if dark else 0)
            # DWMWA_USE_IMMERSIVE_DARK_MODE = 20（Win10 20H1+）
            ctypes.windll.dwmapi.DwmSetWindowAttribute(
                int(self.winId()), 20, ctypes.byref(val), ctypes.sizeof(val))
        except Exception:  # 非 Windows / 旧系统静默跳过
            pass

    def _apply_theme(self, name: str, persist: bool = True) -> None:
        self._theme = name
        self._tok = theme.tok(name)
        app = QApplication.instance()
        if app is not None:
            # colorScheme+palette+QSS 三件套 + 界面字体（设置项），与本机深浅主题脱钩
            theme.apply_to_app(app, name, get_font_family(), get_font_scale())
        if getattr(self, "index_bar", None) is not None:
            self.index_bar.set_accent_color(self._tok["acc"])
        self._sync_theme_rail_btn()
        self._refresh_toolbar_icons()
        self._refresh_rail_icons()
        mat = getattr(self, "_material_tab", None)
        if mat is not None and hasattr(mat, "apply_theme"):
            try:
                mat.apply_theme(theme.contract_tokens(name))
            except Exception:  # noqa: BLE001 —— 素材页样式失败不拖垮主窗换主题
                pass
        if persist:
            _save_theme(name)
        if self._results_raw:
            if not self._apply_sort_render(keep_selection=True):
                self._select_first()
            self._sync_facet_empty_and_count()
        self._apply_titlebar_theme()
        # 玻璃化顶屏同步刷新：central 极光 + 标题栏主题名 + 仪表盘图表
        self._apply_islands_layout()
        if getattr(self, "_central", None) is not None:
            self._central.update()
        if getattr(self, "gt_theme", None) is not None:
            self.gt_theme.setText(dict(theme.THEMES).get(name, name))
        if getattr(self, "dashboard", None) is not None:
            self.dashboard.set_theme()
        if getattr(self, "_empty_icon", None) is not None:
            self._set_empty_icon(getattr(self, "_empty_icon_kind", "search"))

    def _apply_font(self) -> None:
        """界面字体热生效（设置对话框「应用」回调）：与主题切换同一条 QSS 热替换链路。"""
        app = QApplication.instance()
        if app is not None:
            theme.apply_to_app(app, self._theme, get_font_family(), get_font_scale())
        self._sync_search_bar_metrics()

    def _sync_search_bar_metrics(self) -> None:
        """搜索行的高度跟着字号走。

        原来这三个控件是写死的 34 / 30 / 30 像素——字号倍率开到 2.0 时字直接被切掉半截。
        改成按控件实测行高 + 内边距，并保留原来的下限，所以 100% 及以下的观感与从前
        逐像素一致，只有放大时才会长高。

        必须量**控件自己**的 fontMetrics 而不是 app.font()：倍率是通过重写 QSS 里的
        font-size 生效的，除非用户另设了字族，否则应用级 QFont 根本不变——照 app.font()
        量会得到一个恒定值，等于这个方法什么都没做。
        """
        for widget, (floor, pad) in (
            (getattr(self, "search_box", None), _SEARCH_BOX_METRICS),
            (getattr(self, "type_filter", None), _SEARCH_CTRL_METRICS),
            (getattr(self, "mode", None), _SEARCH_CTRL_METRICS),
        ):
            if widget is None:
                continue
            widget.ensurePolished()   # QSS 刚换过，先让控件把字体解析出来
            line = QFontMetrics(widget.font()).height()
            widget.setFixedHeight(max(floor, line + pad))

    def _refresh_toolbar_icons(self) -> None:
        """合一工具栏与导航轨图标色跟随主题（ink3 静默灰），checked/hover 色由 QSS 承担。"""
        if getattr(self, "_search_icon_act", None) is not None:
            self._search_icon_act.setIcon(_icons.icon("search", self._tok["ink3"], 16))
        self._refresh_rail_icons()
        self._refresh_window_buttons()
        self._refresh_preview_icons()

    def _show_theme_menu(self) -> None:
        """顶栏主题按钮 → 弹出主题菜单（当前主题打勾）。"""
        menu = QMenu(self)
        for name, label in theme.THEMES:
            act = menu.addAction(label)
            act.setCheckable(True)
            act.setChecked(name == self._theme)
            act.triggered.connect(lambda _=False, n=name: self._apply_theme(n))
        menu.exec(self.theme_btn.mapToGlobal(self.theme_btn.rect().bottomLeft()))

    def _toggle_theme(self) -> None:
        """循环切到下一个主题（保留的快捷切换入口）。"""
        names = [n for n, _ in theme.THEMES]
        i = names.index(self._theme) if self._theme in names else 0
        self._apply_theme(names[(i + 1) % len(names)])

    # ---------- 搜索 ----------
    def _refresh_history_model(self) -> None:
        self._history_model.setStringList(history.load_history(limit=10))

    def show_history_popup(self) -> None:
        """空搜索框时刷新并弹出历史下拉。供显式唤起路径调用：鼠标点入（eventFilter
        按 MouseFocusReason 触发）、Ctrl+L、全局热键；其余 FocusIn 一律不弹。"""
        if self.search_box.text():
            return
        self._refresh_history_model()
        if self._history_model.stringList():
            if self.search_box.completer() is None:
                self.search_box.setCompleter(self._completer)  # B4：瞬时挂载，关闭即卸
            self._completer.complete()

    def _on_history_text_edited(self, *_args) -> None:
        """Only allocate a deferred callback while the explicit popup is attached."""
        self._schedule_history_detach()

    def _accept_history_completion(self, completion: str) -> None:
        """Apply an explicit history choice before the transient completer detaches."""
        value = str(completion or "")
        if value and self.search_box.text() != value:
            self.search_box.setText(value)
        self._schedule_history_detach()

    def _schedule_history_detach(self, *_args) -> None:
        """Detach after Qt has finished popup selection/hide signal delivery."""
        if self.search_box.completer() is None or self._history_detach_scheduled:
            return
        self._history_detach_scheduled = True
        QTimer.singleShot(0, self._detach_history_completer)

    def _detach_history_completer(self, *_args) -> None:
        """历史下拉关闭（选中/Esc/点别处/开始打字）即卸载 completer。
        打字期间搜索框不挂 completer，从根源杜绝 QLineEdit 自动弹历史抢按键。"""
        self._history_detach_scheduled = False
        if self.search_box.completer() is None or self._history_detach_inflight:
            return
        self._history_detach_inflight = True  # 弹层可见时 setCompleter 会同步触发 Hide 重入
        try:
            self._completer.popup().hide()      # 先关弹层（重入被 inflight 挡下）
            self.search_box.setCompleter(None)  # 弹层已关，卸载不再产生 Hide
        finally:
            self._history_detach_inflight = False

    def _all_files_scope(self) -> bool:
        """当前是否选中「全部文件」范围（Everything 式全盘文件名）。"""
        tf = getattr(self, "type_filter", None)
        return tf is not None and tf.currentText() == ALL_FILES_SCOPE_LABEL

    def _mode_key(self) -> str:
        # 「全部文件」范围只登记了文件名、没有内容，模式选什么都只能按名字找。
        if self._all_files_scope():
            return "any_filename"
        # 按文案映射而非下标：下拉项会随功能开关增删，下标会漂
        return {
            "仅文件名": "filename",
            "仅内容": "content",
        }.get(self.mode.currentText(), "all")

    def _rebuild_mode_filter(self) -> None:
        """重建搜索模式下拉（范围选择器负责选类型，这里只管名字/内容的口径）。"""
        mode = getattr(self, "mode", None)
        if mode is None:
            return
        previous = mode.currentText() or "全部"
        blocked = mode.blockSignals(True)
        try:
            mode.clear()
            mode.addItems(["全部", "仅文件名", "仅内容"])
            idx = mode.findText(previous)
            mode.setCurrentIndex(idx if idx >= 0 else 0)
        finally:
            mode.blockSignals(blocked)

    def _sync_mode_for_scope(self) -> None:
        """「全部文件」范围下把模式下拉置灰：那里只有文件名可搜，给选择只会误导。"""
        all_files = self._all_files_scope()
        box = getattr(self, "search_box", None)
        if box is not None:
            # 换范围就换提示语。`ext:pdf` `size:>10mb` 这些能力藏着不说等于没做，
            # 输入框本身是最自然的说明位置。
            box.setPlaceholderText(
                "按文件名找任意文件 / 文件夹，支持 *.pdf、ext:docx、size:>10mb…"
                if all_files else "搜索 PPT 内容 / 文件名…")
            box.setToolTip(
                "Everything 式语法：*.pdf 通配符 · ext:pdf;docx 扩展名 · "
                "size:>10mb 大小 · dm:today 修改时间 · a|b 或 · !b 排除 · "
                "folder: 只看文件夹 · 写 \\ 或 / 时按完整路径找"
                if all_files
                else '多词完整短语优先；空格 = 同时含；"引号" = 只搜短语')
        mode = getattr(self, "mode", None)
        if mode is None:
            return
        mode.setEnabled(not all_files)
        mode.setToolTip(
            f"「{ALL_FILES_SCOPE_LABEL}」范围下只登记了文件名，没有内容可搜。"
            if all_files else "搜索口径：文件名、内容，或两者都要。"
        )

    def _on_scope_changed(self, _index: int = 0) -> None:
        self._sync_mode_for_scope()
        self._do_search()

    def _update_query_hint(self, query: str) -> None:
        if not query:
            self.query_hint.hide()
            self.query_hint.setText("")
            return
        self.query_hint.setText(explain_query(
            query,
            self._mode_key(),
            case_sensitive=self.case_sensitive_btn.isChecked(),
            exact_match=self._exact_match(),
        ).summary)
        self.query_hint.show()

    def _clear_search_now(self) -> None:
        self.search_box.clear()
        self._do_search()

    def _enabled_index_exts(self) -> tuple[str, ...]:
        return cfg_enabled_index_exts(self._document_search_enabled)

    def _current_index_feature_signature(self) -> str:
        return index_feature_signature(
            self._document_search_enabled,
            self._smart_grouping_enabled,
            self._index_all_files_enabled,
        )

    def _enabled_type_buckets(self):
        return tuple(
            bucket for bucket in _TYPE_BUCKETS
            if bucket[0] == "PPT" or self._document_search_enabled
        )

    def _rebuild_type_filter(self) -> None:
        """重建搜索范围下拉：PPT 常在，Word/PDF 跟随文档搜索开关，全部文件永远兜底。"""
        tf = getattr(self, "type_filter", None)
        if tf is None:
            return
        previous = tf.currentText() or "PPT"
        blocked = tf.blockSignals(True)
        try:
            tf.clear()
            tf.addItem("PPT", PPT_EXTS)          # 默认第 0 项，保住产品焦点
            if self._document_search_enabled:
                tf.addItem("Word", (DOCX_EXT,))
                tf.addItem("PDF", (PDF_EXT,))
                tf.addItem("全部文档", self._enabled_index_exts())
            # exts=None：不按扩展名过滤，覆盖全盘所有已登记文件
            tf.addItem(ALL_FILES_SCOPE_LABEL, None)
            idx = tf.findText(previous)
            tf.setCurrentIndex(idx if idx >= 0 else 0)
        finally:
            tf.blockSignals(blocked)
        self._sync_mode_for_scope()
        for label, bar in getattr(self, "_type_bars", {}).items():
            bar.setVisible(label == "PPT" or self._document_search_enabled)

    def apply_feature_flags(
        self,
        *,
        document_search_enabled: bool | None = None,
        smart_grouping_enabled: bool | None = None,
        index_all_files_enabled: bool | None = None,
    ) -> None:
        """设置页热切换后的轻量 UI 更新；重建索引始终由后台 worker 承担。"""
        docs_changed = False
        all_files_changed = False
        if document_search_enabled is not None:
            next_value = bool(document_search_enabled)
            docs_changed = next_value != self._document_search_enabled
            self._document_search_enabled = next_value
        if smart_grouping_enabled is not None:
            self._smart_grouping_enabled = bool(smart_grouping_enabled)
        if index_all_files_enabled is not None:
            next_value = bool(index_all_files_enabled)
            all_files_changed = next_value != self._index_all_files_enabled
            self._index_all_files_enabled = next_value
        self._rebuild_type_filter()
        self._rebuild_mode_filter()
        self._recent_cache = None
        self._index_status_cache = None
        if all_files_changed:
            timer = getattr(self, "_inventory_reconcile_timer", None)
            if timer is not None:
                if self._index_all_files_enabled:
                    timer.start()
                else:
                    timer.stop()
                    self._dirty_inventory_dirs.clear()
                    self._inventory_dirs_overflowed = False
                    self._hot_names.clear()
                    self._push_hot_overlay()
                    self._hot_write_timer.start()  # 空热层 → 撤掉索引文件
                    if getattr(self, "_doc_coverage_pending", False):
                        # 全文件模式退避/冷却期内积攒的断档或目录封顶补扫待办在切回仅文档模式时无缝交接
                        pending_reason = (
                            getattr(self, "_doc_coverage_pending_reason", "") or "journal_gap"
                        )
                        self._arm_doc_coverage_timer_for_due(pending_reason)
        if all_files_changed and not self._index_all_files_enabled:
            # 关闭后一次性清理非内容类型的 filename_only 盘点行（后台线程，单批 DELETE）
            self._purge_inventory_rows()
        if docs_changed or all_files_changed:
            if self.search_box.text().strip():
                self._refresh_search_passive()
            else:
                self._show_recent(recent_force_refresh=True)
            self._refresh_status()

    def _arm_doc_coverage_timer_for_due(
        self, reason: str, *, honor_cooldown: bool | None = None
    ) -> None:
        if honor_cooldown is None:
            honor_cooldown = reason == "journal_gap"
        now_wall = time.time()
        cool_rem = (
            max(0.0, self._OVERFLOW_RESCAN_MIN_SEC - (now_wall - self._last_full_scan_wall))
            if honor_cooldown
            else 0.0
        )
        backoff_rem = max(0.0, self._full_scan_backoff_until - now_wall)
        wait_rem = max(cool_rem, backoff_rem)
        delay_ms = max(
            self._FULL_COVERAGE_DELAY_MS,
            int(wait_rem * 1000) + 50 if wait_rem > 0 else 0,
        )
        if self._coverage_scan_timer.isActive() and self._coverage_scan_reason:
            rem_ms = self._coverage_scan_timer.remainingTime()
            if honor_cooldown or (0 <= rem_ms <= delay_ms):
                return
        self._coverage_scan_roots = list(self._index_roots) if self._index_roots else None
        self._coverage_scan_reason = reason
        self._coverage_scan_timer.setInterval(delay_ms)
        self._coverage_scan_timer.start()

    def on_journal_gap(self, root: str, reason: str) -> None:
        """变更流水账断档（离线太久被覆盖等）：补一次低开销对账，太久没全扫才全扫。"""
        if self._closing:
            return
        if self._startup_index_check_decision == "checking":
            # 启动检查还没读到「上次全扫时间」：现在判断会误以为从没扫过而多扫一轮；
            # 也不能动 token，那会让正在进行的启动检查结果作废。等它读完再判。
            QTimer.singleShot(5000, lambda: self.on_journal_gap(root, reason))
            return
        _log.info("change journal gap on %s: %s", root, reason)
        self._schedule_known_index_reconcile(self._startup_index_token)
        now_wall = time.time()
        cool_rem = self._OVERFLOW_RESCAN_MIN_SEC - (now_wall - self._last_full_scan_wall)
        backoff_rem = self._full_scan_backoff_until - now_wall
        if cool_rem <= 0:
            if self._coverage_scan_timer.isActive() and self._coverage_scan_reason:
                return   # 自动全扫已在倒计时：重复断档不把它往后推
            if backoff_rem > 0:
                # 上一轮自动全扫失败：全文件模式下留标记由周期对账定时器补；
                # 仅文档模式下周期对账定时器未运行，直接按退避到期时刻挂起 _coverage_scan_timer。
                self._doc_coverage_pending = True
                if not getattr(self, "_doc_coverage_pending_reason", ""):
                    self._doc_coverage_pending_reason = "journal_gap"
                self._inventory_dirs_overflowed = True
                if not self._index_all_files_enabled:
                    self._arm_doc_coverage_timer_for_due("journal_gap", honor_cooldown=True)
                return
            self._schedule_full_coverage_scan(self._index_roots, "journal_gap")
        else:
            # 冷却期内不立即全扫，留标记；仅文档模式同样按冷却/退避到期时刻挂起 _coverage_scan_timer
            self._doc_coverage_pending = True
            if not getattr(self, "_doc_coverage_pending_reason", ""):
                self._doc_coverage_pending_reason = "journal_gap"
            self._inventory_dirs_overflowed = True
            if not self._index_all_files_enabled:
                self._arm_doc_coverage_timer_for_due("journal_gap", honor_cooldown=True)

    def note_inventory_dir_dirty(self, directory: str) -> None:
        """watcher 上报的「有非内容文件变动的目录」入队（主线程槽，必须 O(1)）。"""
        if not self._index_all_files_enabled or not directory:
            return
        if len(self._dirty_inventory_dirs) >= self._INVENTORY_DIRS_MAX:
            # 溢出：一次性变动了几千个目录（解压大包、装软件）。放弃逐目录增量，
            # 等下一次完整扫描统一收拢——继续无界堆积只会把内存和后台 IO 拖垮。
            self._inventory_dirs_overflowed = True
            return
        self._dirty_inventory_dirs[directory] = None

    def note_names_changed(self, paths) -> None:
        """流水账/目录监听逐条报上来的新文件路径（主线程槽，每条 O(1)）。"""
        if not self._index_all_files_enabled or self._closing:
            return
        urgent = False
        received = False
        pending_changed = False
        for path in paths or ():
            path = str(path)
            received = True
            unpublished = self._hot_names.note(path)
            if unpublished:
                pending_changed = True
            urgent = urgent or unpublished or os.path.splitext(path)[1].lower() in SUPPORTED_EXTS
        if not received:
            return
        if pending_changed:
            # 先交给搜索线程：此刻起这个名字就能搜到，不必等落盘
            self._push_hot_overlay()
        delay = (max(self._HOT_WRITE_DEBOUNCE_MS, len(self._hot_names) // 5)
                 if urgent else self._HOT_METADATA_DEBOUNCE_MS)
        if self._tray_standby and self._hot_names.unpublished_count() < self._STANDBY_HOT_PENDING_MAX:
            # 托盘待机：没人在搜，内存热层兜着可搜性，落盘合并到几分钟一次
            delay = max(delay, self._STANDBY_HOT_WRITE_MS)
        if (not self._hot_write_timer.isActive()
                or self._hot_write_timer.remainingTime() > delay):
            # 热层越大一次写越久（每条要 stat）：几百条 1 秒，2 万条放宽到 4 秒，
            # churn 再凶也不会让后台一直在重写
            self._hot_write_timer.setInterval(delay)
            self._hot_write_timer.start()

    def note_names_deleted(self, paths) -> None:
        """流水账确认被删的路径：只处理热层里还记着的，不当新文件记账（R4）。"""
        if not self._index_all_files_enabled or self._closing:
            return
        note_deleted = getattr(self._hot_names, "note_deleted", None)
        if not callable(note_deleted):
            return
        overlay_changed = False
        recheck = False
        for path in paths or ():
            changed, needs_write = note_deleted(str(path))
            overlay_changed = overlay_changed or changed
            recheck = recheck or needs_write
        if overlay_changed:
            self._push_hot_overlay()          # 搜索线程立刻不再给出它
        if recheck:
            delay = self._HOT_METADATA_DEBOUNCE_MS
            if self._tray_standby:
                delay = max(delay, self._STANDBY_HOT_WRITE_MS)
            if (not self._hot_write_timer.isActive()
                    or self._hot_write_timer.remainingTime() > delay):
                self._hot_write_timer.setInterval(delay)
                self._hot_write_timer.start()

    def _write_hot_layer(self) -> None:
        if self._closing:
            return
        if not self._tray_standby and not self._hot_write_timer.isActive():
            # 定时器触发后把间隔还原成前台值：待机/唤起时设过的长间隔不能残留给之后
            # 那些只调 start() 的地方（否则前台新文件落盘要等 3 分钟，评审 P3）
            self._hot_write_timer.setInterval(self._HOT_WRITE_DEBOUNCE_MS)
        if self._hot_write_inflight:
            self._hot_write_again = True
            return
        self._hot_write_inflight = True
        self._hot_write_again = False
        write_snapshot = getattr(self._hot_names, "write_snapshot", None)
        # 托盘待机：上次落盘后没再变过的条目沿用旧值、不再逐条 stat（热层可达几万条）；
        # 前台照旧全量 stat，删掉的文件几秒内就从结果里消失。唤起后那次补落盘也走前台口径。
        snap = (write_snapshot(reuse=bool(self._tray_standby)) if callable(write_snapshot)
                else self._hot_names.snapshot())
        self._hot_write_snapshot = snap
        if self._tray_standby:
            self._standby_stats["hot_writes"] += 1
        task = BackgroundTask(lambda snap=snap: hot_names.refresh_hot_layer(snap), "hot-names")
        self._bg_tasks.append(task)
        task.done.connect(self._on_hot_written)
        task.finished.connect(lambda task=task: self._finish_hot_write(task))
        task.start()

    def _on_hot_written(self, result) -> None:
        snapshot = getattr(self, "_hot_write_snapshot", ())
        # BackgroundTask 出异常时回 None：写失败要自己重试，否则没有新事件就再也不写
        if result is None:
            self._hot_write_failures += 1
            self._hot_write_again = True
        else:
            if isinstance(result, int):
                result = hot_names.HotWriteResult(int(result), True, ())
            self._hot_write_failures = 0
            if self._hot_names.mark_written(snapshot, result.missing):
                # A missing path was recreated while stat/publication ran.
                self._hot_write_timer.start(self._HOT_WRITE_DEBOUNCE_MS)
            # 原子交接：先把 HotNames 已确认落盘的条目从内存热层撤下，同时标记磁盘层失效，
            # 保证搜索线程绝不会看到「内存层已撤、磁盘层尚未重开」的中间态。
            self._push_hot_overlay(invalidate_disk=bool(result.changed))
            if result.changed and self._all_files_scope():
                self._after_name_index_update()

    def _finish_hot_write(self, task) -> None:
        self._hot_write_inflight = False
        self._hot_write_snapshot = ()
        if task in self._bg_tasks:
            self._bg_tasks.remove(task)
        if self._hot_write_again and not self._closing:
            if self._hot_write_failures:
                # 退避：2、4、8…最长 60 秒
                self._hot_write_timer.setInterval(
                    min(60_000, 1000 * 2 ** min(self._hot_write_failures, 6)))
            self._hot_write_timer.start()

    def _run_inventory_reconcile(self) -> None:
        """定时把一批脏目录交给后台线程对账（新增登记 + 消失删除）。"""
        bypass_cooldown = getattr(self, "_doc_coverage_pending_reason", "") in (
            "live_dirs_capped",
            "automatic_retry_backoff",
        )
        if (
            (self._inventory_dirs_overflowed or getattr(self, "_doc_coverage_pending", False))
            and not self._inventory_reconcile_inflight
            and not (self._indexer is not None and self._indexer.isRunning())
            and (
                bypass_cooldown
                or time.time() - self._last_full_scan_wall >= self._OVERFLOW_RESCAN_MIN_SEC
            )
            and time.time() >= self._full_scan_backoff_until
            and not (self._coverage_scan_timer.isActive() and self._coverage_scan_reason)
        ):
            self._inventory_dirs_overflowed = False
            self._doc_coverage_pending = False
            self._doc_coverage_pending_reason = ""
            self._schedule_full_coverage_scan(
                self._index_roots, "inventory_live_overflow")
            self._toast("文件变化较多，已安排后台全量校准")
            return
        if (
            not self._index_all_files_enabled
            or self._inventory_reconcile_inflight
            or not (self._dirty_inventory_dirs
                    or len(self._hot_names) >= self._HOT_FOLD_MIN_ENTRIES)
            or time.monotonic() < getattr(self, "_inventory_next_due", 0.0)
        ):
            return
        if self._indexer is not None and self._indexer.isRunning():
            return  # 全盘扫描本身就在覆盖这些目录，不重复劳动
        if self._background_should_yield():
            now = time.monotonic()
            if not self._reconcile_deferred_since:
                self._reconcile_deferred_since = now
            if now - self._reconcile_deferred_since < self._RECONCILE_MAX_DEFER_SEC:
                self._standby_stats["deferred_reconciles"] += 1
                return   # 放映中 / 用户正在操作：这一轮让路，下个节拍再看
        self._reconcile_deferred_since = 0.0
        batch = list(self._dirty_inventory_dirs)[:self._INVENTORY_DIRS_PER_ROUND]
        for directory in batch:
            del self._dirty_inventory_dirs[directory]
        hot = self._hot_names.snapshot()
        if not batch and not hot:
            return
        self._inventory_reconcile_inflight = True
        if self._tray_standby:
            self._standby_stats["reconciles"] += 1
        task = BackgroundTask(
            lambda dirs=tuple(batch), hot=hot, roots=tuple(self._index_roots):
                self._reconcile_inventory_dirs_sync(dirs, hot, index_roots=roots),
            "inventory-dir-reconcile",
        )
        self._bg_tasks.append(task)
        task.done.connect(self._on_inventory_reconciled)
        task.finished.connect(
            lambda task=task: self._finish_inventory_reconcile(task))
        task.start()

    #: 增量层的条目上限。超了就不再收新的，交给下一轮全盘扫描统一并入——
    #: 浏览器缓存这类目录一分钟能 churn 几千个文件，不封顶的话增量层会越滚越大，
    #: 而每轮对账都要把它整份重扫一遍。
    _OVERLAY_MAX_ENTRIES = 200_000
    #: 全量索引超过这么多条时，不再为取基线整表过一遍。后端已按目录编号快速过滤，
    #: 与 NameStore.entries_for_directories 的默认上限保持一致
    _OVERLAY_BASELINE_MAX_RECORDS = 15_000_000
    #: 目录子项不多时整目录进增量层（改名也能搜到）；大目录只收快照之后新增或改过的
    _OVERLAY_FULL_DIR_MAX = 200

    #: 启动后多久做一次增量层空批净化（避开首屏与启动检查）
    _OVERLAY_PURGE_DELAY_MS = 5000

    @staticmethod
    def _overlay_purge_supported() -> bool:
        from .. import inventory_overlay
        return callable(getattr(inventory_overlay, "reconcile_overlay", None))

    def _run_overlay_purge(self) -> None:
        """空批净化：与常规对账共用在途标记串行执行；撞上在途或全扫则顺延重试一次。"""
        if self._closing or not self._index_all_files_enabled:
            return
        if (self._inventory_reconcile_inflight
                or (self._indexer is not None and self._indexer.isRunning())):
            if not self._overlay_purge_retried:
                self._overlay_purge_retried = True
                QTimer.singleShot(self._OVERLAY_PURGE_DELAY_MS, self._run_overlay_purge)
            return
        self._inventory_reconcile_inflight = True
        task = BackgroundTask(
            lambda roots=tuple(self._index_roots):
                self._reconcile_inventory_dirs_sync((), (), index_roots=roots),
            "inventory-overlay-purge",
        )
        self._bg_tasks.append(task)
        task.done.connect(self._on_inventory_reconciled)
        task.finished.connect(
            lambda task=task: self._finish_inventory_reconcile(task))
        task.start()

    @staticmethod
    def _reconcile_inventory_dirs_sync(dirs, hot=(), index_roots=()) -> dict:
        """把变化的目录重新列一遍，并入「增量层」索引。

        变化来自 NTFS 流水账或目录监听（见 versioning/usn_feed.py），这里只负责把
        变化的目录重列一遍。

        实现上不去改那份 mmap 的全量索引——它是只读、整份重建的。而是维护第二份
        同格式的小索引，搜索时两份一起扫、按路径去重。删除不用管：结果在显示前会
        逐条 stat，已经不存在的自然消失。

        后端提供 inventory_overlay.reconcile_overlay 时整体委托给它（带索引排除规则）。
        """
        from .. import inventory_overlay
        reconcile_fn = getattr(inventory_overlay, "reconcile_overlay", None)
        if callable(reconcile_fn):
            return reconcile_fn(
                dirs, hot,
                index_roots=index_roots,
                max_entries=MainWindow._OVERLAY_MAX_ENTRIES,
                baseline_max_records=MainWindow._OVERLAY_BASELINE_MAX_RECORDS,
                full_dir_max=MainWindow._OVERLAY_FULL_DIR_MAX,
            )
        totals = {"added": 0, "dirs": 0, "overflowed": False, "hot_folded": []}
        builder = None
        try:
            seen: set[str] = set()
            dirty_keys = {
                os.path.normcase(os.path.abspath(str(directory))) for directory in dirs
            }
            baseline: dict[str, tuple] = {}
            snapshot_at = 0
            header = namestore.peek_header(namestore.MAIN)
            if header is not None and header[0] > MainWindow._OVERLAY_BASELINE_MAX_RECORDS:
                snapshot_at = header[1]
            elif header is not None:
                main_store = namestore.open_store(namestore.MAIN)
                if main_store is not None:
                    try:
                        baseline = main_store.entries_for_directories(dirs)
                    finally:
                        main_store.close()
            from ..inventory_overlay import unchanged_overlay

            try:
                unchanged = unchanged_overlay(
                    dirs, hot, baseline=baseline, snapshot_at=snapshot_at,
                    full_dir_max=MainWindow._OVERLAY_FULL_DIR_MAX,
                )
            except Exception:  # noqa: BLE001 快路径任何异常回退原全量重建，绝不静默跳过更新
                _log.debug("unchanged_overlay check failed; falling back to rebuild", exc_info=True)
                unchanged = None
            if unchanged is not None:
                return unchanged
            builder = namestore.NameStoreBuilder()
            # 先把上一版增量层原样搬过来，否则这一轮只保留本批目录的内容，
            # 上一批刚发现的新文件会当场消失
            hot_keys = {key for key, _path, _seq in hot}
            previous = namestore.open_store(namestore.OVERLAY)
            if previous is not None:
                try:
                    for i in range(previous.count):
                        path, _name, size, mtime, is_dir = previous.entry(i)
                        key = os.path.normcase(path)
                        # 当前批目录必须整目录替换，不能先复制旧 metadata 再因 seen
                        # 跳过新值；那会让第二次修改永远保留第一次的大小/时间。
                        if os.path.normcase(os.path.dirname(path)) in dirty_keys:
                            continue
                        if key in hot_keys:
                            continue      # 热层记的是更新的状态，下面重新取值
                        if key in seen:
                            continue      # 已删除的条目在结果显示前的 stat 里自然消失，不必每轮全部 stat
                        seen.add(key)
                        # 归一化结果直接搬，不再过一遍繁简转换：这是整份重写最贵的一步
                        builder.add_folded(path, size, mtime, is_dir, previous.norm_name(i))
                finally:
                    previous.close()
            # 热层里逐条记下的路径先收：它们是用户最可能马上要搜的
            for key, path, seq in hot:
                if len(seen) >= MainWindow._OVERLAY_MAX_ENTRIES:
                    totals["overflowed"] = True
                    break
                if key not in seen:
                    try:
                        entry = hot_names.stat_entry(path)
                    except hot_names.StatUnavailable:
                        continue              # 暂时读不到：留在热层下轮再并
                    if entry is not None:     # 确定没了的不收，热层也不必再留
                        p, size, mtime, is_dir = entry
                        seen.add(key)
                        if is_dir:
                            builder.add_dir(p, mtime)
                        else:
                            builder.add(p, size, mtime)
                        totals["added"] += 1
                totals["hot_folded"].append((key, seq))
            for directory in dirs:
                try:
                    entries = list(os.scandir(directory))
                except OSError:
                    continue              # 目录本身刚被删/无权限：跳过，不算失败
                totals["dirs"] += 1
                for entry in entries:
                    if len(seen) >= MainWindow._OVERLAY_MAX_ENTRIES:
                        totals["overflowed"] = True
                        break
                    try:
                        key = os.path.normcase(entry.path)
                        if key in seen or entry.name.startswith("~$"):
                            continue
                        st = entry.stat()
                        is_dir = entry.is_dir(follow_symlinks=False)
                        if (
                            snapshot_at
                            and len(entries) > MainWindow._OVERLAY_FULL_DIR_MAX
                            and max(st.st_mtime, st.st_ctime) < snapshot_at - 120
                        ):
                            continue
                        base = baseline.get(key)
                        current = (
                            entry.path, entry.name, 0 if is_dir else int(st.st_size),
                            int(st.st_mtime), is_dir,
                        )
                        # Main snapshot already has the same direct child: it is
                        # not a delta and must not consume overlay capacity.
                        if base is not None and (
                            int(base[2]), int(base[3]), bool(base[4])
                        ) == (current[2], current[3], current[4]):
                            continue
                        seen.add(key)
                        if is_dir:
                            builder.add_dir(entry.path, st.st_mtime)
                        else:
                            builder.add(entry.path, st.st_size, st.st_mtime)
                        totals["added"] += 1
                    except OSError:
                        continue
            builder.write(kind=namestore.OVERLAY)
            totals["entries"] = len(builder)
        except Exception as exc:  # noqa: BLE001 增量层是尽力而为，坏了也不能影响主索引
            # 用 warning 而不是 debug：这里一旦坏掉，表现是「新文件永远搜不到」，
            # 没有任何报错——只能靠日志发现。totals 也记一笔，方便体检面板看到。
            _log.warning("overlay rebuild failed", exc_info=True)
            totals["error"] = f"{type(exc).__name__}: {exc}"
            totals["hot_folded"] = []   # 没写成：热层一条都不能撤
        finally:
            if builder is not None:
                builder.close()
        return totals

    def _on_inventory_reconciled(self, payload: object) -> None:
        if not isinstance(payload, dict):
            return
        if bool(payload.get("overflowed")):
            self._inventory_dirs_overflowed = True
        folded = payload.get("hot_folded") or ()
        dropped = self._hot_names.drop_folded(folded) if folded else 0
        # 原子交接内存热层与磁盘增量层失效标记，防止切换瞬间单次漏搜
        self._push_hot_overlay(invalidate_disk=not payload.get("unchanged"))
        if self._all_files_scope() and not payload.get("unchanged"):
            self._after_name_index_update()
        if dropped:
            self._hot_write_timer.start()   # 已并入增量层：热层缩小后重写
        # 增量层越大，整份重写越贵：大到一定规模就放慢节奏，20 万条时约 100 秒一轮
        entries = int(payload.get("entries", 0) or 0)
        self._inventory_next_due = (
            time.monotonic() + entries / 2000.0 if entries > 20_000 else 0.0
        )
        if not payload.get("unchanged") and (
                int(payload.get("added", 0)) or int(payload.get("dirs", 0))):
            self._index_status_cache = None
            self._refresh_status()

    def _finish_inventory_reconcile(self, task) -> None:
        self._inventory_reconcile_inflight = False
        if task in self._bg_tasks:
            self._bg_tasks.remove(task)
        self._schedule_standby_reslim()

    def _schedule_standby_reslim(self) -> None:
        """待机中跑完一轮后台大活（增量层对账、全盘扫描）后再瘦身一次：这些活会把
        名称索引映射重新打开、在堆里留下大块临时对象，原来只在刚进托盘时瘦身一次，
        之后的上涨一直留到下次唤起（2026-12-09 实测待机 10 分钟私有内存 +14 MB）。"""
        if self._closing or not self._tray_standby:
            return
        timer = getattr(self, "_standby_slim_timer", None)
        if timer is not None and not timer.isActive():
            timer.start(self._STANDBY_SLIM_DELAY_MS)

    def _purge_inventory_rows_sync(self, conn_path: str) -> int:
        own = db.connect(conn_path)
        try:
            return indexer_mod.purge_non_content_filename_only(own)
        finally:
            own.close()

    def _purge_inventory_rows(self) -> None:
        """后台清理全盘文件名盘点行；内存库（测试）无并发写者，直接同步执行。"""
        conn_path = _sqlite_file_path(self._conn)
        if not conn_path:
            try:
                indexer_mod.purge_non_content_filename_only(self._conn)
            except Exception:  # noqa: BLE001 清理失败不影响开关生效
                _log.debug("purge inventory rows failed", exc_info=True)
            return
        task = BackgroundTask(
            lambda conn_path=conn_path: self._purge_inventory_rows_sync(conn_path),
            "inventory-purge",
        )
        self._bg_tasks.append(task)
        task.done.connect(lambda _payload: self._refresh_status())
        task.finished.connect(
            lambda task=task: self._bg_tasks.remove(task) if task in self._bg_tasks else None)
        task.start()

    def set_version_manager(self, manager) -> None:
        if manager is not None:
            self._version_backend = manager
        self._version_mgr = manager
        if manager is None:
            self.version_shield.hide()
            self._history_hint_timer.stop()
            self._history_hint_pending_query = ""
            if hasattr(self, "_history_hint"):
                self._history_hint.hide()
        else:
            self.refresh_version_shield()
        if self._cur is not None:
            self._schedule_detail_update(force=True)
        self._sync_version_rail_btn()  # 设置里改版本开关后，rail「版本」入口即反映

    def _note_user_activity(self) -> None:
        worker = getattr(self, "_indexer", None)
        note = getattr(worker, "note_user_activity", None)
        if callable(note):
            note()

    def _search_exts(self) -> tuple[str, ...] | None:
        """当前搜索范围的扩展名过滤；即使选“全部文档”也只覆盖用户已开启的类型。
        「全部文件」范围返回 None：不按扩展名过滤，覆盖全盘所有已登记文件。"""
        if self._mode_key() == "any_filename":
            return None
        tf = getattr(self, "type_filter", None)
        return tf.currentData() if tf is not None else self._enabled_index_exts()

    def _note_user_query_input(self) -> None:
        """查询词变化打点（F1）：后台重搜据此避开用户正在输入的窗口。"""
        self._last_user_input_ts = time.monotonic()
        self._sort_refresh_pending = False

    def _do_search(self, *_signal_args) -> None:
        """执行一次搜索。默认（按钮 / 回车 / 下拉等信号直连）= 用户显式发起，有词就切到
        搜索页；经 _run_passive_search 调用时是后台被动重搜，绝不切页。"""
        if self._closing:
            return
        user = not getattr(self, "_passive_search", False)
        if (not user and self.search_box.text().strip()
                and self._current_page_key() != "search"):
            # 被动重搜只服务于正摆在眼前的搜索页；人不在就记脏，回来再刷（不动任何界面状态）
            self._search_stale = True
            return
        self._debounce.stop()
        self._search_stale = False
        self._retry_search_btn.hide()
        self._history_hint_timer.stop()
        self._history_hint_pending_query = ""
        if hasattr(self, "_history_hint"):
            self._history_hint.hide()
        query = self.search_box.text().strip()
        # A manual non-empty search consumes all index changes committed before
        # it starts. A new watcher event during the async search sets the latch
        # again and still receives one trailing refresh.
        if query:
            self._live_refresh_pending = False
            self._live_refresh.stop()
        # 区分「用户改词」与「后台重搜」（live 刷新等文本未变的重搜）：
        # 后者在结果重建后按 path 恢复选中，而不是拽回首行
        self._search_keep_selection = bool(query) and query == self._last_query_text
        self._search_seq += 1
        self._pending_search_key = None
        self._cancel_render_work_for_new_search()
        self._cancel_auto_preview()
        self._update_query_hint(query)
        if not query:
            self._clear_search_pending()
            cancel = getattr(self._search_worker, "cancel", None)
            if callable(cancel):
                cancel()
            self._show_recent()
            return
        self._recent_load_token += 1
        self._showing_recent = False
        if user:
            if (not self._tray_standby
                    and time.monotonic() - self._last_feed_wake_ts >= self._SEARCH_WAKE_INTERVAL_SEC):
                self._wake_change_feed()  # 只发唤醒信号；不等磁盘读取，不在界面线程扫描
            self._show_list()  # 用户发起且有搜索词 → 显示结果列表区（隐藏仪表盘首屏）
        if self._search_worker is not None:
            self._show_search_pending(query)
            request_args = (
                self._search_seq,
                query,
                self._mode_key(),
                self._search_exts(),
            )
            request_kwargs = {}
            if self.case_sensitive_btn.isChecked():
                request_kwargs["case_sensitive"] = True
            if self._exact_match():
                request_kwargs["exact_match"] = True
            if isinstance(self._search_worker, SearchWorker):
                if not self._smart_grouping_enabled:
                    request_kwargs["group_similar"] = False
                request_kwargs["sort_keys"] = self._sort_keys()
                request_kwargs["descending"] = self.sort_desc_btn.isChecked()
            self._search_worker.request(*request_args, **request_kwargs)
            return
        started = time.perf_counter()
        results = SearchWorker._apply_mode(
            search_mod.search(
                self._conn,
                query,
                exts=self._search_exts(),
                case_sensitive=self.case_sensitive_btn.isChecked(),
                group_similar=self._smart_grouping_enabled,
                sort_keys=self._sort_keys(),
                descending=self.sort_desc_btn.isChecked(),
                # 只在开启时才传：与 worker 一致，兼容签名较窄的旧调用约定
                **({"exact_match": True} if self._exact_match() else {}),
            ),
            self._mode_key(),
        )
        self._finish_search(query, results, (time.perf_counter() - started) * 1000)

    def _exact_match(self) -> bool:
        return self.match_mode_combo.currentIndex() == 1

    def _on_match_mode_changed(self, _index: int) -> None:
        """匹配方式属于检索语义：切换即重搜；记住选择，下拉框常驻显示当前模式，不怕忘了关。"""
        set_search_exact_match(self._exact_match())
        query = self.search_box.text().strip()
        self._update_query_hint(query)
        if query:
            self._do_search()
        self._restore_search_focus()

    def _on_case_sensitive_changed(self, _checked: bool) -> None:
        """大小写属于检索语义；切换后重跑当前词，而不是只重排旧结果。"""
        query = self.search_box.text().strip()
        self._update_query_hint(query)
        if query:
            self._do_search()
        self._restore_search_focus()

    def _show_search_pending(self, query: str) -> None:
        self._status_refresh_token += 1
        req_id = self._search_seq
        self._search_pending_req = req_id
        self.result_list.setEnabled(False)
        self._set_result_refine_enabled(False)
        has_visible_results = self.result_list.count() > 0 and not self.result_list.isHidden()
        if has_visible_results:
            self._hide_empty_hint()
            self.result_count.setText(f"搜索中… 当前结果暂留 · {len(self._results)} 个文件")
            self._set_ops_enabled(False)
        else:
            self._results_raw = []
            self._results = []
            self._cur = None
            self._clear_detail_load_inflight()
            self.detail_panel.clear_selection()
            self.result_list.clear()
            self._hide_empty_hint()
            self.result_count.setText("搜索中…")
            self._update_preview_header(None)
            self._set_ops_enabled(False)
        self.list_head.show()
        self.status_label.setText(f"\u6b63\u5728\u641c\u7d22\u300c{query}\u300d...")
        self._search_slow_hint_req_id = req_id
        self._search_slow_hint_query = query
        self._search_slow_hint_timer.setInterval(self._SEARCH_SLOW_HINT_MS)
        self._search_slow_hint_timer.start()

    def _cancel_render_work_for_new_search(self) -> None:
        self._render_gen += 1
        self._remove_load_more_item()
        self._render_plan = []
        self._render_plan_pos = 0
        self._render_plan_hlcss = ""
        self._invalidate_preview_request(clear_deferred=False)
        clear = getattr(self._render, "clear", None)
        if callable(clear):
            clear()

    def _clear_search_pending(self) -> None:
        self._search_pending_req = None
        self._search_slow_hint_timer.stop()

    def _maybe_run_deferred_live_refresh(self, query: str) -> None:
        if not self._live_refresh_after_search and not self._live_refresh_pending:
            return
        self._live_refresh_after_search = False
        if self._closing or self.search_box.text().strip() != query:
            return
        # 文件风暴期间不要刚搜完就原样重搜；dirty latch 保证空闲后仍会补跑一次。
        self._schedule_live_refresh()

    def _show_search_slow_hint(self, req_id: int, query: str) -> None:
        if self._closing or self._search_pending_req != req_id:
            return
        if req_id != self._search_seq or query != self.search_box.text().strip():
            return
        has_visible_results = self.result_list.count() > 0 and not self.result_list.isHidden()
        if has_visible_results:
            self.result_count.setText(
                f"搜索仍在进行… 当前结果暂留 · {len(self._results)} 个文件 · 可继续输入缩小范围")
        else:
            self.result_count.setText("搜索仍在进行… 可继续输入缩小范围")
        self.list_head.show()
        self.status_label.setText(f"\u6b63\u5728\u641c\u7d22\u300c{query}\u300d... \u67e5\u8be2\u8f83\u5927\uff0c\u53ef\u7ee7\u7eed\u8f93\u5165\u7f29\u5c0f\u8303\u56f4")

    def _on_search_done(self, req_id: int, query: str, results: object, elapsed_ms: float, error: object) -> None:
        if self._closing or req_id != self._search_seq or query != self.search_box.text().strip():
            return
        self._clear_search_pending()
        if error:
            self._pending_search_key = None
            busy = any(marker in str(error).casefold()
                       for marker in ("database is locked", "database is busy"))
            reason = ("索引库正在后台收尾，请稍后再搜一次。"
                      if busy else "搜索失败，请重试。若仍然失败，请查看健康诊断。")
            self.status_label.setText(reason)
            self.result_count.setText("搜索失败 · 保留上次结果" if self.result_list.count() else "搜索失败")
            if self.result_list.count():
                self._retry_search_btn.show()
                self.result_list.setEnabled(True)
                self._set_result_refine_enabled(True)
                self._set_ops_enabled(self._cur is not None)
                self._flush_deferred_preview_if_idle()
            else:
                self.list_head.hide()
                self._invalidate_preview_request()
                self._clear_preview_empty()
                self._update_preview_header(None)
                self._set_ops_enabled(False)
                self._show_search_error(reason)
            self._maybe_run_deferred_live_refresh(query)
            return
        self._finish_search(query, list(results or []), elapsed_ms)
        if self._sort_refresh_pending and self.search_box.text().strip():
            self._sort_refresh_pending = False
            QTimer.singleShot(0, self._refresh_search_passive)
        # 索引统计不是搜索收口的一部分；缓存缺失时才补一次后台读取。
        if self._index_status_cache is None:
            self._refresh_status()
        self._maybe_run_deferred_live_refresh(query)

    def _finish_search(self, query: str, results: list[FileResult], elapsed_ms: float | None = None) -> None:
        self._clear_search_pending()
        self._last_query_text = query
        self._results_raw = results
        self._refresh_facets(keep=self._search_keep_selection)
        suffix = f" \u00b7 {elapsed_ms:.0f} ms" if elapsed_ms is not None else ""
        if results:
            relaxed_count = sum(1 for result in results if result.relaxed)
            relaxed_suffix = f" · 联想 {relaxed_count}" if relaxed_count else ""
            self.result_count.setText(
                f"\u547d\u4e2d {len(results)} \u4e2a\u6587\u4ef6{relaxed_suffix}{suffix}")
            self.status_label.setText(
                f"搜索完成：命中 {len(results)} 个文件{relaxed_suffix}{suffix}")
        else:
            self.status_label.setText(f"搜索完成：没有命中{suffix}")
        if self._name_index_error:
            self.status_label.setText(
                self.status_label.text() + f" · PPT 内容可搜 · 查找文件失败：{self._name_index_error}")
        restored = self._apply_sort_render(keep_selection=self._search_keep_selection)
        if results:
            self.list_head.show()
            if not restored:
                self._select_first(delayed_preview=True)
            self._sync_facet_empty_and_count()
            self._animate_list_in()
            self._kick_history_search(query)
        else:
            self.list_head.hide()
            self._cur = None
            self._clear_detail_load_inflight()
            self.detail_panel.clear_selection()
            self._invalidate_preview_request()
            self._clear_preview_empty()
            self._update_preview_header(None)
            self._set_ops_enabled(False)
            self._show_empty_hint(query)
            if hasattr(self, "_history_hint"):
                self._history_hint.hide()
        pending_key = self._pending_search_key
        self._pending_search_key = None
        if pending_key is not None and pending_key[0] == self._search_seq:
            self._act_search_key(pending_key[1])

    def _animate_list_in(self) -> None:
        """结果出现时列表轻量淡入（#10 calm UI 功能性微动效）。动画结束即移除 effect，
        不留持久 GraphicsEffect 影响流式渲染性能；尊重系统「减弱动态效果」设置。"""
        try:
            from .spotlight import animations_enabled
            if not animations_enabled():
                return
            old = getattr(self, "_list_fade_anim", None)
            if old is not None:
                try:
                    old.stop()  # 停掉上一次（防 <140ms 连续搜索时旧 finished 清掉新 effect）
                except Exception:  # noqa: BLE001
                    pass
            eff = QGraphicsOpacityEffect(self._list_pane)
            self._list_pane.setGraphicsEffect(eff)
            anim = QPropertyAnimation(eff, b"opacity", self)
            anim.setDuration(140)
            anim.setStartValue(0.55)
            anim.setEndValue(1.0)
            # 仅当 effect 仍是本次设置的那个才移除，避免旧回调误清新动画的 effect
            anim.finished.connect(
                lambda e=eff: self._list_pane.setGraphicsEffect(None)
                if self._list_pane.graphicsEffect() is e else None)
            anim.start()
            self._list_fade_anim = anim  # 防 GC
        except Exception:  # noqa: BLE001 动效失败绝不影响结果展示
            try:
                self._list_pane.setGraphicsEffect(None)
            except Exception:  # noqa: BLE001
                pass

    def _recent_files_cached(self, *, force: bool = False) -> list[FileResult] | None:
        now = time.monotonic()
        if (
            not force
            and self._recent_cache is not None
            and (now - self._recent_cache_at) * 1000 < self._RECENT_CACHE_MS
        ):
            return list(self._recent_cache)
        return None

    def _load_recent_files(self, conn_path: str | None) -> list[FileResult]:
        exts = self._enabled_index_exts()
        if conn_path:
            own = db.connect_readonly(conn_path)
            try:
                return list(db.recent_files(own, limit=20, exts=exts))
            finally:
                own.close()
        return list(db.recent_files(self._conn, limit=20, exts=exts))

    def _apply_recent_results(self, recents: list[FileResult]) -> None:
        self.result_list.setEnabled(True)
        self._set_result_refine_enabled(True)
        self._results_raw = list(recents)
        if not self._recent_keep_selection:
            self._cur = None
            self._clear_detail_load_inflight()
            self.detail_panel.clear_selection()
            self._invalidate_preview_request()
        self._showing_recent = True
        if recents:
            self._refresh_facets(keep=self._recent_keep_selection)
            restored = self._apply_sort_render(keep_selection=self._recent_keep_selection)
            self.result_count.setText(f"最近修改 · {len(recents)} 个文件")
            self.list_head.show()
            if not restored:
                self._update_preview_header(None)
                self._set_ops_enabled(False)
            self._sync_facet_empty_and_count()
        else:
            self._cur = None
            self.result_list.clear()
            self.list_head.hide()
            self._update_preview_header(None)
            self._set_ops_enabled(False)
            self._show_start_hint()
        pending_key = self._pending_search_key
        self._pending_search_key = None
        if pending_key is not None and pending_key[0] == self._search_seq:
            self._act_search_key(pending_key[1])

    def _on_recent_files_loaded(self, token: int, payload: object) -> None:
        if self._closing or token != self._recent_load_token:
            return
        if self.search_box.text().strip():
            return
        recents = list(payload or [])
        self._recent_cache = list(recents)
        self._recent_cache_at = time.monotonic()
        self._apply_recent_results(recents)

    def _finish_recent_files_load(self, task, token: int) -> None:
        if task in self._bg_tasks:
            self._bg_tasks.remove(task)
        if self._recent_load_inflight_token == token:
            self._recent_load_inflight_token = None

    def _show_recent(self, *, dashboard_force_refresh: bool = False,
                     recent_force_refresh: bool = False) -> None:
        """空查询保留当前页面；搜索页显示「最近修改」，其余页后台备好结果。"""
        self._clear_search_pending()
        self.query_hint.hide()
        self._recent_keep_selection = self._showing_recent and not self._last_query_text
        self._last_query_text = ""
        if not self._recent_keep_selection:
            self._clear_stale_result_context()
        already_on_recent_dashboard = (
            self._showing_recent
            and getattr(self, "dashboard", None) is not None
            and self._current_page_key() == "dashboard"
        )
        self._showing_recent = True
        if dashboard_force_refresh or not already_on_recent_dashboard:
            if self._current_page_key() in ("", "dashboard"):
                # 启动或停在概览时刷新概览，清空搜索词不把用户带离搜索页。
                self._show_dashboard(force_refresh=dashboard_force_refresh)
            elif getattr(self, "dashboard", None) is not None:
                # 停在搜索/版本/健康页：只后台刷新概览数据，不把用户切走
                self.dashboard.schedule_refresh(force=dashboard_force_refresh)
        recents = self._recent_files_cached(force=recent_force_refresh)
        if recents is not None:
            self._recent_load_token += 1
            self._recent_load_inflight_token = None
            self._apply_recent_results(recents)
            return
        if (
            self._recent_load_inflight_token is not None
            and self._recent_load_inflight_token == self._recent_load_token
        ):
            self.result_count.setText("\u6700\u8fd1\u4fee\u6539 \u00b7 \u52a0\u8f7d\u4e2d...")
            return
        conn_path = _sqlite_file_path(self._conn)
        self._recent_load_token += 1
        token = self._recent_load_token
        if not conn_path:
            recents = self._load_recent_files(conn_path)
            self._recent_cache = list(recents)
            self._recent_cache_at = time.monotonic()
            self._apply_recent_results(recents)
            return
        self.result_count.setText("\u6700\u8fd1\u4fee\u6539 \u00b7 \u52a0\u8f7d\u4e2d...")
        task = BackgroundTask(
            lambda conn_path=conn_path: self._load_recent_files(conn_path),
            "recent-files-load",
        )
        self._recent_load_inflight_token = token
        self._bg_tasks.append(task)
        task.done.connect(lambda payload, token=token: self._on_recent_files_loaded(token, payload))
        task.finished.connect(
            lambda task=task, token=token: self._finish_recent_files_load(task, token))
        task.start()

    def _build_empty_hint(self, parent_layout) -> None:
        """零结果引导面板（默认隐藏，零结果时覆盖结果列表位置）。"""
        self.empty_hint = QWidget()
        self.empty_hint.setObjectName("emptyHint")
        v = QVBoxLayout(self.empty_hint)
        v.setAlignment(Qt.AlignCenter)
        v.setSpacing(11)
        self._empty_icon = QLabel()
        self._empty_icon.setObjectName("emptyIcon")
        self._empty_icon.setAlignment(Qt.AlignCenter)
        self._empty_icon_kind = "search"
        self._set_empty_icon("search")
        v.addWidget(self._empty_icon)
        self._empty_query_label = QLabel("没找到")
        self._empty_query_label.setObjectName("emptyTitle")
        self._empty_query_label.setAlignment(Qt.AlignCenter)
        self._empty_query_label.setWordWrap(True)
        v.addWidget(self._empty_query_label)
        self._empty_tip = QLabel("换个说法试试")
        self._empty_tip.setObjectName("emptyTip")
        self._empty_tip.setAlignment(Qt.AlignCenter)
        v.addWidget(self._empty_tip)
        self._empty_index_status = QLabel("")
        self._empty_index_status.setObjectName("emptyMeta")
        self._empty_index_status.setAlignment(Qt.AlignCenter)
        self._empty_index_status.setWordWrap(True)
        # 可换行的标签在居中布局里会被挤到最窄，「12 页」被拆成两行：给够一行的宽度
        self._empty_index_status.setMinimumWidth(460)
        v.addWidget(self._empty_index_status)
        self._sugg_btns: dict[str, QPushButton] = {}
        for key, text in (
            ("retry", "重试搜索"),
            ("query", "搜这个试试"),
            ("fuzzy", "改用模糊匹配（含联想）"),  # 精确模式下零结果时最可能的出路，放最前
            ("unquote", "去掉引号再搜"),
            ("fewer", "只用第一个词"),
            ("allmode", "恢复全部范围"),
            ("filename", "改搜文件名"),
        ):
            b = QPushButton(text)
            b.setObjectName("suggBtn")
            b.clicked.connect(lambda _=False, k=key: self._apply_suggestion(k))
            v.addWidget(b, 0, Qt.AlignCenter)
            self._sugg_btns[key] = b
        self._clear_facet_btn = QPushButton("清除全部筛选")
        self._clear_facet_btn.setObjectName("suggBtn")
        self._clear_facet_btn.clicked.connect(lambda: self.facet_panel._clear_all())
        self._clear_facet_btn.hide()
        v.addWidget(self._clear_facet_btn, 0, Qt.AlignCenter)
        # 次要出口横排成文字按钮，不与上面的「改搜文件名」等主建议抢视线
        diag_row = QHBoxLayout()
        diag_row.setSpacing(4)
        diag_row.addStretch(1)
        self._diagnose_btn = QPushButton("查看健康诊断")
        self._diagnose_btn.setObjectName("ghost")
        self._diagnose_btn.setToolTip("查看索引库、扫描范围、数据目录和 PowerPoint 状态")
        self._diagnose_btn.clicked.connect(self._open_health_diagnostics)
        diag_row.addWidget(self._diagnose_btn)
        self._health_center_btn = QPushButton("给整个库做次体检")
        self._health_center_btn.setObjectName("ghost")
        self._health_center_btn.setToolTip("扫描重复 / 僵尸冷文件 / 终版诅咒 / 解析失败，并一键回收重复占用")
        self._health_center_btn.clicked.connect(self._open_health_center)
        diag_row.addWidget(self._health_center_btn)
        diag_row.addStretch(1)
        v.addLayout(diag_row)
        self.empty_hint.hide()
        parent_layout.addWidget(self.empty_hint, 1)

    def _set_empty_icon(self, kind: str) -> None:
        """Use font-independent vector icons for empty and indexing states."""
        self._empty_icon_kind = "folder" if kind == "folder" else "search"
        factory = _icon_folder if self._empty_icon_kind == "folder" else _icon_search
        icon = factory(self._tok["accd"], 34)
        self._empty_icon.setText("")
        self._empty_icon.setPixmap(icon.pixmap(34, 34))

    def _index_status_text(self) -> str:
        try:
            s = self._index_status_stats_cached()
        except Exception:  # noqa: BLE001
            return f"\u7d22\u5f15\u72b6\u6001\uff1a\u8bfb\u53d6\u5931\u8d25 \u00b7 \u5f53\u524d\u8303\u56f4\uff1a{mode_label(self._mode_key())}"
        return self._index_status_text_from_stats(s, self._mode_key())

    def _index_status_text_from_stats(self, stats: dict, mode_key: str) -> str:
        if self._name_index_error:
            return f"PPT 内容可搜 · 查找文件失败：{self._name_index_error}"
        try:
            files = int(stats.get("file_count", 0))
            pages = int(stats.get("page_count", 0))
        except Exception:  # noqa: BLE001
            return f"\u7d22\u5f15\u72b6\u6001\uff1a\u8bfb\u53d6\u5931\u8d25 \u00b7 \u5f53\u524d\u8303\u56f4\uff1a{mode_label(mode_key)}"
        scanning = self._indexer is not None and self._indexer.isRunning()
        if files <= 0:
            state = "\u6b63\u5728\u626b\u63cf \u00b7 \u7d22\u5f15\u5e93\u4e3a\u7a7a" if scanning else "\u7d22\u5f15\u5e93\u4e3a\u7a7a"
            return f"\u7d22\u5f15\u72b6\u6001\uff1a{state} \u00b7 \u5f53\u524d\u8303\u56f4\uff1a{mode_label(mode_key)}"
        state = "\u6b63\u5728\u626b\u63cf" if scanning else "\u7d22\u5f15\u5c31\u7eea"
        return f"\u7d22\u5f15\u72b6\u6001\uff1a{state} \u00b7 \u5df2\u7d22\u5f15 {files} \u4e2a\u6587\u4ef6 / {pages} \u9875 \u00b7 \u5f53\u524d\u8303\u56f4\uff1a{mode_label(mode_key)}"

    def _index_status_cache_hit(self) -> dict | None:
        now = time.monotonic()
        if (
            self._index_status_cache is not None
            and (now - self._index_status_cache_at) * 1000 < self._INDEX_STATUS_CACHE_MS
        ):
            return dict(self._index_status_cache)
        return None

    def _index_status_stats_cached(self, *, force: bool = False) -> dict:
        now = time.monotonic()
        if (
            not force
            and self._index_status_cache is not None
            and (now - self._index_status_cache_at) * 1000 < self._INDEX_STATUS_CACHE_MS
        ):
            return dict(self._index_status_cache)
        s = dict(db.stats(self._conn, exts=self._enabled_index_exts()))
        self._index_status_cache = dict(s)
        self._index_status_cache_at = now
        return s

    def _set_empty_index_status_async(self) -> None:
        mode_key = self._mode_key()
        cached = self._index_status_cache_hit()
        if cached is not None:
            self._empty_status_token += 1
            self._empty_status_inflight_token = None
            self._empty_status_inflight_mode = None
            self._empty_index_status.setText(self._index_status_text_from_stats(cached, mode_key))
            return
        if (
            self._empty_status_inflight_token is not None
            and self._empty_status_inflight_token == self._empty_status_token
            and self._empty_status_inflight_mode == mode_key
        ):
            self._empty_index_status.setText(f"\u7d22\u5f15\u72b6\u6001\uff1a\u8bfb\u53d6\u4e2d... \u00b7 \u5f53\u524d\u8303\u56f4\uff1a{mode_label(mode_key)}")
            return
        self._empty_status_token += 1
        token = self._empty_status_token
        self._empty_index_status.setText(f"\u7d22\u5f15\u72b6\u6001\uff1a\u8bfb\u53d6\u4e2d... \u00b7 \u5f53\u524d\u8303\u56f4\uff1a{mode_label(mode_key)}")
        conn_path = _sqlite_file_path(self._conn)
        if not conn_path:
            try:
                stats = self._load_status_stats(conn_path)
            except Exception:  # noqa: BLE001
                self._on_empty_index_status_loaded(token, mode_key, None)
                return
            self._on_empty_index_status_loaded(token, mode_key, stats)
            return
        task = BackgroundTask(
            lambda conn_path=conn_path: self._load_status_stats(conn_path),
            "empty-index-status-refresh",
        )
        self._empty_status_inflight_token = token
        self._empty_status_inflight_mode = mode_key
        self._bg_tasks.append(task)
        task.done.connect(
            lambda payload, token=token, mode_key=mode_key:
                self._on_empty_index_status_loaded(token, mode_key, payload)
        )
        task.finished.connect(
            lambda task=task, token=token: self._finish_empty_index_status(task, token))
        task.start()

    def _finish_empty_index_status(self, task, token: int) -> None:
        if task in self._bg_tasks:
            self._bg_tasks.remove(task)
        if self._empty_status_inflight_token == token:
            self._empty_status_inflight_token = None
            self._empty_status_inflight_mode = None

    def _on_empty_index_status_loaded(self, token: int, mode_key: str, payload: object) -> None:
        if self._closing or token != self._empty_status_token:
            return
        if self._mode_key() != mode_key:
            return
        if not isinstance(payload, dict):
            self._empty_index_status.setText(f"\u7d22\u5f15\u72b6\u6001\uff1a\u8bfb\u53d6\u5931\u8d25 \u00b7 \u5f53\u524d\u8303\u56f4\uff1a{mode_label(mode_key)}")
            return
        self._index_status_cache = dict(payload)
        self._index_status_cache_at = time.monotonic()
        self._empty_index_status.setText(self._index_status_text_from_stats(payload, mode_key))

    def _show_search_error(self, reason: str) -> None:
        """搜索没有完成，不发起同库的建议查询，也不把故障显示成零命中。"""
        self.result_list.hide()
        self._set_empty_icon("search")
        self._empty_query_label.setText("搜索未完成")
        self._empty_tip.setText(reason)
        self._empty_index_status.clear()
        for key, btn in self._sugg_btns.items():
            btn.setVisible(key == "retry")
        self._clear_facet_btn.hide()
        self.empty_hint.show()
        self._set_preview_visible(False)

    def _show_empty_hint(self, query: str) -> None:
        """零结果引导：让出列表位置，给「没找到 + 可点建议」。"""
        self.result_list.hide()
        self._set_empty_icon("search")
        self._empty_tip.setText("换个说法试试")
        self._empty_query_label.setText(f"\u6ca1\u627e\u5230\u300c{query}\u300d")
        if self._all_files_scope() and namestore.peek_header() is None:
            self._empty_query_label.setText(f"正在查找文件：「{query}」暂未找到")
            self._empty_tip.setText("查找文件还没完成，结果可能不完整；完成后会自动刷新，不影响你同时搜索")
        self._set_empty_index_status_async()
        sugg = suggestion_keys(query, self._mode_key(), exact_match=self._exact_match())
        for key, btn in self._sugg_btns.items():
            btn.setVisible(key in sugg)
        self._sugg_btns["query"].hide()
        self._clear_facet_btn.hide()
        self.empty_hint.show()
        self._set_preview_visible(False)
        self._set_empty_query_suggestion_async(query)

    def _show_start_hint(self) -> None:
        """还没有最近文件（刚装 / 还在建索引）时的起步引导，
        复用 emptyHint 容器但隐藏建议按钮。
        """
        self.result_list.hide()
        self._set_empty_icon("folder")
        self._empty_query_label.setText("\u8fd8\u5728\u6574\u7406\u4f60\u7684 PPT...")
        self._empty_tip.setText("索引好后这里会列出最近文件；现在就能在上方搜索框直接搜你写过的字")
        self._set_empty_index_status_async()
        self._empty_suggest_token += 1
        self._empty_suggest_inflight_token = None
        self._empty_query_suggestion = ""
        for btn in self._sugg_btns.values():
            btn.hide()
        self._clear_facet_btn.hide()
        self.empty_hint.show()
        self._set_preview_visible(False)

    def _set_preview_visible(self, visible: bool) -> None:
        """没有结果时右侧整块预览（空框 + 一排灰按钮）没有意义：收起，让空状态占满。"""
        panel = getattr(self, "_preview_panel", None)
        if panel is not None and panel.isHidden() == visible:
            panel.setVisible(visible)

    def _hide_empty_hint(self, *, invalidate_status: bool = True) -> None:
        if getattr(self, "empty_hint", None) is not None:
            if invalidate_status:
                self._empty_status_token += 1
                self._empty_status_inflight_token = None
                self._empty_status_inflight_mode = None
                self._empty_suggest_token += 1
                self._empty_suggest_inflight_token = None
                self._empty_query_suggestion = ""
            self.empty_hint.hide()
            self.result_list.show()
            self._set_preview_visible(True)

    def _apply_suggestion(self, key: str) -> None:
        if key == "retry":
            self._do_search()
            return
        q = self.search_box.text()
        search_started = False
        if key == "query":
            if self._empty_query_suggestion:
                self.search_box.setText(self._empty_query_suggestion)
        elif key == "unquote":
            for ch in ('"', "\u201c", "\u201d"):
                q = q.replace(ch, "")
            self.search_box.setText(q)
        elif key == "fewer":
            parts = q.split()
            if parts:
                self.search_box.setText(parts[0])
        elif key == "filename":
            old_index = self.mode.currentIndex()
            self.mode.setCurrentIndex(1)
            search_started = self.mode.currentIndex() != old_index
        elif key == "allmode":
            old_index = self.mode.currentIndex()
            self.mode.setCurrentIndex(0)
            search_started = self.mode.currentIndex() != old_index
        elif key == "fuzzy":
            search_started = self._exact_match()
            self.match_mode_combo.setCurrentIndex(0)  # 切换本身会重搜
        if not search_started:
            self._do_search()

    def _load_query_suggestions(self, conn_path: str | None, query: str) -> list[str]:
        if conn_path:
            conn = db.connect_readonly(conn_path)
            try:
                return search_mod.suggest_queries(conn, query, limit=1)
            finally:
                conn.close()
        return search_mod.suggest_queries(self._conn, query, limit=1)

    def _set_empty_query_suggestion_async(self, query: str) -> None:
        self._empty_suggest_token += 1
        token = self._empty_suggest_token
        self._empty_suggest_inflight_token = token
        self._empty_query_suggestion = ""
        conn_path = _sqlite_file_path(self._conn)
        if not conn_path:
            try:
                suggestions = self._load_query_suggestions(conn_path, query)
            except Exception:  # noqa: BLE001
                suggestions = []
            self._on_empty_query_suggestion_loaded(token, query, suggestions)
            return
        task = BackgroundTask(
            lambda conn_path=conn_path, query=query: self._load_query_suggestions(conn_path, query),
            "empty-query-suggest",
        )
        self._bg_tasks.append(task)
        task.done.connect(
            lambda payload, token=token, query=query:
                self._on_empty_query_suggestion_loaded(token, query, payload)
        )
        task.finished.connect(
            lambda task=task, token=token: self._finish_empty_query_suggestion(task, token))
        task.start()

    def _finish_empty_query_suggestion(self, task, token: int) -> None:
        if task in self._bg_tasks:
            self._bg_tasks.remove(task)
        if self._empty_suggest_inflight_token == token:
            self._empty_suggest_inflight_token = None

    def _on_empty_query_suggestion_loaded(self, token: int, query: str, payload: object) -> None:
        if self._closing or token != self._empty_suggest_token:
            return
        if self.empty_hint.isHidden() or self.search_box.text() != query:
            return
        suggestions = payload if isinstance(payload, list) else []
        if not suggestions:
            self._sugg_btns["query"].hide()
            return
        suggestion = str(suggestions[0]).strip()
        if not suggestion:
            self._sugg_btns["query"].hide()
            return
        self._empty_query_suggestion = suggestion
        btn = self._sugg_btns["query"]
        shown = _elide_middle(suggestion, 18)
        btn.setText(f"搜「{shown}」")
        btn.setToolTip(f"把搜索词改成：{suggestion}")
        btn.show()

    def _open_settings_from_button(self) -> None:
        # 有新版本时，「设置」先给一个小菜单：第一项就是这个版本的更新（同 AI Hub 的设置菜单）
        upd = getattr(self, "_updater", None)
        pending = upd.pending_version() if upd is not None and hasattr(upd, "pending_version") else ""
        if pending:
            menu = QMenu(self)
            act_update = menu.addAction(_icons.icon("update", self._tok["acc"], 16), f"有新版本 v{pending}，查看更新")
            act_update.triggered.connect(self._open_update_center)
            act_settings = menu.addAction(_icons.icon("settings", self._tok["ink3"], 16), "打开设置")
            act_settings.triggered.connect(self._open_settings_dialog_now)
            btn = self.rail_settings_btn
            menu.exec(btn.mapToGlobal(btn.rect().topRight()))
            return
        self._open_settings_dialog_now()

    def _open_settings_dialog_now(self) -> None:
        cb = self._open_settings_cb
        if callable(cb):
            cb()
            return
        self._open_health_diagnostics()

    def _open_health_diagnostics(self) -> None:
        """零结果 / 异常态的一键排查入口：打开设置并定位到健康诊断页。"""
        from .settings_dialog import SettingsDialog

        for dlg in list(self._settings_dialogs):
            try:
                if getattr(dlg, "_closing", False) or not dlg.isVisible():
                    self._settings_dialogs.remove(dlg)
                    continue
                dlg.show_tab("健康诊断")
                dlg.raise_()
                dlg.activateWindow()
                return
            except RuntimeError:
                self._settings_dialogs.remove(dlg)
        dlg = SettingsDialog(
            self._version_backend,
            self,
            on_rescan=self._request_full_rescan,
            on_feature_change=self._feature_change_cb,
        )
        dlg.show_tab("健康诊断")
        self._settings_dialogs.append(dlg)
        dlg.destroyed.connect(lambda _=None, d=dlg: self._settings_dialogs.remove(d) if d in self._settings_dialogs else None)
        dlg.show()
        dlg.raise_()
        dlg.activateWindow()

    def open_settings_page(self, page: str) -> None:
        """打开设置窗口并定位到指定分类（托盘、截图窗的「快捷键」入口走这里）。"""
        # 此前漏了这行导入：没有已开的设置窗时，托盘「快捷键」直接 NameError、点了没反应
        from .settings_dialog import SettingsDialog

        for dlg in list(self._settings_dialogs):
            try:
                if dlg.isVisible():
                    dlg.show_tab(page)
                    dlg.raise_()
                    dlg.activateWindow()
                    return
            except RuntimeError:
                self._settings_dialogs.remove(dlg)
        dlg = SettingsDialog(
            self._version_backend, self,
            on_rescan=self._request_full_rescan,
            on_feature_change=self._feature_change_cb,
        )
        dlg.show_tab(page)
        self._settings_dialogs.append(dlg)
        dlg.destroyed.connect(lambda _=None, d=dlg: self._settings_dialogs.remove(d) if d in self._settings_dialogs else None)
        dlg.show()
        dlg.raise_()
        dlg.activateWindow()

    def _health_db_path(self) -> str:
        return _sqlite_file_path(self._conn) or self._db_path

    def _recycle_health_paths_and_sync_index(self, paths: list[str]) -> dict:
        from .. import health

        res = dict(health.recycle_paths(paths) or {})
        recycled_paths = [
            str(p) for p in (res.get("recycled_paths") or [])
            if p
        ]
        deleted = 0
        if recycled_paths:
            conn = db.connect(self._health_db_path())
            try:
                for path in recycled_paths:
                    if db.get_file_by_path(conn, path) is not None:
                        deleted += 1
                    db.delete_file(conn, path)
                conn.commit()
            except Exception as exc:  # noqa: BLE001 索引同步失败不能影响回收站可撤销语义
                res["index_error"] = f"{type(exc).__name__}: {exc}"
            finally:
                conn.close()
        res["index_deleted"] = deleted
        return res

    def _after_health_recycle(self, result: object) -> None:
        if self._closing or not isinstance(result, dict):
            return
        try:
            deleted = int(result.get("index_deleted", 0) or 0)
        except (TypeError, ValueError):
            deleted = 0
        if result.get("index_error"):
            self._toast("文件已进回收站，但索引同步失败；稍后全量扫描会自动修正")
        if deleted <= 0:
            return
        self._index_status_cache = None
        self._recent_cache = None
        self._recent_cache_at = 0.0
        self._refresh_status({"indexed": 0, "deleted": deleted})
        if self.search_box.text().strip():
            self._refresh_search_passive()  # 人在健康页清理：不许被拽回搜索页
        elif self._showing_recent:
            self._show_recent(dashboard_force_refresh=True, recent_force_refresh=True)
        elif getattr(self, "dashboard", None) is not None:
            schedule = getattr(self.dashboard, "schedule_refresh", None)
            if callable(schedule):
                schedule(force=True)

    def _locate_health_item(self, path: str, name: str) -> None:
        """体检条目点击定位：切搜索页 + 仅文件名模式 + 按去扩展名的文件名搜索
        （走正常搜索链，结果首条自动选中即预览）。健康页 embedded 时由 HealthWindow 鸭子类型回调。"""
        if path:
            # 重复组里全是同名文件：必须按完整路径选中，按文件名搜默认第一条会定位到别的副本
            self.preview_path_in_search(path)
            return
        base = os.path.splitext((name or os.path.basename(path or "")).strip())[0].strip()
        if not base:
            return
        self._switch_page("search")
        self.search_box.setText(base)
        if self.mode.currentIndex() != 1:
            self.mode.setCurrentIndex(1)  # currentIndexChanged → _do_search（此时文本已就位）
        else:
            self._do_search()

    def _open_health_center(self) -> None:
        """打开「库体检中心」：切到健康页（懒加载嵌入 HealthWindow；进入即重新体检）。
        原 _health_windows 独立窗管理随主区页面化退役。"""
        self._switch_page("health")

    def _open_slim_window(self, path: str | None = None) -> None:
        if self._block_if_search_pending():
            return
        if self._block_if_file_op_active():
            return
        target = path or (self._cur.path if self._cur is not None else "")
        if not target:
            return
        if not str(target).lower().endswith(".pptx"):
            self._toast("PPT 瘦身目前只支持 .pptx 文件")
            return
        target = os.path.abspath(str(target))
        if self._activate_existing_slim_window(target):
            return

        # A stale OneDrive/network path can make even exists() block for many
        # seconds.  Keep the probe off the GUI thread and cap it to one at a
        # time so repeated clicks cannot occupy every background lane.
        if getattr(self, "_slim_open_pending", ""):
            self._toast("正在检查 PPT 文件，请稍候…")
            return
        self._slim_open_pending = target

        def _after_exists(exists: object) -> None:
            if getattr(self, "_slim_open_pending", "") == target:
                self._slim_open_pending = ""
            if not exists:
                self._toast("文件已移动、离线或无权限，无法瘦身")
                return
            self._show_slim_window(target)

        if not self._run_bg(
            lambda target=target: os.path.exists(target),
            _after_exists,
            "ppt-slim-open",
        ):
            self._slim_open_pending = ""

    def _activate_existing_slim_window(self, target: str) -> bool:
        wins = getattr(self, "_slim_windows", None)
        if wins is None:
            return False
        norm = os.path.normcase(os.path.abspath(target))
        for w in list(wins):
            try:
                if getattr(w, "_closing", False) or not w.isVisible():
                    wins.remove(w)
                    continue
                if os.path.normcase(os.path.abspath(getattr(w, "_path", ""))) == norm:
                    w.raise_()
                    w.activateWindow()
                    return True
            except RuntimeError:
                if w in wins:
                    wins.remove(w)
        return False

    def _show_slim_window(self, target: str) -> None:
        if self._closing or self._activate_existing_slim_window(target):
            return
        from .slim_window import SlimWindow

        wins = getattr(self, "_slim_windows", None)
        if wins is None:
            wins = []
            self._slim_windows = wins
        win = SlimWindow(self._tok, target, self)
        wins.append(win)
        win.destroyed.connect(lambda _=None, w=win: wins.remove(w) if w in wins else None)
        win.show()
        win.raise_()
        win.activateWindow()

    def _after_slim_created(self, result: object) -> None:
        output_path = getattr(result, "output_path", "")
        if output_path:
            self._toast(f"已生成瘦身副本：{os.path.basename(output_path)}")

    def _open_version_window_for(self, *, path: str | None = None, query: str | None = None):
        """切到版本页，并按需对嵌入实例定位到某文件 / 直接跨版本搜某词（D3 / D6）。
        托盘「版本管理…」仍开独立 VersionWindow，与此页并存。"""
        if self._version_mgr is None:
            return
        if not self._ensure_version_page():
            return
        win = self._version_page_win
        self._switch_page("version")
        if query:
            fn = getattr(win, "search_history", None)
            if callable(fn):
                fn(query)
        elif path:
            fn = getattr(win, "focus_doc", None)
            if callable(fn):
                fn(path)

    def _kick_history_search(self, query: str) -> None:
        """用户停顿后再补搜历史，避免与主搜收口、排序和首屏预览争 CPU。"""
        if not hasattr(self, "_history_hint"):
            return
        self._history_hint.hide()
        self._history_hint_query = ""
        vm = self._version_mgr
        q = (query or "").strip()
        # 历史版本 FTS 只保存归一化 token、没有保留大小写原文，无法可靠二次验证；
        # 区分大小写 / 精确匹配（整词）时宁可不显示历史提示，也不混入语义不一致的假命中。
        if self.case_sensitive_btn.isChecked() or self._exact_match():
            self._history_hint_pending_query = ""
            return
        if vm is None or len(q) < 2 or not _backend_supports(vm, "search_history_details"):
            self._history_hint_pending_query = ""
            return
        self._history_hint_pending_query = q
        self._history_hint_timer.setInterval(self._HISTORY_HINT_DELAY_MS)
        self._history_hint_timer.start()

    def _run_history_hint_search(self) -> None:
        q = self._history_hint_pending_query
        self._history_hint_pending_query = ""
        vm = self._version_mgr
        if (
            self._closing
            or vm is None
            or not q
            or q != self.search_box.text().strip()
            or self._search_pending_req is not None
            or self.case_sensitive_btn.isChecked()
            or self._exact_match()
        ):
            return
        seq = self._search_seq
        task = BackgroundTask(lambda: vm.search_history_details(q, limit=200), "history-hint-search")
        self._bg_tasks.append(task)
        task.done.connect(lambda result, q=q, seq=seq: self._on_history_hint(seq, q, result))
        task.finished.connect(
            lambda task=task: self._bg_tasks.remove(task) if task in self._bg_tasks else None)
        task.start()

    def _on_history_hint(self, seq: int, query: str, result: object) -> None:
        if self._closing or seq != self._search_seq:
            return
        if query != self.search_box.text().strip():
            return
        total = int(result.get("total", 0)) if isinstance(result, dict) else 0
        if total <= 0:
            self._history_hint.hide()
            self._history_hint_query = ""
            return
        self._history_hint_query = query
        self._history_hint.setText(
            f"\U0001F4DC 历史版本里另有 {total} 处命中「{query}」 · 点击在版本管理中查看 →")
        self._history_hint.show()

    def _open_history_hint(self) -> None:
        q = self._history_hint_query
        if q:
            self._open_version_window_for(query=q)

    def _welcome_rescan(self) -> None:
        """欢迎层磁盘不足条的「清理后重新扫描」：关欢迎层，直接发起后台全量重扫。"""
        self._dismiss_welcome()
        if self._request_full_rescan():
            self._toast("正在重新扫描…")

    def _request_full_rescan(self) -> bool:
        """健康诊断里的「重新扫描全盘」入口：只发起后台索引，不阻塞设置对话框。"""
        return self._start_indexing(None, None)

    def _sort_key(self) -> str:
        return _SORT_LABELS.get(self.sort_combo.currentText(), "relevance")

    def _sort_keys(self) -> tuple[str, ...]:
        primary = self._sort_key()
        secondary = _SORT_LABELS.get(self.sort_secondary.currentText())
        return tuple(dict.fromkeys(k for k in (primary, secondary) if k))

    def _apply_sort_render(self, *, keep_selection: bool = False) -> bool:
        state = None
        if keep_selection and self._cur is not None:
            hits = self._cur.hits or []
            hit_page = hits[self._hit_idx].page_no if 0 <= self._hit_idx < len(hits) else None
            state = (self._cur.path, hit_page, self._view_page, self._zoom, self._preview_direction)
        base = self._results_raw
        if self._facet_filters:
            base = facet_filter(base, self._facet_filters, datetime.datetime.now().timestamp())
        self._results = _sort_results(
            base, self._sort_keys(), descending=self.sort_desc_btn.isChecked())
        self._browse_restore_state = state
        try:
            self._render_results(self._results)
            restored = bool(state and self._select_path(state[0]))
            if restored and self._suppress_select_preview:
                self._schedule_auto_preview(self._search_seq)
            return restored
        finally:
            self._browse_restore_state = None

    def _on_sort_direction_changed(self, descending: bool) -> None:
        self.sort_desc_btn.setText("↑" if descending else "↓")
        self._on_sort_changed()

    def _on_sort_changed(self) -> None:
        self._restore_search_focus()
        if self._search_pending_req is not None:
            self._sort_refresh_pending = True
            return
        # Backend must see the requested order before truncating to 200.  The
        # old UI-only re-sort could never surface a globally largest/earliest
        # match that relevance had already cut off at row 201.
        if self.search_box.text().strip() and self._search_worker is not None:
            self._do_search()
            return
        if self._results_raw:
            self._cancel_auto_preview()
            restored = self._apply_sort_render(keep_selection=True)
            self._sync_facet_empty_and_count()
            if self._results:
                if not restored:
                    self._select_first(delayed_preview=True)

    # 只同步创建首屏结果卡片；其余结果在滚到底部或点击“继续显示”时分批物化。
    # 这样排序/筛选不再销毁并重建数百个 QWidget；结果卡保持纯文本，不派发图片任务。
    _RENDER_FIRST = 12
    _RENDER_CHUNK = 12
    _HIT_NAV_MAX = 12
    _PREVIEW_MIN_EDGE = 1920
    _PREVIEW_MAX_EDGE = 2560
    _PREFETCH_EDGE = 1920
    _PRIORITY_RIGHT_PREVIEW = 0
    _PRIORITY_NEIGHBOR_PREFETCH = 220
    # Render a short contiguous runway while the already-open, proven-owned
    # PowerPoint session is cheap to reuse.  Three full-resolution exports avoid
    # a ~2s COM cold start on the next several wheel turns without ever showing
    # a lower-resolution placeholder.
    # The worker remains serial and checks for a real preview between pages, so
    # this does not raise concurrency.
    _NEIGHBOR_PREFETCH_MAX = 3

    def _render_results(self, results: list[FileResult]) -> None:
        self.result_list.setEnabled(True)
        self._set_result_refine_enabled(True)
        if not self._showing_recent:
            self._recent_load_token += 1
        self._hide_empty_hint(invalidate_status=bool(results))
        self._render_more_item = None
        self.result_list.clear()
        # 新查询复位版本组；恢复浏览位置时保留展开的组。
        self._group_primary_item = {}
        self._group_member_items = {}
        self._group_others = {}
        # 同词重搜/排序/换肤保留展开状态，才能恢复当前选中的历史版本。
        if self._browse_restore_state is None:
            self._expanded_groups = set()
        self._render_gen += 1  # 作废上一批仍在流入的分批渲染
        hlcss = theme.highlight_css(self._theme)
        plan = self._build_render_plan(results)
        self._render_plan = plan
        self._render_plan_hlcss = hlcss
        self._render_plan_pos = self._flush_plan(
            plan, 0, self._RENDER_FIRST, hlcss)  # 只物化首屏，后续按滚动/点击加载
        self._add_load_more_item()

    def _remove_load_more_item(self) -> None:
        item = self._render_more_item
        self._render_more_item = None
        if item is None:
            return
        row = self.result_list.row(item)
        if row < 0:
            return
        widget = self.result_list.itemWidget(item)
        self.result_list.takeItem(row)
        if widget is not None:
            widget.deleteLater()

    def _add_load_more_item(self) -> None:
        self._remove_load_more_item()
        remaining = len(self._render_plan) - self._render_plan_pos
        if remaining <= 0:
            return
        item = QListWidgetItem()
        item.setData(Qt.UserRole, None)
        item.setFlags(Qt.ItemIsEnabled)
        button = QPushButton(f"继续显示 · 还剩 {remaining} 条")
        button.setObjectName("loadMoreResults")
        button.setToolTip("只在需要时创建更多结果卡片，避免后台无意义占用 CPU")
        button.clicked.connect(self._load_more_results)
        item.setSizeHint(button.sizeHint())
        self.result_list.addItem(item)
        self.result_list.setItemWidget(item, button)
        self._render_more_item = item

    def _load_more_results(self) -> None:
        if self._closing or self._render_plan_pos >= len(self._render_plan):
            return
        gen = self._render_gen
        self._remove_load_more_item()
        if gen != self._render_gen:
            return
        self._render_plan_pos = self._flush_plan(
            self._render_plan,
            self._render_plan_pos,
            self._render_plan_pos + self._RENDER_CHUNK,
            self._render_plan_hlcss,
        )
        self._add_load_more_item()

    def _load_more_if_near_bottom(self) -> None:
        if self._render_more_item is None or self._closing:
            return
        bar = self.result_list.verticalScrollBar()
        if bar.maximum() <= 0 or bar.value() >= max(0, bar.maximum() - 2):
            self._load_more_results()

    def _build_render_plan(self, results: list[FileResult]) -> list:
        """把结果摊平成线性渲染计划：('h', 标题)=分组头 / ('i', idx, r, ginfo)=结果条目。"""
        plan: list = []
        if self._should_group_by_time():
            now_ts = datetime.datetime.now().timestamp()
            idx = 0
            for label, items in group_by_time(results, now_ts):
                plan.append(("h", f"{label} · {len(items)}"))
                for r in items:
                    plan.append(("i", idx, r, None))
                    idx += 1
        elif self._sort_key() == "relevance":
            # 相关度默认视图：同一版本组（search 已把同组排成相邻）折叠为一条组主卡 + 可展开历史版本
            self._plan_with_version_folding(plan, results)
        else:
            for i, r in enumerate(results):
                plan.append(("i", i, r, None))
        return plan

    def _plan_with_version_folding(self, plan: list, results: list[FileResult]) -> None:
        """把连续同 group_id（>1 成员）折叠：只放 is_latest 那条组主卡（带历史版本数），
        已展开的组额外放出其它成员（成员行）。单文件 / 无组照常逐条放。idx 始终是
        该结果在 self._results 的真实下标（_on_select 依赖 UserRole→self._results[idx]）。"""
        self._group_others = {}
        n = len(results)
        i = 0
        while i < n:
            gid = results[i].group_id
            if gid is None:
                plan.append(("i", i, results[i], None))
                i += 1
                continue
            run = []  # (idx, result) 同组相邻成员
            while i < n and results[i].group_id == gid:
                run.append((i, results[i]))
                i += 1
            if len(run) <= 1:
                plan.append(("i", run[0][0], run[0][1], None))
                continue
            primary = next((p for p in run if p[1].is_latest), run[0])
            others = [p for p in run if p[0] != primary[0]]
            others.sort(key=lambda p: p[1].mtime, reverse=True)  # 历史版本按修改时间新→旧
            self._group_others[gid] = others
            expanded = gid in self._expanded_groups
            plan.append(("i", primary[0], primary[1],
                         {"gid": gid, "count": len(others), "expanded": expanded}))
            if expanded:
                for oidx, orr in others:
                    plan.append(("i", oidx, orr, {"member": True, "gid": gid}))

    def _flush_plan(self, plan: list, start: int, end: int, hlcss: str) -> int:
        """渲染 plan[start:end]，返回实际渲染到的位置（供续批）。"""
        for entry in plan[start:end]:
            if entry[0] == "h":
                self._add_section_header(entry[1])
            else:
                _, idx, r, ginfo = entry
                if ginfo and ginfo.get("member"):
                    gid = ginfo["gid"]
                    # 分批渲染期间折叠/重新展开后，不复活成员，也不重复插入。
                    if (gid not in self._expanded_groups
                            or any(item.data(Qt.UserRole) == idx
                                   for item in self._group_member_items.get(gid, []))):
                        continue
                self._add_result_item(idx, r, hlcss, ginfo)
        return min(end, len(plan))

    def _should_group_by_time(self) -> bool:
        """时间分组只在「时间序」下生效：按最近修改排序，或空查询的默认视图。"""
        key = self._sort_key()
        if key == "recent":
            return True
        return self._showing_recent and key == "relevance"

    def _add_result_item(self, idx: int, r: FileResult, hlcss: str, ginfo: dict | None = None) -> None:
        item = QListWidgetItem()
        item.setData(Qt.UserRole, idx)
        item.setToolTip(r.path)
        w = ResultItem(
            r,
            self._tok,
            hlcss,
            ginfo=ginfo,
            on_toggle_group=self._toggle_version_group,
            on_select=lambda item=item: self._focus_result_item(item),
        )
        item.setSizeHint(w.sizeHint())
        self.result_list.addItem(item)
        self.result_list.setItemWidget(item, w)
        w.activated.connect(lambda item=item: self._activate_result_item(item))
        if ginfo and ginfo.get("count"):
            self._group_primary_item[ginfo["gid"]] = item  # 记录组主卡列表项，供就地展开定位
        elif ginfo and ginfo.get("member"):
            self._group_member_items.setdefault(ginfo["gid"], []).append(item)

    def _focus_result_item(self, item: QListWidgetItem) -> None:
        self.result_list.setCurrentItem(item)
        self.result_list.setFocus(Qt.MouseFocusReason)

    def _toggle_version_group(self, gid: int) -> None:
        """点「N 个历史版本」：就地展开/折叠，不重渲染整表（保留选中/滚动/预览不闪）。"""
        if gid is None or self._group_primary_item.get(gid) is None:
            return
        if gid in self._expanded_groups:
            self._collapse_version_group(gid)
        else:
            self._expand_version_group(gid)
        w = self.result_list.itemWidget(self._group_primary_item[gid])
        if isinstance(w, ResultItem):
            w.set_version_expanded(gid in self._expanded_groups,
                                   len(self._group_others.get(gid) or []))

    def _expand_version_group(self, gid: int) -> None:
        primary_item = self._group_primary_item.get(gid)
        others = self._group_others.get(gid) or []
        base = self.result_list.row(primary_item) if primary_item is not None else -1
        if base < 0 or not others:
            return
        hlcss = theme.highlight_css(self._theme)
        inserted = []
        for k, (oidx, orr) in enumerate(others):
            item = QListWidgetItem()
            item.setData(Qt.UserRole, oidx)
            item.setToolTip(orr.path)
            w = ResultItem(
                orr,
                self._tok,
                hlcss,
                ginfo={"member": True, "gid": gid},
                on_select=lambda item=item: self._focus_result_item(item),
            )
            item.setSizeHint(w.sizeHint())
            self.result_list.insertItem(base + 1 + k, item)
            self.result_list.setItemWidget(item, w)
            w.activated.connect(lambda item=item: self._activate_result_item(item))
            # 成员是用户主动展开看的，直接请求缩略图（不受首屏 THUMB_FIRST 门限限制）
            inserted.append(item)
        self._group_member_items[gid] = inserted
        self._expanded_groups.add(gid)

    def _collapse_version_group(self, gid: int) -> None:
        members = self._group_member_items.pop(gid, [])
        cur_in_group = self.result_list.currentItem() in members
        for item in members:
            row = self.result_list.row(item)
            if row >= 0:
                w = self.result_list.itemWidget(item)
                self.result_list.takeItem(row)
                if w is not None:
                    w.deleteLater()
        self._expanded_groups.discard(gid)
        if cur_in_group:  # 选中的是被折叠的历史版本 → 选回组主卡，避免选中态丢失
            pi = self._group_primary_item.get(gid)
            if pi is not None:
                self.result_list.setCurrentItem(pi)

    def _add_section_header(self, label: str) -> None:
        item = QListWidgetItem()
        item.setData(Qt.UserRole, None)
        item.setFlags(Qt.NoItemFlags)  # 分组头：不可选不可交互
        lbl = QLabel(label)
        lbl.setObjectName("sectionHead")
        item.setSizeHint(lbl.sizeHint())
        self.result_list.addItem(item)
        self.result_list.setItemWidget(item, lbl)

    def _first_selectable_row(self) -> int:
        for i in range(self.result_list.count()):
            if self.result_list.item(i).data(Qt.UserRole) is not None:
                return i
        return -1

    def _select_first(self, *, delayed_preview: bool = False) -> None:
        # 从概览「最近活跃」点进来的那份文件优先选中（按文件名搜出多条时不跳到别的同名稿）
        pending = getattr(self, "_pending_select_path", None)
        if pending:
            self._pending_select_path = None
            if self._select_path(pending, delayed_preview=delayed_preview):
                return
        row = self._first_selectable_row()
        if row >= 0:
            if delayed_preview:
                self._suppress_select_preview = True
            self.result_list.setCurrentRow(row)
            if delayed_preview:
                self._schedule_auto_preview(self._search_seq)
                QTimer.singleShot(0, lambda: setattr(self, "_suppress_select_preview", False))

    def _row_for_result_index(self, target: int) -> int:
        for row in range(self.result_list.count()):
            item = self.result_list.item(row)
            if item is not None and item.data(Qt.UserRole) == target:
                return row
        return -1

    def _select_path(self, path: str, *, delayed_preview: bool = False) -> bool:
        """结果重建后按 path 恢复选中（后台刷新/排序/筛选时选中不跳回首行）。
        目标结果尚未物化成卡片时按需分批加载；找不到返回 False，调用方回退 _select_first。"""
        target = next((i for i, r in enumerate(self._results) if r.path == path), None)
        if target is None:
            return False
        # 目标不在渲染计划里（如版本组重新折叠的历史版本）→ 直接回退，不全量物化
        if not any(e[0] == "i" and e[1] == target for e in self._render_plan):
            return False
        row = self._row_for_result_index(target)
        while row < 0 and self._render_plan_pos < len(self._render_plan):
            pos_before = self._render_plan_pos
            self._load_more_results()  # 结果卡分批物化：翻到目标所在批
            row = self._row_for_result_index(target)
            if self._render_plan_pos == pos_before:
                break
        if row < 0:
            return False
        if delayed_preview:
            self._suppress_select_preview = True
        self.result_list.setCurrentRow(row)
        if delayed_preview:
            self._schedule_auto_preview(self._search_seq)
            QTimer.singleShot(0, lambda: setattr(self, "_suppress_select_preview", False))
        return True

    # ---------- 选择 / 预览 ----------
    def _cancel_auto_preview(self) -> None:
        self._auto_preview_token += 1
        self._auto_preview_timer.stop()

    def _schedule_auto_preview(self, seq: int) -> None:
        if self._tray_standby:
            self._preview_slimmed = True
            return
        self._auto_preview_token += 1
        self._auto_preview_seq = seq
        self._auto_preview_timer.setInterval(self._AUTO_PREVIEW_DELAY_MS)
        self._auto_preview_timer.start()

    def _run_auto_preview(self, token: int, seq: int) -> None:
        if self._closing or token != self._auto_preview_token or seq != self._search_seq:
            return
        if self._search_pending_req is not None:
            return
        if self.result_list.currentItem() is None or self._cur is None:
            return
        self._request_preview()

    def _on_select(self, cur: QListWidgetItem | None, prev: QListWidgetItem | None = None) -> None:
        if prev is not None:
            pw = self.result_list.itemWidget(prev)
            if isinstance(pw, ResultItem):
                pw.set_selected(False)
        if cur is None:
            self._detail_update_token += 1
            self._detail_update_force = False
            self._detail_dot_token += 1
            self._detail_update_timer.stop()
            self._detail_dot_timer.stop()
            self._cur = None
            self._cur_item_widget = None
            self._clear_detail_load_inflight()
            self.detail_panel.clear_selection()
            self._invalidate_preview_request()
            self._update_preview_header(None)
            self._set_ops_enabled(False)
            self._refresh_detail_dot()
            return
        if self._search_pending_req is not None:
            return
        idx = cur.data(Qt.UserRole)
        if idx is None or idx >= len(self._results):
            return
        self._cur = self._results[idx]
        # 选中已变：在途旧渲染即刻作废，不等新请求派发（早退分支不 bump req_id 的漏洞）
        self._invalidate_preview_request(clear_deferred=False)
        self._hit_idx = 0
        self._preview_direction = 1
        self._view_page = self._current_page()  # 初始定位首个命中页（无命中→第 1 页）
        w = self.result_list.itemWidget(cur)
        if isinstance(w, ResultItem):
            w.set_selected(True, self.isActiveWindow())
        self._cur_item_widget = w
        self._zoom = 1.0
        self._zoom_preview_key = None
        state = self._browse_restore_state
        if state is not None and state[0] == self._cur.path:
            hits = self._cur.hits or []
            self._view_page = max(1, min(state[2], self._cur.page_count or state[2]))
            view_hit = next((i for i, h in enumerate(hits) if h.page_no == self._view_page), 0)
            self._hit_idx = next((i for i, h in enumerate(hits) if h.page_no == state[1]), view_hit)
            self._zoom = state[3]
            self._preview_direction = state[4]
            self._zoom_preview_key = (self._cur.path, self._view_page, self._cur.mtime, self._cur.size)
        self._update_preview_header(self._cur)
        self._set_ops_enabled(True)
        self._populate_thumbs()
        if self._suppress_select_preview:
            if state is not None and self._last_preview_key == self._zoom_preview_key:
                self._request_preview()
            else:
                self._show_preview_pending()
            self._schedule_detail_update()
            self._schedule_detail_dot_refresh()
            return
        self._cancel_auto_preview()
        self._request_preview()
        self._schedule_detail_update()
        self._schedule_detail_dot_refresh()

    def _toggle_facet(self) -> None:
        """「+ 筛选」chip 呼出/收起 facet 浮层（Qt.Popup：点外面自动关闭）。"""
        if self._search_pending_req is not None:
            return
        if self.facet_panel.isHidden():
            pos = self.facet_add_chip.mapToGlobal(self.facet_add_chip.rect().bottomLeft())
            self.facet_panel.move(pos + QPoint(0, 4))
            self.facet_panel.show()
            self.facet_panel.raise_()
        else:
            self.facet_panel.hide()

    def _refresh_facet_chips(self, _filters: dict | None = None) -> None:
        """按 FacetPanel 当前选中重建结果顶栏的条件 chip 行（零选中时只剩「+ 筛选」）。"""
        lay = self.facet_bar.layout()
        while lay.count() > 1:  # 末尾固定是「+ 筛选」chip
            it = lay.takeAt(0)
            w = it.widget()
            if w is not None:
                w.setParent(None)
                w.deleteLater()
        for dim, buckets in self.facet_panel.active_filters().items():
            for bucket in sorted(buckets):
                chip = QPushButton(f"{bucket} ✕")
                chip.setObjectName("facetActiveChip")
                chip.setCursor(Qt.PointingHandCursor)
                chip.setToolTip("点击移除该筛选条件")
                chip.clicked.connect(
                    lambda _=False, d=dim, b=bucket: self.facet_panel.remove_filter(d, b))
                lay.insertWidget(lay.count() - 1, chip)

    def _apply_facet(self, filters: dict) -> None:
        if self._search_pending_req is not None:
            return
        self._facet_filters = filters
        self._restore_search_focus()
        self._cancel_auto_preview()
        self._suppress_select_preview = True
        restored = self._apply_sort_render(keep_selection=True)
        if self._results:
            self.list_head.show()
            if not restored:
                self._select_first(delayed_preview=True)
            else:
                self._schedule_auto_preview(self._search_seq)
                QTimer.singleShot(0, lambda: setattr(self, "_suppress_select_preview", False))
        else:
            QTimer.singleShot(0, lambda: setattr(self, "_suppress_select_preview", False))
        self._sync_facet_empty_and_count()

    def _sync_facet_empty_and_count(self) -> None:
        if self._facet_filters:
            self.result_count.setText(f"筛选出 {len(self._results)} / {len(self._results_raw)} 个文件")
        elif self._showing_recent:
            self.result_count.setText(f"最近修改 · {len(self._results_raw)} 个文件")
        elif self._results_raw:
            relaxed_count = sum(1 for result in self._results_raw if result.relaxed)
            suffix = f" · 联想 {relaxed_count}" if relaxed_count else ""
            # 搜索落地时的耗时文案保留；只在取消筛选等计数改变时重建。
            prefix = f"命中 {len(self._results_raw)} 个文件{suffix}"
            if not self.result_count.text().startswith(prefix):
                self.result_count.setText(prefix)
        if self._results_raw and not self._results:
            self._cur = None
            self._cur_item_widget = None
            self._clear_detail_load_inflight()
            self.detail_panel.clear_selection()
            self._invalidate_preview_request()
            self._clear_preview_empty("筛选后没有可预览结果")
            self._update_preview_header(None)
            self._set_ops_enabled(False)
            self._show_facet_empty()

    def _show_facet_empty(self) -> None:
        """facet 把结果筛空时的提示——是筛选太窄，不是没搜到。"""
        self.result_list.hide()
        self._set_empty_icon("search")
        self._empty_query_label.setText("筛选后没有结果")
        self._empty_tip.setText("筛选条件太窄，放宽或清掉筛选再看看")
        self._set_empty_index_status_async()
        for btn in self._sugg_btns.values():
            btn.hide()
        self._clear_facet_btn.show()
        self.empty_hint.show()

    def _refresh_facets(self, *, keep: bool = False) -> None:
        """新查询重置条件；同词重搜仅保留仍存在的筛选桶。"""
        self.facet_panel.update_counts(
            facet_counts(self._results_raw, datetime.datetime.now().timestamp()), keep=keep)
        self._facet_filters = self.facet_panel.active_filters()
        self._refresh_facet_chips()

    def _on_detail_tab_changed(self, index: int) -> None:
        """切到「版本」Tab 视同首次展开详情：触发一次性版本提示；红点随所在 Tab 显隐。"""
        if index == self.detail_panel.version_tab_index():
            self._maybe_hint_detail_versions()
        self._apply_detail_dot(getattr(self, "_detail_dot_has", False))

    def _maybe_hint_detail_versions(self) -> None:
        """首次展开详情且当前文件有历史版本时，提示「这里能一键回到历史版本」。"""
        if getattr(self, "_detail_opened_once", False):
            return
        cur = getattr(self, "_cur", None)
        if cur is None or self._version_mgr is None:
            self._detail_hint_inflight_token = None
            self._detail_hint_inflight_path = None
            return
        if (
            self._detail_hint_inflight_token is not None
            and self._detail_hint_inflight_path == cur.path
        ):
            return
        self._detail_hint_token += 1
        token = self._detail_hint_token
        path = cur.path
        version_mgr = self._version_mgr
        task = BackgroundTask(
            lambda path=path, version_mgr=version_mgr: self._detail_has_versions(path, version_mgr),
            "detail-hint-check",
        )
        self._detail_hint_inflight_token = token
        self._detail_hint_inflight_path = path
        self._bg_tasks.append(task)
        task.done.connect(lambda has, token=token, path=path: self._on_detail_hint_checked(token, path, has))
        task.finished.connect(
            lambda task=task, token=token, path=path: self._finish_detail_hint_check(task, token, path))
        task.start()

    def _finish_detail_hint_check(self, task, token: int, path: str) -> None:
        if task in self._bg_tasks:
            self._bg_tasks.remove(task)
        if self._detail_hint_inflight_token == token and self._detail_hint_inflight_path == path:
            self._detail_hint_inflight_token = None
            self._detail_hint_inflight_path = None

    def _on_detail_hint_checked(self, token: int, path: str, has: object) -> None:
        cur = getattr(self, "_cur", None)
        if self._closing or token != self._detail_hint_token or cur is None or cur.path != path:
            return
        if bool(has) and self.detail_panel.tabs.currentIndex() == self.detail_panel.version_tab_index():
            self._detail_opened_once = True
            self._toast("💡 这里能一键回到任意历史版本")

    def _schedule_detail_update(self, *, force: bool = False) -> None:
        if self._cur is None:  # 内容常驻：有选中文件即加载，无选中不调度
            return
        cur = self._cur
        if (
            not force
            and self._detail_loaded_payload is not None
            and self._detail_loaded_path == cur.path
            and self._detail_loaded_mtime == float(getattr(cur, "mtime", 0) or 0)
        ):
            # F3：同 path 且内容未变（典型：后台重搜按原选中恢复）→ 不再重查版本+大纲；
            # 面板若在结果重建的瞬时被清空，用缓存 payload 同步回填，不起后台任务
            if getattr(self.detail_panel, "_path", None) != cur.path:
                payload = self._detail_loaded_payload
                self.detail_panel.update_for(
                    payload["result"],
                    list(payload["versions"]),
                    versioning_enabled=self._version_mgr is not None,
                )
                try:
                    self.detail_panel.set_outline(list(payload["titles"]))
                except Exception:  # noqa: BLE001
                    self.detail_panel.set_outline([])
                self._set_ops_enabled(True)
            return
        self._detail_update_token += 1
        self._detail_update_force = self._detail_update_force or force
        self._detail_update_timer.setInterval(self._DETAIL_UPDATE_DELAY_MS)
        self._detail_update_timer.start()

    def _run_detail_update(self, token: int) -> None:
        if self._closing or token != self._detail_update_token:
            return
        force = self._detail_update_force
        self._detail_update_force = False
        if force:
            self._update_detail(force=True)
        else:
            self._update_detail()

    def _clear_detail_load_inflight(self) -> None:
        self._detail_load_inflight_token = None
        self._detail_load_inflight_path = None
        self._detail_load_inflight_file_id = None

    def _update_detail(self, *, force: bool = False) -> None:
        if self._cur is None:
            self._clear_detail_load_inflight()
            self.detail_panel.clear_selection()
            return
        r = self._cur
        if (
            not force
            and self._detail_load_inflight_token is not None
            and self._detail_load_inflight_path == r.path
            and self._detail_load_inflight_file_id == r.file_id
        ):
            return
        self._detail_update_token += 1
        token = self._detail_update_token
        conn_path = _sqlite_file_path(self._conn)
        version_mgr = self._version_mgr
        task = BackgroundTask(
            lambda r=r, conn_path=conn_path, version_mgr=version_mgr: self._load_detail_payload(
                r,
                conn_path=conn_path,
                version_mgr=version_mgr,
            ),
            "detail-load",
        )
        self._detail_load_inflight_token = token
        self._detail_load_inflight_path = r.path
        self._detail_load_inflight_file_id = r.file_id
        self._bg_tasks.append(task)
        task.done.connect(lambda payload, token=token, path=r.path, file_id=r.file_id:
                          self._on_detail_payload(token, path, file_id, payload))
        task.finished.connect(
            lambda task=task, token=token, path=r.path, file_id=r.file_id:
            self._finish_detail_load(task, token, path, file_id))
        task.start()

    def _finish_detail_load(self, task, token: int, path: str, file_id: int) -> None:
        if task in self._bg_tasks:
            self._bg_tasks.remove(task)
        if (
            self._detail_load_inflight_token == token
            and self._detail_load_inflight_path == path
            and self._detail_load_inflight_file_id == file_id
        ):
            self._detail_load_inflight_token = None
            self._detail_load_inflight_path = None
            self._detail_load_inflight_file_id = None

    def _load_detail_payload(self, r: FileResult, *, conn_path: str | None, version_mgr) -> dict:
        versions = []
        if version_mgr is not None:
            try:
                if hasattr(version_mgr, "list_versions_details"):
                    versions = version_mgr.list_versions_details(r.path)
                else:
                    versions = version_mgr.list_versions(r.path)
            except Exception:  # noqa: BLE001
                _log.warning("list_versions failed for %s", r.path, exc_info=True)
                versions = []
        titles = []
        if conn_path:
            own = db.connect_readonly(conn_path)
            try:
                titles = db.page_titles(own, r.file_id)
            except Exception:  # noqa: BLE001
                titles = []
            finally:
                own.close()
        return {"result": r, "versions": list(versions or []), "titles": list(titles or [])}

    def _on_detail_payload(self, token: int, path: str, file_id: int, payload: object) -> None:
        if self._closing or token != self._detail_update_token:
            return
        if self._cur is None:
            return
        if self._cur.path != path or self._cur.file_id != file_id:
            return
        if not isinstance(payload, dict):
            return
        r = payload.get("result") or self._cur
        versions = list(payload.get("versions") or [])
        titles = list(payload.get("titles") or [])
        self.detail_panel.update_for(
            r,
            versions,
            versioning_enabled=self._version_mgr is not None,
        )
        try:
            self.detail_panel.set_outline(titles)
        except Exception:  # noqa: BLE001
            self.detail_panel.set_outline([])
        self._set_ops_enabled(self._cur is not None)
        # F3：记录已加载的 path/mtime 与 payload，供 _schedule_detail_update 去重
        self._detail_loaded_path = path
        self._detail_loaded_mtime = float(getattr(r, "mtime", 0) or 0)
        self._detail_loaded_payload = {"result": r, "versions": versions, "titles": titles}

    def _request_version_preview(self, version_id: str) -> None:
        if not version_id or self._version_mgr is None:
            return
        if not _backend_supports(self._version_mgr, "ensure_version_preview"):
            return
        if self._block_if_file_op_active():
            return
        if version_id in self._version_preview_inflight:
            return
        cur = self._cur
        if cur is None:
            return

        token = self._detail_update_token
        path = cur.path
        file_id = cur.file_id
        self._version_preview_inflight.add(version_id)
        self.detail_panel.set_version_preview_loading(version_id)
        version_mgr = self._version_mgr
        task = BackgroundTask(lambda: version_mgr.ensure_version_preview(version_id), "version-preview")
        self._bg_tasks.append(task)
        task.done.connect(
            lambda image_path, token=token, path=path, file_id=file_id, version_id=version_id:
            self._on_version_preview_ready(token, path, file_id, version_id, image_path)
        )
        task.finished.connect(lambda task=task, version_id=version_id: self._finish_version_preview(task, version_id))
        task.start()

    def _finish_version_preview(self, task, version_id: str) -> None:
        self._version_preview_inflight.discard(version_id)
        if task in self._bg_tasks:
            self._bg_tasks.remove(task)

    def _on_version_preview_ready(
        self,
        token: int,
        path: str,
        file_id: int,
        version_id: str,
        image_path: object,
    ) -> None:
        cur = self._cur
        if self._closing or token != self._detail_update_token:
            return
        if cur is None:
            return
        if cur.path != path or cur.file_id != file_id:
            return
        self.detail_panel.set_version_preview(version_id, str(image_path) if image_path else None)

    def _run_bg(self, fn, on_done=None, label: str = "") -> bool:
        """把可能阻塞 UI 的重活丢后台线程跑，完成经信号回主线程。主线程只 start() 即返回。

        恢复 / 导出 / 打开这三类互斥：同一时刻只允许一个在跑，否则用户点两下就会
        看到两个操作同时改同一个文件。
        """
        heavy = label in self._FILE_OPS
        if heavy and (self._closing or getattr(self, "_storage_quit_pending", False)):
            if not self._closing:
                self._toast("正在等待文件操作完成并退出，请稍候…")
            return False
        if heavy and self._active_heavy_op is not None:
            self._toast("已有文件操作正在进行，请稍候…")
            return False
        if heavy:
            self._active_heavy_op = label
            self._set_ops_enabled(False)
        task = BackgroundTask(fn, label)
        self._bg_tasks.append(task)

        def _safe_done(result):
            # 关窗中 / 控件已销毁时不再碰 UI——COM 冷启动可能慢于 _shutdown 的 wait 超时
            # Late callbacks may arrive after widgets are destroyed.
            if self._closing:
                return
            if on_done is not None:
                try:
                    on_done(result)
                except RuntimeError:
                    pass

        def _cleanup():
            if task in self._bg_tasks:
                self._bg_tasks.remove(task)
            if heavy and self._active_heavy_op == label:
                self._active_heavy_op = None
                if not self._closing:
                    self._set_ops_enabled(self._cur is not None)
                    self._flush_deferred_preview_if_idle()

        task.done.connect(_safe_done)
        task.finished.connect(_cleanup)
        task.start()
        return True

    def _block_if_file_op_active(self) -> bool:
        if self._closing or getattr(self, "_storage_quit_pending", False):
            if not self._closing:
                self._toast("正在等待文件操作完成并退出，请稍候…")
            return True
        if self._active_heavy_op is None:
            return False
        self._toast("已有文件操作正在进行，请稍候…")
        return True

    def _block_if_search_pending(self) -> bool:
        if self._search_pending_req is None:
            return False
        self._toast("搜索还在进行，请等结果更新后再操作")
        return True

    def _preview_interaction_blocked(self) -> bool:
        return self._search_pending_req is not None or self._active_heavy_op is not None

    def _defer_preview_if_file_op_active(self) -> bool:
        if self._active_heavy_op is None:
            return False
        self._preview_deferred_due_to_busy = True
        self._show_preview_pending()
        return True

    def _flush_deferred_preview_if_idle(self) -> None:
        if not self._preview_deferred_due_to_busy:
            return
        if self._closing or self._active_heavy_op is not None or self._search_pending_req is not None:
            return
        self._preview_deferred_due_to_busy = False
        if self._cur is not None:
            self._request_preview()

    def _act_restore_version(self, path: str, version_id: str) -> None:
        if self._version_mgr is None:
            return
        if self._block_if_search_pending():
            return
        if self._block_if_file_op_active():
            return
        key = (path, version_id)
        if key in self._restore_diff_inflight:
            return
        if _backend_supports(self._version_mgr, "describe_version_diff"):
            self._restore_diff_inflight.add(key)
            self._toast("正在读取该版本的改动...")
            version_mgr = self._version_mgr
            task = BackgroundTask(lambda: version_mgr.describe_version_diff(version_id), "version-restore-diff")
            self._bg_tasks.append(task)
            task.done.connect(
                lambda diff, path=path, version_id=version_id: self._begin_restore_with_diff(path, version_id, diff)
            )
            task.finished.connect(
                lambda task=task, key=key: self._finish_restore_diff_task(task, key)
            )
            task.start()
            return
        if not self._confirm_restore():
            return
        self._toast("正在恢复...")

        def _after(ok):
            if ok == "locked":
                self._toast("无法恢复：该文件正被 PowerPoint 打开，请先关闭它再恢复")
                return
            self._toast(
                "✓ 已恢复到该版本（恢复前可正常读取的当前内容已自动留底）"
                if ok else "恢复失败"
            )
            if ok:
                self._update_detail(force=True)

        self._run_bg(lambda: self._restore_version_off_ui(path, version_id), _after, "restore")

    def _finish_restore_diff_task(self, task, key: tuple[str, str]) -> None:
        self._restore_diff_inflight.discard(key)
        if task in self._bg_tasks:
            self._bg_tasks.remove(task)

    def _begin_restore_with_diff(self, path: str, version_id: str, diff: object | None) -> None:
        if self._closing or self._version_mgr is None or getattr(self, "_storage_quit_pending", False):
            return
        if self._active_heavy_op is not None or self._search_pending_req is not None:
            return
        try:
            confirmed = self._confirm_restore(diff)
        except TypeError:
            confirmed = self._confirm_restore()
        if not confirmed:
            return
        self._toast("正在恢复版本...")

        def _after(ok):
            if ok == "locked":
                self._toast("无法恢复：该文件正被 PowerPoint 打开，请先关闭后再试")
                return
            self._toast(
                "已恢复到该版本（恢复前可正常读取的当前内容已自动留底）"
                if ok else "恢复失败"
            )
            if ok:
                self._update_detail(force=True)

        self._run_bg(lambda: self._restore_version_off_ui(path, version_id), _after, "restore")

    def _restore_version_off_ui(self, path: str, version_id: str):
        if os.path.exists(path):
            try:
                with open(path, "r+b"):
                    pass
            except OSError:
                return "locked"
        ok = bool(self._version_mgr.restore_to(path, version_id))
        if not ok:
            getter = getattr(self._version_mgr, "last_restore_error", None)
            if callable(getter):
                try:
                    from ..versioning import vault as vault_mod

                    if str(getter() or "") == vault_mod.REBUILD_ERR_LOCKED:
                        return "locked"
                except Exception:  # noqa: BLE001 generic failure UI remains available
                    pass
        return ok

    def _restore_diff_text(self, diff: object | None) -> str:
        if not isinstance(diff, dict):
            return ""
        lines = [str(x).strip() for x in (diff.get("lines") or []) if str(x).strip()]
        if not lines:
            return ""
        return "这版的主要变化：\n" + "\n".join(f"• {line}" for line in lines[:6])

    def _confirm_restore(self, diff: object | None = None) -> bool:
        """恢复前确认覆盖语义，以及损坏当前文件无法留成健康版本的边界。"""
        from PySide6.QtWidgets import QMessageBox
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Question)
        box.setWindowTitle("恢复到这个版本？")
        box.setText("会用这个历史版本覆盖当前文件。")
        info = (
            "当前文件可正常读取时，覆盖前会自动留一版；若它本身已经损坏，"
            "则直接用所选健康版本恢复。"
        )
        diff_text = self._restore_diff_text(diff)
        if diff_text:
            info = diff_text + "\n\n" + info
        box.setInformativeText(info)
        yes = box.addButton("恢复", QMessageBox.AcceptRole)
        box.addButton("取消", QMessageBox.RejectRole)
        box.exec()
        return box.clickedButton() is yes

    def _act_export_version(self, path: str, version_id: str) -> None:
        if self._version_mgr is None:
            return
        if self._block_if_search_pending():
            return
        if self._block_if_file_op_active():
            return
        from PySide6.QtWidgets import QFileDialog
        base = os.path.splitext(os.path.basename(path))[0]
        dest, _f = QFileDialog.getSaveFileName(self, "导出此版本", base + "_导出.pptx", "PowerPoint (*.pptx)")
        if not dest:
            return
        dest = ensure_pptx_suffix(dest)
        self._toast("正在导出...")
        def _after(ok, dest=dest):
            if ok:
                self._toast_with_action(f"已导出到 {os.path.basename(dest)}", "打开所在文件夹",
                                        lambda: self._open_folder_path(dest))
            else:
                self._toast("导出失败")

        self._run_bg(lambda: self._version_mgr.export(path, version_id, dest), _after, "export")

    def _act_goto_page(self, page_no: int) -> None:
        if self._preview_interaction_blocked():
            return
        if not self._cur:
            return
        self._preview_direction = 1 if page_no >= self._view_page else -1
        self._view_page = page_no
        self._request_preview()

    def _current_page(self) -> int:
        if self._cur and self._cur.hits:
            return self._cur.hits[self._hit_idx].page_no
        return 1

    def _populate_thumbs(self) -> None:
        while self.thumb_row.count():
            it = self.thumb_row.takeAt(0)
            if it.widget():
                it.widget().deleteLater()
        self._thumb_btns = []
        if not self._cur or not self._cur.hits:
            return
        hits = self._cur.hits
        unit = "段" if (self._cur.ext or "").lower() == DOCX_EXT else "页"
        # 分段控件按页码升序显示（空间直觉：页码即位置）；导航仍按 hits 的相关度顺序
        shown = sorted(range(min(len(hits), self._HIT_NAV_MAX)), key=lambda i: hits[i].page_no)
        for i in shown:
            h = hits[i]
            b = QToolButton()
            b.setObjectName("thumb")
            b.setText(f"第{h.page_no}{unit}")
            b.setCheckable(True)
            b.setChecked(i == self._hit_idx)
            b.setEnabled(self._active_heavy_op is None and self._search_pending_req is None)
            b.setFixedSize(60, 28)
            b.setProperty("hit_index", i)
            b.clicked.connect(lambda _=False, i=i: self._goto_hit(i))
            self.thumb_row.addWidget(b)
            self._thumb_btns.append(b)
        remaining = len(hits) - self._HIT_NAV_MAX
        if remaining > 0:
            more = QToolButton()
            more.setObjectName("thumbMore")
            more.setText(f"+{remaining}")
            more.setToolTip(f"还有 {remaining} 个命中页，可用上/下命中页继续切换")
            more.setEnabled(False)
            more.setFixedSize(48, 28)
            self.thumb_row.addWidget(more)

    def _goto_hit(self, i: int) -> None:
        if self._preview_interaction_blocked():
            return
        old_page = self._view_page
        self._hit_idx = i
        if self._cur and self._cur.hits:
            self._view_page = self._cur.hits[i].page_no
            self._preview_direction = 1 if self._view_page >= old_page else -1
        self._request_preview()

    def _step_hit(self, delta: int) -> None:
        if self._preview_interaction_blocked():
            return
        if not self._cur or not self._cur.hits:
            return
        self._preview_direction = 1 if delta >= 0 else -1
        self._hit_idx = max(0, min(len(self._cur.hits) - 1, self._hit_idx + delta))
        self._view_page = self._cur.hits[self._hit_idx].page_no
        self._request_preview()

    def _init_spinner(self) -> None:
        self._spin_idx = 0
        self._spin_timer = QTimer(self)
        self._spin_timer.timeout.connect(self._tick_spinner)

    def _tick_spinner(self) -> None:
        self._hide_preview_error_actions()
        ch = "◐◓◑◒"[self._spin_idx % 4]
        self._spin_idx += 1
        accent = self._tok.get("acc", "#0A84FF")
        sub = self._tok.get("ink3", "#888")
        msg = (
            "正在连接 PowerPoint 生成原图…"
            if not getattr(self, "_preview_hinted", False)
            else "正在等待 PowerPoint 渲染原图…"
        )
        elapsed = int(time.monotonic() - self._spin_started)
        if elapsed >= 2:
            msg += f" 已用 {elapsed} 秒"
        self.image_label.setPixmap(QPixmap())
        self.image_label.setText(
            f'<div style="font-size:30px;color:{accent}">{ch}</div>'
            f'<div style="color:{sub};font-size:13px;margin-top:12px">{msg}</div>')

    def _start_spinner(self) -> None:
        self._spin_idx = 0
        self._spin_started = time.monotonic()
        self._tick_spinner()
        self._spin_timer.start(180)

    def _stop_spinner(self) -> None:
        self._spin_timer.stop()

    def _invalidate_preview_request(self, *, clear_deferred: bool = True) -> None:
        if clear_deferred:
            self._preview_deferred_due_to_busy = False
        self._req_id += 1
        self._req_path = None
        # 取消只释放在途状态；已成功显示的 key 仍可挡住后台重搜造成的重复 COM。
        self._inflight_preview_key = None
        if hasattr(self, "_spin_timer"):
            self._stop_spinner()

    def _show_preview_pending(self) -> None:
        self._hide_preview_error_actions()
        self._cur_pixmap = None
        self._last_preview_key = None  # 画面被占位文本替换，F2 去重 key 一并失效
        self._inflight_preview_key = None
        self.image_label.setPixmap(QPixmap())
        self.image_label.setText(
            f'<div style="font-size:28px;color:{self._tok["ink4"]}">…</div>'
            f'<div style="color:{self._tok["ink3"]};font-size:13px;margin-top:12px">正在准备预览</div>')

    def _clear_preview_empty(self, message: str = "选中左侧结果查看预览") -> None:
        self._hide_preview_error_actions()
        self._cur_pixmap = None
        self._last_preview_key = None  # F2
        self._inflight_preview_key = None
        self.image_label.setPixmap(QPixmap())
        self.image_label.setText(
            f'<div style="color:{self._tok["ink3"]};font-size:13px">{message}</div>')

    def _hide_preview_error_actions(self) -> None:
        if hasattr(self, "preview_error_actions"):
            self.preview_error_actions.hide()
        if hasattr(self, "preview_error_text"):
            self._preview_error_text_token = getattr(self, "_preview_error_text_token", 0) + 1
            self.preview_error_text.hide()

    def _load_preview_error_text(self) -> None:
        """预览失败卡：后台读已索引的本页文字填进卡片下方（只读本地索引库，不碰源文件）。"""
        label = getattr(self, "preview_error_text", None)
        r = self._cur
        if label is None:
            return
        self._preview_error_text_token = getattr(self, "_preview_error_text_token", 0) + 1
        label.hide()
        if r is None or r.is_dir or r.status == "filename_only" or r.file_id < 0:
            return
        conn_path = _sqlite_file_path(self._conn)
        if not conn_path:
            return
        token = self._preview_error_text_token
        file_id, page = r.file_id, self._view_page
        task = BackgroundTask(
            lambda conn_path=conn_path, file_id=file_id, page=page:
            self._load_page_text(conn_path, file_id, page),
            "preview-error-text",
        )
        self._bg_tasks.append(task)

        def done(text, token=token, file_id=file_id, page=page):
            if (self._closing or token != self._preview_error_text_token or self._cur is None
                    or self._cur.file_id != file_id or self._view_page != page
                    or not self.preview_error_actions.isVisibleTo(self)):
                return
            body = " ".join(str(text or "").split())
            if not body:
                return
            if len(body) > 400:
                body = body[:400] + "…"
            label.setText(f"本页已索引的文字：{body}")
            label.show()

        task.done.connect(done)
        task.finished.connect(lambda task=task: self._bg_tasks.remove(task) if task in self._bg_tasks else None)
        task.start()

    def _retry_preview(self) -> None:
        self._last_preview_key = None
        self._inflight_preview_key = None
        if hasattr(self._render, "retry_next"):
            self._render.retry_next()
        self._request_preview()

    def _show_preview_unavailable(self, category: str = "other") -> None:
        messages = {
            "missing_file": ("文件不存在或已被移动", "请确认文件位置，文件恢复后点击重试。"),
            "powerpoint_unavailable": ("PowerPoint 暂时不可用", "请点击“检测 PowerPoint”，按提示检查安装或修复后重试。"),
            "busy_timeout": ("PowerPoint 正忙或等待超时", "请先完成 PowerPoint 中的操作或处理弹窗，再点击重试。"),
            "other": ("暂时无法生成原图预览", "请确认文件能在 PowerPoint 中打开，检查是否加密或损坏后再重试。无需关闭正在编辑的文稿。"),
        }
        title, hint = messages.get(category, messages["other"])
        self._last_preview_key = None  # 错误文本替换画面，上一页成功 key 一并失效（否则翻回上一页被去重卡住）
        self.image_label.setPixmap(QPixmap())
        self.image_label.setText(
            f'<div style="font-size:15px;font-weight:600;color:{self._tok["ink2"]}">{title}</div>'
            f'<div style="color:{self._tok["ink3"]};font-size:12px;margin-top:10px;line-height:1.7">'
            f'{hint}</div>')
        self._cur_pixmap = None
        self.preview_powerpoint_btn.setVisible(category == "powerpoint_unavailable")
        self.preview_error_open_btn.setVisible(category != "missing_file")
        self.preview_error_actions.show()
        self._load_preview_error_text()

    def _show_non_powerpoint_preview(self, ext: str) -> None:
        self._hide_preview_error_actions()
        self._last_preview_key = None  # F2：非 PPT 文本占位替换画面，去重 key 失效
        self._inflight_preview_key = None
        self.image_label.setPixmap(QPixmap())
        r = self._cur
        if r is not None and r.is_dir:
            self.image_label.setText(
                '<div style="font-size:15px;font-weight:600">文件夹</div>'
                '<div style="color:#888;font-size:12px;margin-top:8px">'
                '文件夹没有正文和页码；点“打开文件”查看其中的文件。</div>')
        elif r is not None and (r.status == "filename_only" or r.file_id < 0):
            kind = "Word" if ext == DOCX_EXT else ext.lstrip(".").upper() or "普通文件"
            self.image_label.setText(
                f'<div style="font-size:15px;font-weight:600">{kind} · 仅文件名索引</div>'
                '<div style="color:#888;font-size:12px;margin-top:8px">'
                '当前结果只登记了文件名，没有解析正文；点“打开文件”查看内容。</div>')
        elif ext in (DOCX_EXT, PDF_EXT):
            kind = "Word" if ext == DOCX_EXT else "PDF"
            unit = "段落" if ext == DOCX_EXT else "页面"
            self.image_label.setText(
                f'<div style="font-size:15px;font-weight:600">{kind} 内容已全文索引</div>'
                f'<div style="color:#888;font-size:12px;margin-top:8px">可定位命中{unit}<br>'
                f'暂不支持页图预览；点“打开文件”查看原文</div>'
            )
        else:
            label = ext.lstrip(".").upper() or "普通文件"
            self.image_label.setText(
                f'<div style="font-size:15px;font-weight:600">{label} · 仅文件名索引</div>'
                '<div style="color:#888;font-size:12px;margin-top:8px">'
                '没有解析正文，也没有页码；点“打开文件”交给系统默认程序</div>'
            )
        self._cur_pixmap = None

    def _show_cached_com_preview(self, path: str, page: int, required_edge: int) -> bool:
        """Show only a COM-only cache entry at the requested display resolution."""
        cached = None
        try:
            # Source paths may be cloud/offline locations where even ``stat`` can
            # freeze the GUI. Search results already carry indexed metadata, so
            # cache lookup stays local; source validation remains on the worker.
            cache_key = None
            if self._cur is not None and self._cur.path == path:
                cache_key = renderer_mod.cache_key_for_metadata(
                    path,
                    self._cur.mtime,
                    self._cur.size,
                )
            cached = renderer_mod.find_cached_render(
                path,
                page,
                cache_key=cache_key,
                min_long_edge=required_edge,
            )
        except Exception:  # noqa: BLE001
            cached = None
        if cached is None or not os.path.exists(str(cached)):
            return False
        pm = QPixmap(str(cached))
        if pm.isNull():
            return False
        self._cur_pixmap = pm
        self._stop_spinner()
        self._update_pixmap()
        return True

    def _request_preview(self) -> None:
        if self._closing or not self._cur:
            return
        if self._tray_standby:
            self._preview_slimmed = True
            return
        preview_key = (self._cur.path, self._view_page, self._cur.mtime, self._cur.size)
        # F2 去重：同文件同页同内容的预览已显示/在途时不重发（挡住后台重搜恢复选中后的
        # 连带 COM 渲染）；翻页/换文件/文件内容已变（mtime/size 变）时 key 不同照常
        if self._search_pending_req is not None:
            return
        if self._defer_preview_if_file_op_active():
            return
        self._preview_deferred_due_to_busy = False
        if self._zoom_preview_key != preview_key:
            self._zoom = 1.0
            self._zoom_preview_key = preview_key
        page = self._view_page
        hits = self._cur.hits or []
        total = self._cur.page_count or 0
        n = len(hits)
        ext = (self._cur.ext or os.path.splitext(self._cur.path)[1]).lower()
        if ext not in PPT_EXTS:
            self._invalidate_preview_request(clear_deferred=False)
            if ext not in (DOCX_EXT, PDF_EXT):
                self.page_label.setText("仅文件名")
                self.prev_btn.setEnabled(False)
                self.next_btn.setEnabled(False)
                self.goto_btn.setEnabled(False)
                self.goto_btn.setToolTip("普通文件没有可跳转页码；可使用“打开文件”")
                self._show_non_powerpoint_preview(ext)
                return
            ordn = next((i for i, h in enumerate(hits) if h.page_no == page), None)
            hit_tag = f" · 命中 {ordn + 1}/{n}" if ordn is not None else ""
            unit = "段" if ext == DOCX_EXT else "页"
            self.page_label.setText(
                f"第 {page} / {total} {unit}{hit_tag}"
                if total else f"第 {page} {unit}{hit_tag}"
            )
            nav_enabled = self._active_heavy_op is None and self._search_pending_req is None
            self.prev_btn.setEnabled(nav_enabled and n > 0 and self._hit_idx > 0)
            self.next_btn.setEnabled(nav_enabled and n > 0 and self._hit_idx < n - 1)
            self.goto_btn.setEnabled(False)
            self.goto_btn.setToolTip("Word/PDF 暂不支持自动跳转；可使用“打开文件”")
            self._show_non_powerpoint_preview(ext)
            return
        # 命中页判定与序号已并入下方 ordn 计算（不再单独维护 hit_pages 集合）
        # 页码：第 X / 共 N 页（滚轮可在原始页序间自由翻；命中页加标记）
        ordn = next((i for i, h in enumerate(hits) if h.page_no == page), None)
        hit_tag = f" \u00b7 \u547d\u4e2d {ordn + 1}/{n}" if ordn is not None else ""
        if total:
            self.page_label.setText(f"\u7b2c {page} / {total} \u9875{hit_tag}")
        else:
            self.page_label.setText(f"\u7b2c {page} \u9875{hit_tag}")
        # 上 / 下「命中页」按钮：在命中页之间跳
        nav_enabled = self._active_heavy_op is None and self._search_pending_req is None
        self.prev_btn.setEnabled(nav_enabled and n > 0 and self._hit_idx > 0)
        self.next_btn.setEnabled(nav_enabled and n > 0 and self._hit_idx < n - 1)
        # 缩略图高亮：当前页恰好是某命中页就点亮它
        for b in self._thumb_btns:
            i = b.property("hit_index")
            b.setChecked(i is not None and i < n and hits[i].page_no == page)
        # 结果卡/主题重建会清空页码并重设按钮；即使画面可复用也必须先恢复导航。
        if self._inflight_preview_key == preview_key:
            return
        if self._inflight_preview_key is not None:
            # 1 → 2 → 1 时第 1 页还在内存里。复用之前先撤销第 2 页的回包和转圈。
            self._invalidate_preview_request(clear_deferred=False)
        if self._last_preview_key == preview_key and self._cur_pixmap is not None:
            self._update_pixmap()
            return
        # 渐进式预览：该页缩略图已缓存就立即放大显示作占位（先出内容、遮住渲染等待），高清渲染
        # 好后在 _on_rendered 无缝替换。命中页通常已有缩略图（结果卡片左侧那张就是它）。
        preview_edge = self._preview_long_edge()
        cache_hit = self._show_cached_com_preview(
            self._cur.path,
            page,
            preview_edge,
        )
        if not cache_hit:
            self._start_spinner()
        self._req_id += 1
        self._req_path = self._cur.path  # 记录本次渲染的源文件：迟到回包按 path 复核
        if cache_hit:
            self._last_preview_key = preview_key
            self._inflight_preview_key = None
            self._preview_hinted = True
            self._prefetch_neighbors()
        else:
            self._inflight_preview_key = preview_key
            self._request_render(
                self._req_id,
                self._cur.path,
                page,
                long_edge=preview_edge,
                priority=self._PRIORITY_RIGHT_PREVIEW,
            )

    def _preview_long_edge(self) -> int:
        try:
            vp = self.scroll.viewport().size()
            pixel_ratio = max(1.0, float(self.devicePixelRatioF()))
            edge = int(max(vp.width(), vp.height()) * pixel_ratio * 1.5)
        except Exception:  # noqa: BLE001
            edge = self._PREVIEW_MAX_EDGE
        return max(self._PREVIEW_MIN_EDGE, min(self._PREVIEW_MAX_EDGE, edge))

    def _request_render(self, req_id: int, path: str, page: int, *, long_edge: int, priority: int) -> None:
        try:
            self._render.request(req_id, path, page, cache_key=None, long_edge=long_edge, priority=priority)
        except TypeError:
            try:
                self._render.request(req_id, path, page, cache_key=None, long_edge=long_edge)
            except TypeError:
                self._render.request(req_id, path, page, cache_key=None)

    def _prefetch_render(self, path: str, page: int, *, long_edge: int, priority: int) -> None:
        if not hasattr(self._render, "prefetch"):
            return
        try:
            self._render.prefetch(path, page, long_edge=long_edge, priority=priority)
        except TypeError:
            try:
                self._render.prefetch(path, page, long_edge=long_edge)
            except TypeError:
                self._render.prefetch(path, page)

    def _maybe_prewarm_render(self) -> None:
        if self._closing or self._tray_standby or not self._owns_render:
            return
        if self._search_pending_req is not None:
            return
        if self.search_box.text().strip():
            return
        if self._cur is not None or self._cur_pixmap is not None:
            return
        prewarm = getattr(self._render, "prewarm", None)
        if callable(prewarm):
            prewarm()

    def _wheel_page(self, delta_y: int) -> None:
        """预览区滚轮：按原始页序上下翻页（向上滚=上一页，向下滚=下一页）。"""
        if not self._cur:
            return
        if self._preview_interaction_blocked():
            return
        total = self._cur.page_count or 0
        if total <= 0:
            return  # .ppt / 未解析，页数未知，不翻页
        new = self._view_page + (-1 if delta_y > 0 else 1)
        new = max(1, min(total, new))
        if new == self._view_page:
            return
        self._preview_direction = 1 if new > self._view_page else -1
        self._view_page = new
        for i, h in enumerate(self._cur.hits or []):
            if h.page_no == new:
                self._hit_idx = i  # 翻到命中页时同步，让上/下命中页按钮接着走
                break
        self._request_preview()

    def _zoom_by(self, factor: float) -> None:
        if self._preview_interaction_blocked():
            return
        if self._cur_pixmap is None or self._inflight_preview_key is not None:
            return
        self._zoom = max(1.0, min(5.0, self._zoom * factor))
        # Precision touchpads can emit dozens of Ctrl+wheel events in one
        # gesture. Scaling a 1280px preview up to 5x for every event freezes the
        # GUI; coalesce the burst and render only its final zoom level.
        self._resize_preview_timer.start()

    def _toggle_zoom(self) -> None:
        if self._preview_interaction_blocked():
            return
        if self._cur_pixmap is None or self._inflight_preview_key is not None:
            return
        self._zoom = 1.0 if self._zoom > 1.0 else 2.0
        self._resize_preview_timer.stop()
        self._update_pixmap()
        self._toast("原尺寸放大 · 再双击还原" if self._zoom > 1.0 else "已适配窗口")

    def _on_rendered(self, req_id: int, png: str, category: str = "other") -> None:
        if self._closing or self._tray_standby:
            return
        if req_id != self._req_id:
            return
        # 双保险：派发时记录过源 path 的渲染，选中文件已不同则丢弃（迟到渲染不回屏）
        if self._req_path is not None and (self._cur is None or self._cur.path != self._req_path):
            return
        self._stop_spinner()
        if not png or not os.path.exists(png):
            self._inflight_preview_key = None
            self._show_preview_unavailable(category)
            return
        pm = QPixmap(png)
        if pm.isNull():
            self._inflight_preview_key = None
            self._show_preview_unavailable()
            return
        if self._inflight_preview_key is not None:
            self._last_preview_key = self._inflight_preview_key
        self._inflight_preview_key = None
        self._cur_pixmap = pm
        self._preview_hinted = True  # 首次预览已成功，之后不再提「唤起 PowerPoint」
        self._update_pixmap()
        self._prefetch_neighbors()  # 后台预渲染相邻/命中页，翻过去时缓存命中=瞬间

    def _prefetch_neighbors(self) -> None:
        """后台预渲染当前文件的「前后相邻页」→ 翻过去时缓存命中、瞬间出图。

        文件已经打开着，预取每页只是多导出一次（约 0.07s），低优先级；
        新预览随时抢占并把待预取作废，所以只预取你当前停留页的邻居。
        """
        if (
            self._cur is None
            or self._tray_standby
            or not self._owns_render
            or self._active_heavy_op is not None
            or self._search_pending_req is not None
        ):
            return
        if not hasattr(self._render, "prefetch"):
            return  # 测试注入的 StubRender 无此方法
        total = self._cur.page_count or 0
        cur = self._view_page
        direction = 1 if self._preview_direction >= 0 else -1
        # First cover ordinary wheel/page turning, then the next search-hit button.
        # A COM export already in progress cannot be interrupted safely, but the
        # worker checks for a real preview between each page.  Keep the runway
        # bounded so rapid result selection never leaves a large speculative tail.
        directional_hits = [
            h.page_no for h in (self._cur.hits or [])
            if (h.page_no - cur) * direction > 0
        ]
        directional_hits.sort(reverse=direction < 0)
        opposite_hits = [
            h.page_no for h in (self._cur.hits or [])
            if (h.page_no - cur) * direction < 0
        ]
        opposite_hits.sort(reverse=direction > 0)
        order: list[int] = [
            cur + direction * step
            for step in range(1, self._NEIGHBOR_PREFETCH_MAX + 1)
        ]
        order += directional_hits
        order += [cur - direction]
        order += opposite_hits
        seen = {cur}
        queued = 0
        for p in order:
            if p in seen or p < 1 or (total and p > total):
                continue
            seen.add(p)
            if queued >= self._NEIGHBOR_PREFETCH_MAX:
                break
            self._prefetch_render(
                self._cur.path,
                p,
                long_edge=self._PREFETCH_EDGE,
                priority=self._PRIORITY_NEIGHBOR_PREFETCH,
            )
            queued += 1

    def _update_pixmap(self) -> None:
        # 等新页时仍保留上一张供快速回翻，缩放和窗口变化不能把它刷到新页码下。
        if self._cur_pixmap is None or self._inflight_preview_key is not None:
            return
        self._hide_preview_error_actions()
        vp = self.scroll.viewport().size()
        fitted_size = QSize(self._cur_pixmap.width(), self._cur_pixmap.height())
        fitted_size.scale(
            max(1, vp.width() - 6),
            max(1, vp.height() - 6),
            Qt.KeepAspectRatio,
        )
        self.image_label.setText("")
        if self._zoom <= 1.0:
            self.scroll.setWidgetResizable(True)
            scaled = self._cur_pixmap.scaled(
                fitted_size, Qt.KeepAspectRatio, Qt.SmoothTransformation)
            self.image_label.setPixmap(scaled)
        else:
            self.scroll.setWidgetResizable(False)
            zoomed_size = QSize(
                max(1, int(fitted_size.width() * self._zoom)),
                max(1, int(fitted_size.height() * self._zoom)),
            )
            scaled = self._cur_pixmap.scaled(
                zoomed_size, Qt.KeepAspectRatio, Qt.SmoothTransformation)
            self.image_label.setPixmap(scaled)
            self.image_label.resize(scaled.size())

    def maybe_show_welcome(self) -> None:
        """首次运行时弹欢迎覆盖层（app.py 在 win.show() 后调用）。"""
        if not is_first_run() or self._welcome is not None:
            return
        from .welcome_overlay import WelcomeOverlay
        ov = WelcomeOverlay(
            self,
            on_start=self._dismiss_welcome,
            on_pick_theme=self._apply_theme,
            on_settings=self._welcome_open_features,
            on_rescan=self._welcome_rescan,
            current_theme=self._theme)
        ov.move(0, 0)
        ov.resize(self.size())
        ov.show()
        ov.raise_()
        self._welcome = ov
        if self._index_last_summary is not None:
            ov.finish_index(self._index_last_summary)
        elif self._index_last_current:
            self._update_welcome_progress(self._index_last_done, self._index_last_total,
                                          self._index_last_current)

    def _welcome_open_features(self) -> None:
        self._dismiss_welcome()
        self.open_settings_page("功能")

    def _dismiss_welcome(self) -> None:
        mark_welcomed()
        if self._welcome is not None:
            self._welcome.hide()
            self._welcome.deleteLater()
            self._welcome = None
        QTimer.singleShot(350, self._show_search_coach)  # 谢幕后引导搜索框

    def resizeEvent(self, e):  # noqa: N802
        super().resizeEvent(e)
        # 窄窗口（如 1920x1080@150% 的 1280 逻辑宽）侧栏收成图标列，给搜索结果和预览让出宽度
        self._set_rail_compact(self.width() < self._RAIL_COMPACT_BELOW
                               or self.height() < self._RAIL_COMPACT_BELOW_H)
        # Smooth QPixmap scaling is deliberately expensive. Windows emits a
        # resize event for every drag pixel; doing the transform in every event
        # made the whole app stutter at high DPI. Keep the previous frame while
        # dragging and perform one final high-quality scale after the burst.
        if self._cur_pixmap is not None:
            self._resize_preview_timer.start()
        if getattr(self, "_toast_label", None) is not None and self._toast_label.isVisible():
            self._reposition_toast()
        if getattr(self, "_welcome", None) is not None:
            self._welcome.resize(self.size())
        if getattr(self, "_stats_overlay", None) is not None:
            self._stats_overlay.resize(self.size())
        self._schedule_geometry_save()

    def moveEvent(self, e):  # noqa: N802
        super().moveEvent(e)
        self._schedule_geometry_save()

    def changeEvent(self, e):  # noqa: N802
        if e.type() == QEvent.ActivationChange and self._cur_item_widget is not None:
            self._cur_item_widget.set_selected(True, self.isActiveWindow())
        if e.type() == QEvent.WindowStateChange:
            self._refresh_window_buttons()
        super().changeEvent(e)

    # ---------- 窗口几何记忆 ----------
    DEFAULT_WIN_W = 1180
    DEFAULT_WIN_H = 760
    DEFAULT_AREA_RATIO = 0.8
    _GEOM_SAVE_DELAY_MS = 800

    @staticmethod
    def _fit_rect_to_screen(rect: QRect, avail: QRect) -> QRect:
        """把窗口收进目标屏幕的**可用区域**（已扣掉任务栏）。

        这是「窗口尺寸不可控」的正解。原来写死 `resize(1180, 760)`，而 760 是逻辑
        像素——在 1920x1080 @150% 上可用高度只有约 672，在 1366x768 上约 728，两种
        都放不下。本窗口又是无边框的（自绘标题栏），超出的部分压在任务栏下面，
        用户连下边缘都抓不到，没法缩回来。所以尺寸和位置都要按当下这块屏夹一遍。
        """
        w = max(1, min(rect.width(), avail.width()))
        h = max(1, min(rect.height(), avail.height()))
        x = min(max(rect.x(), avail.left()), avail.left() + avail.width() - w)
        y = min(max(rect.y(), avail.top()), avail.top() + avail.height() - h)
        return QRect(x, y, w, h)

    def _target_screen(self, pos: QPoint | None):
        """按保存的位置挑屏幕；显示器拔掉/改了分辨率就回主屏。"""
        screen = QGuiApplication.screenAt(pos) if pos is not None else None
        return screen or QGuiApplication.primaryScreen()

    @classmethod
    def _default_rect(cls, screen_rect: QRect, avail: QRect) -> QRect:
        """首次打开的尺寸：和屏幕同一个长宽比，面积约占整屏的 80%，居中。

        v2.0.2 前固定 1180x760（长宽比 1.55），在 16:9 屏上显得又矮又方；
        两边各乘 √0.8 ≈ 0.894，比例就和屏幕一致、面积正好 80%。任务栏挡住的部分再夹一遍。
        """
        scale = math.sqrt(cls.DEFAULT_AREA_RATIO)
        want = QRect(0, 0, round(screen_rect.width() * scale), round(screen_rect.height() * scale))
        want.moveCenter(avail.center())
        return cls._fit_rect_to_screen(want, avail)

    def _restore_window_geometry(self) -> None:
        saved = get_window_geometry()
        if saved is not None and saved.get("v", 1) < GEOMETRY_VERSION:
            # 老版本记下的尺寸来自旧默认值（比例不对），升级后按新默认重开一次；
            # 之后用户自己拖出来的大小照常记住。最大化习惯保留。
            self._restore_maximized_on_show = saved.get("maximized", False)
            saved = None
        if saved is None:
            screen = self._target_screen(None)
            if screen is None:                      # 无头环境
                self.resize(self.DEFAULT_WIN_W, self.DEFAULT_WIN_H)
                return
            self.setGeometry(self._default_rect(screen.geometry(), screen.availableGeometry()))
            return

        pos = QPoint(saved["x"], saved["y"])
        screen = self._target_screen(pos)
        if screen is None:
            self.resize(saved["w"], saved["h"])
            return
        self.setGeometry(self._fit_rect_to_screen(
            QRect(pos.x(), pos.y(), saved["w"], saved["h"]),
            screen.availableGeometry()))
        if saved.get("maximized"):
            self._restore_maximized_on_show = True

    def _schedule_geometry_save(self) -> None:
        """拖动/缩放停下来 800ms 再写盘。

        不能只在关窗时写：关窗有两条路（关到托盘、真退出），而增量更新的 helper
        还会直接强杀本进程——那种情况下只写在关窗路径上的尺寸就丢了。
        """
        timer = getattr(self, "_geom_save_timer", None)
        if timer is None:
            timer = QTimer(self)
            timer.setSingleShot(True)
            timer.setInterval(self._GEOM_SAVE_DELAY_MS)
            timer.timeout.connect(self._save_window_geometry)
            self._geom_save_timer = timer
        timer.start()

    def _save_window_geometry(self) -> None:
        if getattr(self, "_closing", False) and getattr(self, "_geom_saved", False):
            return
        try:
            maximized = self.isMaximized()
            # 最大化时 geometry() 是全屏尺寸，存它等于把「还原后的大小」弄丢了。
            rect = self.normalGeometry() if maximized else self.geometry()
            if rect.width() <= 0 or rect.height() <= 0:
                return
            set_window_geometry(rect.x(), rect.y(), rect.width(), rect.height(),
                                maximized)
            self._geom_saved = True
        except Exception:  # noqa: BLE001 记不住尺寸不该拖垮关窗
            _log.debug("窗口几何保存失败", exc_info=True)

    # ---------- 键盘 ----------
    def _step_selectable_row(self, delta: int) -> None:
        row = self.result_list.currentRow() + delta
        if self.result_list.currentRow() < 0:
            row = 0 if delta > 0 else self.result_list.count() - 1
        while 0 <= row < self.result_list.count():
            item = self.result_list.item(row)
            if item is self._render_more_item and delta > 0:
                before = self._render_plan_pos
                self._load_more_results()
                if self._render_plan_pos == before:
                    return
                continue  # 续批首条占据原“继续显示”行；不要跳过它。
            if item.data(Qt.UserRole) is not None:
                self.result_list.setCurrentRow(row)
                self.result_list.scrollToItem(item)
                return
            row += delta

    def _act_search_key(self, key: int) -> None:
        if key in (Qt.Key_Down, Qt.Key_Up):
            self._step_selectable_row(1 if key == Qt.Key_Down else -1)
        elif self._cur is not None and self._current_page_key() == "search":
            self._act_goto()

    def eventFilter(self, obj, ev):  # noqa: N802
        et = ev.type()
        if et in _INTERACTION_EVENTS:
            self._last_interaction_ts = time.monotonic()
        if obj is getattr(self, "facet_panel", None) and et == QEvent.Hide:
            self._restore_search_focus()
        if (et == QEvent.KeyPress and ev.key() == Qt.Key_Escape
                and isinstance(obj, QWidget)
                and not self._in_overlay(obj)
                and (obj.window() is self or obj.window() is getattr(self, "facet_panel", None))):
            if not self.facet_panel.isHidden():
                self.facet_panel.hide()
            elif self._completer.popup().isVisible():
                self._completer.popup().hide()
            elif (self._current_page_key() not in ("search", "dashboard")
                  or self._other_input_has_focus() or self._other_input_has_focus(obj)):
                return super().eventFilter(obj, ev)
            elif self.search_box.text():
                self._clear_search_now()
            elif self._to_tray_on_close:
                self.hide()
            return True
        if et in (
            QEvent.KeyPress,
            QEvent.MouseButtonPress,
            QEvent.MouseButtonDblClick,
            QEvent.Wheel,
            QEvent.TouchBegin,
        ):
            self._note_user_activity()
        if obj is getattr(self, "hotkey_label", None) and et == QEvent.MouseButtonPress:
            cb = self._open_settings_cb  # 状态栏热键标签点击 → 打开设置（#2）
            if callable(cb):
                cb()
            return True
        if obj is getattr(self, "gt_ver", None) and et == QEvent.MouseButtonPress:
            self._open_update_center()  # 侧栏版本号 → 更新中心（检查更新）
            return True
        if et in (QEvent.Wheel, QEvent.MouseButtonDblClick) and obj in (self.image_label, self.scroll.viewport()):
            if et == QEvent.Wheel:
                if ev.modifiers() & Qt.ControlModifier:
                    self._zoom_by(1.15 if ev.angleDelta().y() > 0 else 1 / 1.15)
                else:
                    self._wheel_page(ev.angleDelta().y())
            else:
                self._toggle_zoom()
            return True
        if obj is self.search_box and ev.type() == QEvent.FocusIn and not self.search_box.text():
            # 仅真正点进框里才自动弹历史；窗口激活/浮层归还焦点不弹——
            # 焦点长期粘在搜索框上，点导航按钮不抢焦点，那些 FocusIn 会让历史「自动展开」
            if ev.reason() == Qt.MouseFocusReason:
                self.show_history_popup()
        if et == QEvent.KeyPress and obj in (self.search_box, getattr(self, "result_list", None)):
            k = ev.key()
            if k in (Qt.Key_Down, Qt.Key_Up, Qt.Key_Return, Qt.Key_Enter) and not ev.modifiers():
                if obj is self.search_box and self._completer.popup().isVisible():
                    return super().eventFilter(obj, ev)
                if k == Qt.Key_Down and not self._completer.popup().isVisible():
                    self._switch_page("search")
                if self._debounce.isActive():
                    self._do_search()
                    if self._search_pending_req is not None:
                        self._pending_search_key = (self._search_seq, k)
                        return True
                if self._search_pending_req is not None:
                    if not self._search_keep_selection:
                        self._pending_search_key = (self._search_seq, k)
                    return True
                if self._showing_recent and self._recent_load_inflight_token is not None and self._cur is None:
                    self._pending_search_key = (self._search_seq, k)
                    return True
                self._act_search_key(k)
                return True
        return super().eventFilter(obj, ev)

    # ---------- 打开动作 ----------
    def _release_preview_session_before_open(self, path: str) -> None:
        """Synchronously hand off the render COM apartment before opening a PPT.

        This runs inside the existing background file-operation task.  Waiting in
        the GUI thread would freeze the app; calling ``renderer.shutdown`` here
        would be ineffective because the COM state belongs to RenderWorker.
        """
        if os.path.splitext(path)[1].lower() not in PPT_EXTS:
            return
        release = getattr(self._render, "release_session", None)
        if not callable(release):
            return
        if not bool(release(timeout_sec=6.0)):
            raise renderer_mod.PowerPointHandoffBusy(
                "preview renderer did not release its PowerPoint session"
            )
        ready = getattr(renderer_mod, "wait_for_external_open_ready", None)
        if callable(ready) and not bool(ready(timeout_sec=3.0)):
            raise renderer_mod.PowerPointHandoffBusy(
                "headless preview PowerPoint process is still exiting"
            )

    def _open_file_after_preview_release(self, path: str) -> bool | str:
        try:
            self._release_preview_session_before_open(path)
        except renderer_mod.PowerPointHandoffBusy:
            return "handoff_busy"
        return actions.open_file(path)

    def _open_at_page_after_preview_release(self, path: str, page: int):
        try:
            self._release_preview_session_before_open(path)
        except renderer_mod.PowerPointHandoffBusy:
            return "handoff_busy"
        return actions.open_at_page(path, page)

    def _open_file_path(self, path: str) -> None:
        def _after(ok):
            # Do not immediately recreate a hidden preview COM server while the
            # shell-launched user PowerPoint is still registering in the ROT.
            self._preview_deferred_due_to_busy = False
            if ok == "handoff_busy":
                self._toast("预览进程还在安全退出，请稍后再点一次；没有打开到低清会话。")
            elif ok is None:
                self._toast("打开文件时出错了，请稍后重试")
            elif not ok:
                self._toast("文件已移动或删除")

        if self._run_bg(lambda: self._open_file_after_preview_release(path), _after, "open"):
            self._toast("正在打开文件…")

    def preview_path_in_search(self, path: str) -> None:
        """概览「最近活跃」等入口：切到搜索页并选中这份文件（右侧出预览）。

        概览页本身就挂着「最近修改」结果；那里找到就直接选中，找不到（例如列表被筛选过）
        就按文件名搜一次再选中，保证用户点了就有反应。
        """
        if self._closing or not path:
            return
        if not self.search_box.text().strip() and self._results:
            self._switch_page("search")
            if self._select_path(path):
                return
        name = os.path.basename(path)
        self._pending_select_path = path
        self.search_box.setText(name)
        self._do_search()
        self._switch_page("search")

    def _open_folder_in_explorer(self, folder: str) -> None:
        """打开文件夹本身（不是「文件所在文件夹」），后台执行，网络盘不卡界面。"""
        def _after(ok):
            if not ok:
                self._toast("打不开这个文件夹（可能没有权限或已不存在）")

        def _open():
            if not os.path.isdir(folder):
                return False
            os.startfile(folder)  # type: ignore[attr-defined]
            return True

        self._run_bg(_open, _after, "open")

    def _open_folder_path(self, path: str) -> None:
        def _after(ok):
            if ok is None:
                self._toast("打开文件夹时出错了，请稍后重试")
            elif not ok:
                self._toast("找不到所在文件夹")

        if self._run_bg(lambda: actions.open_folder(path), _after, "open"):
            self._toast("正在打开所在文件夹…")

    def _act_open(self) -> None:
        if self._block_if_search_pending():
            return
        if self._block_if_file_op_active():
            return
        if self._cur:
            self._open_file_path(self._cur.path)

    def _act_folder(self) -> None:
        if self._block_if_search_pending():
            return
        if self._block_if_file_op_active():
            return
        if self._cur:
            self._open_folder_path(self._cur.path)

    def _act_copy_path(self) -> None:
        if self._block_if_search_pending():
            return
        if self._block_if_file_op_active():
            return
        if self._cur:
            self._copy_text_with_toast(self._cur.path, "已复制完整路径")

    def _copy_text_with_toast(self, text: str, message: str) -> None:
        QApplication.clipboard().setText(text)
        self._toast(message)

    def _act_copy_page_text(self) -> None:
        """复制已索引文字；文件库读取放后台，VACUUM/写锁也不能冻住按钮。"""
        if self._block_if_search_pending():
            return
        if not self._cur:
            return
        if self._cur.is_dir or self._cur.status == "filename_only" or self._cur.file_id < 0:
            self._toast("当前结果仅登记文件名，没有可复制的正文；请打开文件查看内容。")
            return
        page = self._view_page
        file_id = self._cur.file_id
        path = self._cur.path
        conn_path = _sqlite_file_path(self._conn)
        if conn_path:
            self._page_text_copy_token += 1
            token = self._page_text_copy_token
            task = BackgroundTask(
                lambda conn_path=conn_path, file_id=file_id, page=page:
                self._load_page_text(conn_path, file_id, page),
                "copy-page-text",
            )
            self._bg_tasks.append(task)
            task.done.connect(
                lambda text, token=token, path=path, file_id=file_id, page=page:
                self._on_page_text_loaded(token, path, file_id, page, text)
            )
            task.finished.connect(
                lambda task=task: self._bg_tasks.remove(task) if task in self._bg_tasks else None
            )
            task.start()
            return
        try:
            text = db.get_page_text(self._conn, file_id, page)
        except Exception:  # noqa: BLE001 取文本失败不致命，提示即可
            _log.warning("复制本页文字失败", exc_info=True)
            text = ""
        if text.strip():
            self._copy_text_with_toast(text, f"已复制第 {page} 页文字（{len(text)} 字）")
        else:
            self._toast(f"第 {page} 页没有可复制的文字")

    @staticmethod
    def _load_page_text(conn_path: str, file_id: int, page: int) -> str:
        conn = db.connect_readonly(conn_path)
        try:
            return db.get_page_text(conn, file_id, page)
        finally:
            conn.close()

    def _on_page_text_loaded(
        self,
        token: int,
        path: str,
        file_id: int,
        page: int,
        text: object,
    ) -> None:
        if (
            self._closing
            or token != self._page_text_copy_token
            or self._cur is None
            or self._cur.path != path
            or self._cur.file_id != file_id
            or self._view_page != page
        ):
            return
        value = str(text or "")
        if value.strip():
            self._copy_text_with_toast(value, f"已复制第 {page} 页文字（{len(value)} 字）")
        else:
            self._toast(f"第 {page} 页没有可复制的文字")

    def _act_copy_clipboard(self) -> None:
        """复制文件本体到剪贴板（Windows CF_HDROP），可粘贴到邮件 / 聊天 / 资源管理器。"""
        if self._block_if_search_pending():
            return
        if self._block_if_file_op_active():
            return
        if not self._cur:
            return
        path = self._cur.path
        self._clipboard_copy_token += 1
        token = self._clipboard_copy_token
        self._check_clipboard_file_exists_bg(path, token)
        self._set_file_clipboard(path)
        self._confirm_file_clipboard(path, token, 4)

    def _check_clipboard_file_exists_bg(self, path: str, token: int) -> None:
        def _after(ok):
            if self._closing or token != self._clipboard_copy_token:
                return
            if ok is False:
                self._toast("文件已移动或删除，剪贴板中的文件可能无法粘贴")

        self._run_bg(lambda: os.path.exists(path), _after, "copy-exists")

    def _copy_file_with_toast(self, path: str) -> None:
        # 存在性检查放后台（网络盘上 exists 可能卡住界面），与「复制到剪贴板」按钮同一条路
        self._clipboard_copy_token += 1
        self._check_clipboard_file_exists_bg(path, self._clipboard_copy_token)
        self._set_file_clipboard(path)
        self._toast("已复制文件，可直接粘贴到邮件或聊天窗口")

    def _set_file_clipboard(self, path: str) -> None:
        QApplication.clipboard().setMimeData(_file_mime_for_path(path))

    def _confirm_file_clipboard(self, path: str, token: int, remaining: int) -> None:
        if self._closing or token != self._clipboard_copy_token:
            return
        md = QApplication.clipboard().mimeData()
        # Qt 回读的本地路径一律是正斜杠（C:/a/b.pptx），而 path 是 C:\a\b.pptx，必须归一化再比
        want = os.path.normcase(os.path.normpath(path))
        ok = md.hasUrls() and any(
            os.path.normcase(os.path.normpath(u.toLocalFile())) == want for u in md.urls()
        )
        if ok:
            self._toast("已复制文件到剪贴板，可粘贴到邮件 / 聊天")
            return
        if remaining <= 0:
            self._toast("剪贴板暂时不可用，请稍后重试")
            return
        self._set_file_clipboard(path)
        QTimer.singleShot(
            50,
            lambda path=path, token=token, remaining=remaining - 1:
                self._confirm_file_clipboard(path, token, remaining),
        )

    def _open_at_page_bg(self, path: str, page: int) -> None:
        def _after(res):
            self._preview_deferred_due_to_busy = False
            if res == "handoff_busy":
                self._toast("预览进程还在安全退出，请稍后再点一次；没有打开到低清会话。")
                return
            if res is None:
                self._toast("打开时出错了，请稍后重试")
                return
            opened, jumped = res
            if not opened:
                self._toast("文件已移动或删除")
            elif not jumped:
                self._toast(f"\u5df2\u6253\u5f00\uff0c\u4f46\u672a\u80fd\u81ea\u52a8\u8df3\u5230\u7b2c {page} \u9875")

        if self._run_bg(
            lambda: self._open_at_page_after_preview_release(path, page),
            _after,
            "open",
        ):
            self._toast(f"\u6b63\u5728\u6253\u5f00\u7b2c {page} \u9875...")

    def _act_goto(self) -> None:
        if self._block_if_search_pending():
            return
        if self._block_if_file_op_active():
            return
        if not self._cur:
            return
        q = self.search_box.text().strip()
        if q:
            history.add_history(q)
            self._refresh_history_model()
        if self._cur.is_dir:
            # 文件夹结果：双击的自然含义是「进到这个文件夹里」，不是拿它当文档跳页。
            # os.startfile 对目录就是在资源管理器里打开它（Everything 也是这个行为）；
            # 「打开文件夹」按钮走的 _open_folder_path 是 /select，会停在父目录并选中它。
            self._open_file_path(self._cur.path)
            return
        if (self._cur.ext or os.path.splitext(self._cur.path)[1]).lower() not in PPT_EXTS:
            ext = (self._cur.ext or os.path.splitext(self._cur.path)[1]).lower()
            kind = "Word" if ext == DOCX_EXT else "PDF" if ext == PDF_EXT else "普通文件"
            self._open_file_path(self._cur.path)
            self._toast(f"{kind} 不支持自动跳页，已按普通方式打开")
            return
        self._open_at_page_bg(self._cur.path, self._view_page)

    def _run_slide_transfer(self, fn, done, operation: str) -> None:
        if (self._closing or getattr(self, "_storage_quit_pending", False)
                or self._block_if_search_pending() or self._block_if_file_op_active()):
            return
        self._active_heavy_op = "ppt-transfer"
        self._set_ops_enabled(False)
        button = self.copy_slide_btn if operation == "复制本页" else self.insert_slide_btn
        button.setText("复制中…" if operation == "复制本页" else "处理中…")
        self._toast(f"正在{operation}…")

        def work():
            try:
                return {"value": fn()}
            except FileNotFoundError:
                return {"error": "源文件已移动或删除，请刷新搜索结果后重试。"}
            except PermissionError:
                return {"error": "源文件被占用或无读取权限，请关闭占用程序或检查权限后重试。"}
            except _lazy_module("ppt_transfer").TransferError as exc:
                return {"error": str(exc)}
            except Exception as exc:
                _log.exception("preview slide transfer failed")
                return {"error": f"{exc}；请确认已安装 Microsoft PowerPoint 且目标 PPT 已打开。"
                                 "若刚执行插入，请先检查目标 PPT，避免重复插入。"}

        def finish(payload):
            # Release before opening the chooser: its confirmed insertion is another task.
            self._active_heavy_op = None
            self.copy_slide_btn.setText("")
            self.insert_slide_btn.setText("插入到当前 PPT")
            self._set_ops_enabled(self._cur is not None)
            self._flush_deferred_preview_if_idle()
            if not isinstance(payload, dict) or "error" in payload:
                error = payload.get("error") if isinstance(payload, dict) else "任务未完成，请检查目标 PPT 后重试。"
                self._toast(f"{operation}失败：{error}")
                return
            done(payload["value"])

        self._run_bg(work, finish, "ppt-transfer")

    def _act_copy_slide(self) -> None:
        if self._cur and not self._cur.is_dir and (self._cur.ext or "").lower() in PPT_EXTS:
            self._copy_preview_slide(self._cur.path, self._view_page)

    def _copy_preview_slide(self, source: str, page: int) -> None:
        self._run_slide_transfer(
            lambda: _lazy_module("ppt_transfer").copy_slide(source, page=page),
            lambda _: self._toast(f"已复制第 {page} 页，到 PPT 左侧缩略图区 Ctrl+V 粘贴"),
            "复制本页",
        )

    def _act_insert_slide(self) -> None:
        if self._cur and not self._cur.is_dir and (self._cur.ext or "").lower() in PPT_EXTS:
            self._insert_preview_slide(self._cur.path, self._view_page)

    def _insert_preview_slide(self, source: str, page: int) -> None:
        def choose(targets):
            if self._closing or getattr(self, "_storage_quit_pending", False):
                return
            if not targets:
                self._toast("没有可编辑的已打开 PPT，请先在 Microsoft PowerPoint 中打开目标文稿。")
                return
            labels = [f"{i + 1}. {t.name} · {t.slides} 页 · {t.full_name}" for i, t in enumerate(targets)]
            label, ok = QInputDialog.getItem(
                self, "选择已打开的 PPT", "在所选 PPT 末尾新增一页（不自动保存）：", labels, 0, False)
            if ok:
                target = targets[labels.index(label)]
                self._run_slide_transfer(
                    lambda: _lazy_module("ppt_transfer").append_slide(source, target, page=page),
                    lambda added: self._toast(f"已插入到《{target.name}》第 {added} 页"),
                    "插入本页",
                )

        self._run_slide_transfer(_lazy_module("ppt_transfer").list_presentations, choose, "读取已打开的 PPT")

    def _activate_result_item(self, item: QListWidgetItem | None) -> None:
        if item is not None and self.result_list.currentItem() is not item:
            self.result_list.setCurrentItem(item)
        self._activate_current_result()

    def _activate_current_result(self) -> None:
        now = time.monotonic()
        if now - self._last_result_activate_at < 0.25:
            return
        self._last_result_activate_at = now
        self._act_goto()

    def _on_activate(self, _item) -> None:
        self._activate_result_item(_item)

    def _run_context_menu_action(self, render_gen: int, callback) -> None:
        if self._block_if_search_pending():
            return
        if self._block_if_file_op_active():
            return
        if render_gen != self._render_gen:
            self._toast("结果已更新，请重新打开右键菜单")
            return
        callback()

    def _context_menu(self, pos) -> None:
        if self._block_if_search_pending():
            return
        if self._block_if_file_op_active():
            return
        item = self.result_list.itemAt(pos)
        if item is None:
            return
        idx = item.data(Qt.UserRole)
        if idx is None or idx >= len(self._results):
            return
        r = self._results[idx]
        is_ppt = not r.is_dir and (r.ext or "").lower() in PPT_EXTS
        if is_ppt and self.result_list.currentItem() is not item:
            # Right-clicking another deck first previews it; never transfer the old deck's page.
            self.result_list.setCurrentItem(item)
        page = self._view_page
        render_gen = self._render_gen
        menu = QMenu(self)
        menu.addAction("打开文件", lambda _checked=False, r=r, gen=render_gen:
                       self._run_context_menu_action(gen, lambda: self._open_file_path(r.path)))
        if is_ppt:
            menu.addAction("打开并跳到命中页", lambda _checked=False, r=r, gen=render_gen:
                           self._run_context_menu_action(
                               gen,
                               lambda: self._open_at_page_bg(
                                   r.path, r.hits[0].page_no if r.hits else 1)))
        menu.addAction("打开所在文件夹", lambda _checked=False, r=r, gen=render_gen:
                       self._run_context_menu_action(gen, lambda: self._open_folder_path(r.path)))
        if is_ppt:
            menu.addAction("复制本页幻灯片", lambda _checked=False, r=r, page=page, gen=render_gen:
                           self._run_context_menu_action(gen, lambda: self._copy_preview_slide(r.path, page)))
            menu.addAction("插入到打开的 PPT…", lambda _checked=False, r=r, page=page, gen=render_gen:
                           self._run_context_menu_action(gen, lambda: self._insert_preview_slide(r.path, page)))
        if str(r.path).lower().endswith(".pptx"):
            menu.addAction("PPT 瘦身体检", lambda _checked=False, r=r, gen=render_gen:
                           self._run_context_menu_action(gen, lambda: self._open_slim_window(r.path)))
        if self._version_mgr is not None:
            menu.addAction("📜 在版本管理中查看版本历史", lambda _checked=False, r=r:
                           self._open_version_window_for(path=r.path))
        menu.addSeparator()
        menu.addAction("复制文件（可粘贴到邮件 / 聊天）\tCtrl+C", lambda _checked=False, r=r, gen=render_gen:
                       self._run_context_menu_action(gen, lambda: self._copy_file_with_toast(r.path)))
        menu.addAction("复制完整路径\tCtrl+Shift+C", lambda _checked=False, r=r, gen=render_gen:
                       self._run_context_menu_action(
                           gen,
                           lambda: self._copy_text_with_toast(r.path, "已复制完整路径")))
        menu.addAction("复制文件名", lambda _checked=False, r=r, gen=render_gen:
                       self._run_context_menu_action(
                           gen,
                           lambda: self._copy_text_with_toast(r.name, "已复制文件名")))
        menu.exec(self.result_list.mapToGlobal(pos))

    def _init_toast(self) -> None:
        """中下方浮层提示：一次性操作反馈不再污染状态栏。"""
        self._toast_hide_token = 0
        self._toast_label = QLabel(self)
        self._toast_label.setObjectName("toast")
        self._toast_label.setAlignment(Qt.AlignCenter)
        self._toast_label.hide()
        self._toast_fx = QGraphicsOpacityEffect(self._toast_label)
        self._toast_label.setGraphicsEffect(self._toast_fx)
        self._toast_fade = QPropertyAnimation(self._toast_fx, b"opacity", self)
        self._toast_fade.setDuration(160)
        self._toast_timer = QTimer(self)
        self._toast_timer.setSingleShot(True)
        self._toast_timer.timeout.connect(self._hide_toast)

    def _reposition_toast(self) -> None:
        lbl = self._toast_label
        x = (self.width() - lbl.width()) // 2
        y = self.height() - lbl.height() - 64  # 悬于状态栏上方
        lbl.move(max(8, x), max(8, y))

    def _toast_with_action(self, msg: str, action_text: str, action) -> None:
        """带一个可点动作的提示（如「打开所在文件夹」）：停留更久，点了就执行。"""
        from PySide6.QtWidgets import QMessageBox
        box = QMessageBox(self)
        box.setWindowTitle("PPT Doctor")
        box.setIcon(QMessageBox.Information)
        box.setText(msg)
        act = box.addButton(action_text, QMessageBox.AcceptRole)
        box.addButton("知道了", QMessageBox.RejectRole)
        box.setDefaultButton(act)
        box.setWindowModality(Qt.NonModal)
        box.buttonClicked.connect(lambda b: action() if b is act else None)
        box.show()

    def _toast(self, msg: str) -> None:
        self._toast_hide_token += 1
        lbl = self._toast_label
        lbl.setText(msg)
        lbl.adjustSize()
        self._reposition_toast()
        lbl.show()
        lbl.raise_()
        self._toast_fade.stop()
        self._toast_fade.setStartValue(self._toast_fx.opacity())
        self._toast_fade.setEndValue(1.0)
        self._toast_fade.start()
        self._toast_timer.start(1800)

    def _hide_toast(self) -> None:
        self._toast_hide_token += 1
        token = self._toast_hide_token
        self._toast_fade.stop()
        self._toast_fade.setStartValue(self._toast_fx.opacity())
        self._toast_fade.setEndValue(0.0)
        self._toast_fade.start()
        QTimer.singleShot(200, lambda token=token: self._finish_hide_toast(token))

    def _finish_hide_toast(self, token: int) -> None:
        if token != self._toast_hide_token:
            return
        try:
            self._toast_label.hide()
        except RuntimeError:
            pass

    # ---------- 版本管理存在感（P0-1：日常静默盾牌 + 仅首次告知） ----------
    def refresh_version_shield(self) -> None:
        """状态栏「版本保护」盾牌：显示已守护文件数，日常静默的存在感。"""
        if getattr(self, "version_shield", None) is None or self._version_mgr is None:
            self._version_shield_inflight_token = None
            return
        if (
            self._version_shield_inflight_token is not None
            and self._version_shield_inflight_token == self._version_shield_token
        ):
            return
        self._version_shield_token += 1
        token = self._version_shield_token
        version_mgr = self._version_mgr
        task = BackgroundTask(
            lambda version_mgr=version_mgr: self._load_version_shield_count(version_mgr),
            "version-shield-refresh",
        )
        self._version_shield_inflight_token = token
        self._bg_tasks.append(task)
        task.done.connect(lambda count, token=token: self._on_version_shield_count(token, count))
        task.finished.connect(
            lambda task=task, token=token: self._finish_version_shield_refresh(task, token))
        task.start()

    def _finish_version_shield_refresh(self, task, token: int) -> None:
        if task in self._bg_tasks:
            self._bg_tasks.remove(task)
        if self._version_shield_inflight_token == token:
            self._version_shield_inflight_token = None

    def _load_version_shield_count(self, version_mgr) -> int:
        try:
            if hasattr(version_mgr, "summary_stats"):
                return int((version_mgr.summary_stats() or {}).get("protected_docs", 0) or 0)
            if hasattr(version_mgr, "list_docs_details"):
                return len(version_mgr.list_docs_details())
            return len(version_mgr.list_docs())
        except Exception:  # noqa: BLE001
            return 0

    def _on_version_shield_count(self, token: int, count: object) -> None:
        if self._closing or token != self._version_shield_token:
            return
        try:
            n = int(count or 0)
        except (TypeError, ValueError):
            n = 0
        self._apply_version_shield_count(n)

    def _apply_version_shield_count(self, n: int) -> None:
        if n > 0:
            self.version_shield.setText(f"🛡️ 版本保护 · {n}")
            self.version_shield.setToolTip(f"已为 {n} 个你改过的 PPT 自动留底，改崩了能找回")
            self.version_shield.show()
        else:
            self.version_shield.hide()

    def _schedule_version_shield_refresh(self) -> None:
        self._version_shield_token += 1
        if self._closing:
            return
        self._version_shield_refresh_timer.setInterval(self._VERSION_SHIELD_REFRESH_MS)
        self._version_shield_refresh_timer.start()

    def _run_version_shield_refresh(self, token: int) -> None:
        if self._closing or token != self._version_shield_token:
            return
        self.refresh_version_shield()

    def _schedule_detail_dot_refresh(self) -> None:
        self._detail_dot_token += 1
        self._detail_dot_timer.setInterval(self._DETAIL_DOT_DELAY_MS)
        self._detail_dot_timer.start()

    def _run_detail_dot_refresh(self, token: int) -> None:
        if self._closing or token != self._detail_dot_token:
            return
        self._refresh_detail_dot()

    def _refresh_detail_dot(self) -> None:
        """选中文件有历史版本时，给「版本」Tab 亮红点；本 session 首次发现时呼吸一次引导。"""
        cur = getattr(self, "_cur", None)
        if self._version_mgr is None or cur is None:
            self._detail_dot_inflight_token = None
            self._detail_dot_inflight_path = None
            self._apply_detail_dot(False)
            return
        token = self._detail_dot_token
        path = cur.path
        version_mgr = self._version_mgr
        self._apply_detail_dot(False)
        if (
            self._detail_dot_inflight_token == token
            and self._detail_dot_inflight_path == path
        ):
            return
        task = BackgroundTask(
            lambda path=path, version_mgr=version_mgr: self._detail_has_versions(path, version_mgr),
            "detail-dot-check",
        )
        self._detail_dot_inflight_token = token
        self._detail_dot_inflight_path = path
        self._bg_tasks.append(task)
        task.done.connect(lambda has, token=token, path=path: self._on_detail_dot_checked(token, path, has))
        task.finished.connect(
            lambda task=task, token=token, path=path: self._finish_detail_dot_check(task, token, path))
        task.start()

    def _finish_detail_dot_check(self, task, token: int, path: str) -> None:
        if task in self._bg_tasks:
            self._bg_tasks.remove(task)
        if self._detail_dot_inflight_token == token and self._detail_dot_inflight_path == path:
            self._detail_dot_inflight_token = None
            self._detail_dot_inflight_path = None

    def _detail_has_versions(self, path: str, version_mgr) -> bool:
        try:
            if hasattr(version_mgr, "list_versions_details"):
                return bool(version_mgr.list_versions_details(path))
            return bool(version_mgr.list_versions(path))
        except Exception:  # noqa: BLE001
            return False

    def _on_detail_dot_checked(self, token: int, path: str, has: object) -> None:
        cur = getattr(self, "_cur", None)
        if self._closing or token != self._detail_dot_token or cur is None or cur.path != path:
            return
        self._apply_detail_dot(bool(has))

    def _apply_detail_dot(self, has: bool) -> None:
        self._detail_dot_has = bool(has)
        bar = self.detail_panel.tabs.tabBar()
        ver_idx = self.detail_panel.version_tab_index()
        if has and self.detail_panel.tabs.currentIndex() != ver_idx:  # 璇︽儏宸叉墦寮€灏变笉鐢ㄧ孩鐐瑰啀鎻愮ず
            rect = bar.tabRect(ver_idx)
            self._detail_dot.move(rect.right() - 14, rect.top() + 3)
            self._detail_dot.show()
            self._detail_dot.raise_()
            # 首次发现 + 窗口可见时才呼吸引导（隐藏到托盘时不浪费动画，留到下次再试）
            if not getattr(self, "_detail_hint_done", False) and self.isVisible():
                self._detail_hint_done = True
                from .spotlight import attention_pulse
                attention_pulse(bar,
                                color=self._tok.get("acc", "#0A84FF"), cycles=2)
        else:
            self._detail_dot.hide()

    def on_version_snapshot(self, path: str, version_id: str) -> None:
        """后台留版事件（经 VersionBridge 队列信号，已切回主线程）。"""
        self._schedule_version_shield_refresh()
        self._index_file_live(path)
        cur = getattr(self, "_cur", None)
        if cur is not None and cur.path == path:
            self._schedule_detail_update(force=True)
            self._schedule_detail_dot_refresh()
        self._pending_version_intro = True
        self._maybe_show_version_intro()

    def on_content_changed(self, path: str) -> None:
        """Word/PDF 保存事件：只实时并入全文索引，不创建 PPT 版本快照。"""
        self._index_file_live(path)

    def _maybe_show_version_intro(self) -> None:
        """首次留版且主窗已露脸时，弹一次聚光灯告知「版本保护」，之后永久静默。"""
        if not getattr(self, "_pending_version_intro", False):
            return
        from ..config import is_version_intro_done, mark_version_intro_done
        if is_version_intro_done():
            self._pending_version_intro = False
            return
        if (not self.isVisible() or self.isMinimized()
                or getattr(self, "_welcome", None) is not None):
            return  # 窗口没露脸 / 欢迎页还在 → 等下次 showEvent 补弹
        self._show_spotlight(
            self.detail_panel.tabs.tabBar(),
            "已自动给你改过的 PPT 留了底 🛡️\n"
            "改崩了、想找回旧版，点这里「版本」就能一键回到任意历史版本。")
        mark_version_intro_done()
        self._pending_version_intro = False

    def _show_spotlight(self, target, text: str) -> None:
        """统一弹聚光灯引导：先关旧的再弹新的，避免叠加 / 泄漏。"""
        old = getattr(self, "_spotlight", None)
        if old is not None:
            try:
                old.hide()
                old.deleteLater()
            except RuntimeError:
                pass  # widget C++ 对象已销毁——AttributeError 等类型错误故意不吞
        from .spotlight import SpotlightOverlay
        self._spotlight = SpotlightOverlay(self.centralWidget(), target, text, tok=self._tok)

    def _show_search_coach(self) -> None:
        """首次欢迎页谢幕后，聚光灯引导搜索框（一生一次，随欢迎页 flag）。"""
        if not self.isVisible() or self.isMinimized() or self._welcome is not None:
            return
        self._show_spotlight(
            self.search_box,
            "在这里输入你 PPT 里写过的字 ↵\n"
            "记得哪页写过什么，就能搜出它在哪个文件、第几页。")

    # ---------- 索引 ----------
    def _index_is_empty(self) -> bool:
        try:
            return db.stats(self._conn, exts=self._enabled_index_exts())["file_count"] == 0
        except Exception:  # noqa: BLE001
            return True

    def _schedule_startup_index_check(self, roots: list[str] | None, workers: int | None) -> None:
        self._startup_index_token += 1
        token = self._startup_index_token
        self._startup_index_check_started_at = time.monotonic()
        self._startup_index_check_decision = "checking"
        self._startup_index_check_error = ""
        conn_path = _sqlite_file_path(self._conn)
        if not conn_path:
            try:
                stats = self._load_status_stats(conn_path)
            except Exception:  # noqa: BLE001
                self._on_startup_index_checked(token, roots, workers, None)
                return
            self._on_startup_index_checked(token, roots, workers, stats)
            return
        task = BackgroundTask(
            lambda conn_path=conn_path: self._load_status_stats(conn_path),
            "startup-index-check",
        )
        self._bg_tasks.append(task)
        task.done.connect(
            lambda payload, token=token, roots=roots, workers=workers:
                self._on_startup_index_checked(token, roots, workers, payload)
        )
        task.finished.connect(
            lambda task=task: self._bg_tasks.remove(task) if task in self._bg_tasks else None)
        task.start()

    #: 全文索引映射全表核对的最长间隔。每次全表核对要把两张 FTS 表的内容表读一遍
    #: （真库 350–500 MB 读盘）；启动时同步的快速核对 + 写入触发器已覆盖日常漂移，
    #: 全表核对只在换版本后和每周一次兜底（2026-12-09 Antigravity 审计 Top2）。
    _FTS_FULL_VERIFY_MAX_AGE_SEC = 7 * 24 * 3600
    _META_FTS_FULL_VERIFY = "fts_full_verify_last"

    def _fts_full_verify_due(self) -> bool:
        try:
            raw = db.meta_value(self._conn, self._META_FTS_FULL_VERIFY, "")
        except Exception:  # noqa: BLE001 读不到就照常核对
            return True
        version, _sep, stamp = raw.partition("@")
        try:
            last = float(stamp)
        except ValueError:
            return True
        # 下界留 1 秒：记账是整秒，读回时允许这点误差；更早的「未来时间」才算时钟回拨
        return version != __version__ or not (-1 <= time.time() - last < self._FTS_FULL_VERIFY_MAX_AGE_SEC)

    def _note_fts_full_verified(self, payload) -> None:
        if payload is None or self._closing:
            return   # 核对抛错（BackgroundTask 交回 None）：下次启动再核
        try:
            db.set_meta(self._conn, self._META_FTS_FULL_VERIFY, f"{__version__}@{int(time.time())}")
            self._conn.commit()
        except Exception:  # noqa: BLE001 记账失败只意味着下次多核一次
            _log.debug("record fts full verify failed", exc_info=True)

    def _schedule_background_fts_verify(self) -> None:
        if self._closing:
            return
        conn_path = _sqlite_file_path(self._conn)
        if not conn_path:
            return
        if not self._fts_full_verify_due():
            return
        task = BackgroundTask(
            lambda conn_path=conn_path: ("repaired" if db.verify_fts_maps_full(conn_path) else "ok"),
            "background-fts-map-verify",
        )
        self._bg_tasks.append(task)
        task.done.connect(self._note_fts_full_verified)
        task.finished.connect(
            lambda task=task: self._bg_tasks.remove(task) if task in self._bg_tasks else None
        )
        task.start()

    def _schedule_known_index_reconcile(self, token: int) -> None:
        """Reconcile only paths already in the DB; never walk whole drives.

        单飞合并：在途时再来的请求只记一笔尾随，结束后最多再补 1 轮。
        """
        if getattr(self, "_known_reconcile_inflight", False):
            self._known_reconcile_pending = True
            self._known_reconcile_pending_token = token
            return
        conn_path = _sqlite_file_path(self._conn)
        if not conn_path:
            self._startup_index_check_error = "known_reconcile_no_db_path"
            return
        extra_dirs: tuple[str, ...] = ()
        capped_roots: tuple[str, ...] = ()
        check_missing = False
        live_max_pending = (
            int(getattr(self._live, "_max_pending", self._LIVE_MAX_PENDING))
            if self._live is not None
            else self._LIVE_MAX_PENDING
        )
        live_pending_fn = getattr(self._live, "pending_count", None) if self._live is not None else None
        live_pending = int(live_pending_fn()) if callable(live_pending_fn) else 0
        can_drain_overflow = (
            self._live is None
            or live_pending <= max(1, live_max_pending // 2)
        )
        extra_map = getattr(self, "_live_overflow_extra_dirs", None)
        cap_map = getattr(self, "_live_overflow_capped_roots", None)
        has_overflow_todo = bool(
            extra_map or cap_map or getattr(self, "_live_overflow_check_missing", False)
        )
        if can_drain_overflow:
            if extra_map:
                extra_dirs = tuple(extra_map.values())
                extra_map.clear()
            if cap_map:
                capped_roots = tuple(cap_map.values())
                cap_map.clear()
            if getattr(self, "_live_overflow_check_missing", False):
                check_missing = True
                self._live_overflow_check_missing = False
        elif has_overflow_todo and self._live is not None:
            # 队列当前仍高于半数水位：挂上泄压门闩，防止本批待办在队列排空后永久搁置
            arm_fn = getattr(self._live, "arm_drain_callback", None)
            if callable(arm_fn):
                arm_fn()
        batch_limit = (
            max(200, live_max_pending // 2)
            if (extra_dirs or capped_roots or check_missing) else 200
        )
        policy_roots = (
            tuple(self._index_roots)
            if getattr(self, "_use_policy_roots", False) and self._index_roots
            else None
        )
        explicit_out = tuple(getattr(self, "_explicit_output_roots", ()) or ())
        use_full_sig = (
            bool(extra_dirs or capped_roots or check_missing)
            or _scan_known_index_changes is _ORIG_SCAN_KNOWN_INDEX_CHANGES
        )
        self._known_reconcile_inflight = True
        task = BackgroundTask(
            (
                lambda conn_path=conn_path, exts=self._enabled_index_exts(),
                extra_dirs=extra_dirs, capped_roots=capped_roots,
                batch_limit=batch_limit, check_missing=check_missing,
                policy_roots=policy_roots, explicit_out=explicit_out:
                _scan_known_index_changes(
                    conn_path, supported_exts=exts,
                    extra_dirs=extra_dirs, capped_roots=capped_roots,
                    limit=batch_limit, check_missing=check_missing,
                    index_roots=policy_roots,
                    explicit_output_roots=explicit_out,
                )
            ) if use_full_sig else (
                lambda conn_path=conn_path, exts=self._enabled_index_exts():
                _scan_known_index_changes(conn_path, supported_exts=exts)
            ),
            "startup-known-file-reconcile",
        )
        self._bg_tasks.append(task)
        task.done.connect(
            lambda payload, token=token, extra_dirs=extra_dirs,
            capped_roots=capped_roots, check_missing=check_missing:
            self._on_known_index_reconciled(
                token, payload, extra_dirs=extra_dirs,
                capped_roots=capped_roots, check_missing=check_missing,
            )
        )
        task.finished.connect(lambda task=task: self._finish_known_index_reconcile(task))
        task.start()

    def _finish_known_index_reconcile(self, task) -> None:
        if task in self._bg_tasks:
            self._bg_tasks.remove(task)
        self._known_reconcile_inflight = False
        if self._known_reconcile_pending and not self._closing:
            self._known_reconcile_pending = False
            self._schedule_known_index_reconcile(self._known_reconcile_pending_token)

    def _on_live_overflow(self) -> None:
        """LiveIndexer 积压封顶 / 泄压：溢出的父目录与删除对账合并进单飞对账分波收拢。"""
        if self._closing:
            return
        if self._live is not None:
            from .live_indexer import fold_capped_overflow_root

            self._live_overflow_check_missing = True
            take_dirs_fn = getattr(self._live, "take_overflow_dirs", None)
            dirs, capped = take_dirs_fn() if callable(take_dirs_fn) else ((), False)
            take_roots_fn = getattr(self._live, "take_overflow_capped_roots", None)
            capped_roots = take_roots_fn() if callable(take_roots_fn) else ()
            extra_map = getattr(self, "_live_overflow_extra_dirs", None)
            if extra_map is None:
                extra_map = {}
                self._live_overflow_extra_dirs = extra_map
            cap_map = getattr(self, "_live_overflow_capped_roots", None)
            if cap_map is None:
                cap_map = {}
                self._live_overflow_capped_roots = cap_map
            for root in capped_roots:
                if root == "*":
                    cap_map["__saturated__"] = "*"
                else:
                    fold_capped_overflow_root(cap_map, root)
            dir_cap = max(1, int(getattr(self._live, "_max_overflow_dirs", 512)))
            for parent in dirs:
                key = os.path.normcase(parent)
                if key not in extra_map:
                    if len(extra_map) < dir_cap:
                        extra_map[key] = parent
                    else:
                        capped = True
                        fold_capped_overflow_root(cap_map, parent)
            if capped:
                self._inventory_dirs_overflowed = True
            pending_fn = getattr(self._live, "pending_count", None)
            pending_now = int(pending_fn()) if callable(pending_fn) else 0
            max_pending_now = int(getattr(self._live, "_max_pending", self._LIVE_MAX_PENDING))
            if pending_now > max(1, max_pending_now // 2):
                arm_fn = getattr(self._live, "arm_drain_callback", None)
                if callable(arm_fn):
                    arm_fn()
                return
        _log.info("live index queue overflow/drain event; scheduling merged known-file reconcile")
        self._schedule_known_index_reconcile(self._startup_index_token)

    def _schedule_full_coverage_scan(self, roots: list[str] | None, reason: str) -> None:
        """Queue a complete but single-worker scan after the startup interaction burst."""
        self._coverage_scan_roots = list(roots) if roots else None
        self._coverage_scan_reason = reason
        self._coverage_scan_timer.setInterval(self._FULL_COVERAGE_DELAY_MS)
        self._coverage_scan_timer.start()

    def _run_scheduled_coverage_scan(self) -> None:
        if self._closing or not self._coverage_scan_reason:
            return
        backoff_rem = self._full_scan_backoff_until - time.time()
        if backoff_rem > 0:
            self._coverage_scan_timer.setInterval(max(100, int(backoff_rem * 1000) + 50))
            self._coverage_scan_timer.start()
            return
        index_busy = self._indexer is not None and self._indexer.isRunning()
        user_busy = (
            self._search_pending_req is not None
            or self._active_heavy_op is not None
            or (self.isVisible() and bool(self.search_box.text().strip()))
        )
        if index_busy or user_busy:
            self._coverage_scan_timer.setInterval(self._FULL_COVERAGE_RETRY_MS)
            self._coverage_scan_timer.start()
            return
        roots = self._coverage_scan_roots
        self._coverage_scan_roots = None
        self._coverage_scan_reason = ""
        self._inventory_dirs_overflowed = False
        self._doc_coverage_pending = False
        self._doc_coverage_pending_reason = ""
        # One parser worker caps automatic coverage at one CPU core. Manual and
        # first-run scans retain their normal parallelism.
        self._starting_automatic_coverage = True
        try:
            self._start_indexing(roots, 1)
        finally:
            self._starting_automatic_coverage = False

    def _restore_live_overflow_todo(
        self,
        extra_dirs: tuple[str, ...],
        check_missing: bool,
        capped_roots: tuple[str, ...] = (),
    ) -> None:
        from .live_indexer import fold_capped_overflow_root

        if check_missing:
            self._live_overflow_check_missing = True
        cap_map = getattr(self, "_live_overflow_capped_roots", None)
        if cap_map is None:
            cap_map = {}
            self._live_overflow_capped_roots = cap_map
        for root in capped_roots:
            fold_capped_overflow_root(cap_map, root)
        if extra_dirs:
            extra_map = getattr(self, "_live_overflow_extra_dirs", None)
            if extra_map is None:
                extra_map = {}
                self._live_overflow_extra_dirs = extra_map
            dir_cap = max(
                1,
                int(getattr(self._live, "_max_overflow_dirs", 512))
                if self._live is not None
                else 512,
            )
            for parent in extra_dirs:
                key = os.path.normcase(parent)
                if key not in extra_map:
                    if len(extra_map) < dir_cap:
                        extra_map[key] = parent
                    else:
                        self._inventory_dirs_overflowed = True
                        fold_capped_overflow_root(cap_map, parent)

    def _on_known_index_reconciled(
        self,
        token: int,
        payload: object,
        *,
        extra_dirs: tuple[str, ...] = (),
        capped_roots: tuple[str, ...] = (),
        check_missing: bool = False,
    ) -> None:
        if self._closing or token != self._startup_index_token:
            return
        if not isinstance(payload, dict):
            self._startup_index_check_error = "known_reconcile_failed"
            if extra_dirs or capped_roots or check_missing:
                # SQLITE_BUSY 等瞬时故障导致对账异常时：恢复溢出目录与删除核查标记并指数退避重试
                self._restore_live_overflow_todo(extra_dirs, check_missing, capped_roots)
                failures = min(6, int(getattr(self, "_known_reconcile_failures", 0)) + 1)
                self._known_reconcile_failures = failures
                delay_ms = min(5000, 100 * (2 ** (failures - 1)))
                QTimer.singleShot(delay_ms, self._on_live_overflow)
            return
        self._known_reconcile_failures = 0
        paths = [p for p in payload.get("paths", []) if isinstance(p, str) and p]
        pending_paths = [
            p for p in payload.get("pending_paths", []) if isinstance(p, str) and p
        ]
        self._startup_known_checked = int(payload.get("checked", 0) or 0)
        self._startup_known_changed = len(paths) + len(pending_paths)
        self._startup_known_remaining = int(payload.get("remaining", 0) or 0)
        for path in paths:
            self._submit_live_index(path)
        if self._startup_known_remaining > 0 and (extra_dirs or capped_roots or check_missing):
            if check_missing:
                self._live_overflow_check_missing = True
            if capped_roots:
                from .live_indexer import fold_capped_overflow_root

                cap_map = getattr(self, "_live_overflow_capped_roots", None)
                if cap_map is None:
                    cap_map = {}
                    self._live_overflow_capped_roots = cap_map
                for root in capped_roots:
                    fold_capped_overflow_root(cap_map, root)
            if self._live is not None:
                if extra_dirs:
                    # 同一波溢出目录还有未选进本批的候选：塞回 LiveIndexer 待本批消化完再续一轮
                    self._live.seed_overflow_dirs(extra_dirs)
                self._live.arm_drain_callback()
            else:
                QTimer.singleShot(20, self._on_live_overflow)
        elif bool(payload.get("capped_walk_truncated")):
            # 超大规模目录爆发超出 4096 目录有界展开上限：始终保持用户原有 self._index_roots 不缩小，
            # 仅受失败退避约束（不受 24h 断档冷却限制），无退避时 30s 内启动补扫。
            self._doc_coverage_pending = True
            self._doc_coverage_pending_reason = "live_dirs_capped"
            self._inventory_dirs_overflowed = True
            self._arm_doc_coverage_timer_for_due("live_dirs_capped", honor_cooldown=False)
        self._queue_pending_index_resume(pending_paths)

    def _queue_pending_index_resume(self, paths: list[str]) -> None:
        """Resume interrupted first-build work gradually in this session."""
        queued = set(self._startup_pending_queue)
        for path in paths:
            if path not in queued:
                self._startup_pending_queue.append(path)
                queued.add(path)
        if not self._startup_pending_queue or self._closing:
            return
        if self._startup_pending_timer is None:
            self._startup_pending_timer = QTimer(self)
            self._startup_pending_timer.setInterval(1500)
            self._startup_pending_timer.timeout.connect(self._resume_one_pending_index)
        self._resume_one_pending_index()
        if self._startup_pending_queue and not self._startup_pending_timer.isActive():
            self._startup_pending_timer.start()

    def _resume_one_pending_index(self) -> None:
        if self._closing or not self._startup_pending_queue:
            if self._startup_pending_timer is not None:
                self._startup_pending_timer.stop()
            return
        self._submit_live_index(self._startup_pending_queue.popleft())
        if not self._startup_pending_queue and self._startup_pending_timer is not None:
            self._startup_pending_timer.stop()

    def _on_startup_index_checked(
        self,
        token: int,
        roots: list[str] | None,
        workers: int | None,
        payload: object,
    ) -> None:
        if self._closing or token != self._startup_index_token:
            return
        stats = dict(payload or {}) if isinstance(payload, dict) else {}
        self._startup_index_check_last_ms = (
            (time.monotonic() - self._startup_index_check_started_at) * 1000.0
            if self._startup_index_check_started_at else 0.0
        )
        try:
            file_count = int(stats.get("file_count", 0))
        except (TypeError, ValueError):
            file_count = 0
        try:
            page_count = int(stats.get("page_count", 0))
        except (TypeError, ValueError):
            page_count = 0
        status_counts = stats.get("status_counts") if isinstance(stats.get("status_counts"), dict) else {}
        try:
            pending_count = int(stats.get("pending_count", status_counts.get("pending", 0)))
        except (TypeError, ValueError):
            pending_count = 0
        self._index_rebuild_reason = str(stats.get("index_rebuild_reason") or "")
        try:
            last_completed_scan_at = float(stats.get("last_completed_scan_at", 0) or 0)
        except (TypeError, ValueError):
            last_completed_scan_at = 0.0
        try:
            last_known_reconcile_at = float(stats.get("last_known_reconcile_at", 0) or 0)
        except (TypeError, ValueError):
            last_known_reconcile_at = 0.0
        stored_scan_policy = str(stats.get("scan_policy_version") or "")
        completed_feature_signature = str(
            stats.get("completed_feature_signature") or ""
        )
        from ..scanner import SCAN_POLICY_VERSION

        last_reconcile_at = max(last_completed_scan_at, last_known_reconcile_at)
        self._last_full_scan_wall = max(self._last_full_scan_wall, last_completed_scan_at)
        self._startup_index_check_last_files = file_count
        self._startup_index_check_last_pages = page_count
        self._startup_index_check_last_pending = pending_count
        if int(stats.get("inventory_leftover_count", 0) or 0) > 0:
            # 迁移 + 自愈：全盘文件名已经搬到平铺索引，SQLite 里的盘点行一律是历史包袱
            # （老版本开过「索引所有文件」的用户会带着几十万行升上来）。后台清掉，
            # 这正是那 1.19 GB 的来源。内容类型的行不在清理范围内，PPT 一行不动。
            self._purge_inventory_rows()
        if not isinstance(payload, dict):
            self._startup_index_check_error = "stats_unavailable"
        if file_count <= 0:
            self._startup_index_check_decision = "start_scan_rebuild" if self._index_rebuild_reason else "start_scan"
            self._start_indexing(roots, workers)
            return
        if stored_scan_policy != SCAN_POLICY_VERSION:
            self._startup_index_check_decision = "schedule_full_coverage_upgrade"
            self._apply_status_stats(None, stats)
            self._schedule_full_coverage_scan(roots, "scan_policy_upgrade")
            return
        current_feature_signature = self._current_index_feature_signature()
        if completed_feature_signature != current_feature_signature:
            if feature_signature_needs_rescan(
                completed_feature_signature, current_feature_signature
            ):
                self._startup_index_check_decision = "schedule_full_coverage_feature_change"
                self._apply_status_stats(None, stats)
                self._schedule_full_coverage_scan(roots, "feature_change")
                return
            # 只是关掉了「索引所有文件」：内容口径没变，盘点行由上面的自愈清理负责，
            # 直接认账新签名，不让用户白等一次全盘扫描。
            set_completed_index_feature_signature(current_feature_signature)
            completed_feature_signature = current_feature_signature
        if time.time() - last_completed_scan_at >= self._FULL_COVERAGE_INTERVAL_SEC:
            self._startup_index_check_decision = "schedule_full_coverage"
            self._apply_status_stats(None, stats)
            self._schedule_full_coverage_scan(roots, "periodic_coverage")
            return
        if pending_count > 0:
            self._startup_index_check_decision = "reconcile_known"
            self._apply_status_stats(None, stats)
            self._schedule_known_index_reconcile(token)
            return
        if time.time() - last_reconcile_at >= self._KNOWN_RECONCILE_INTERVAL_SEC:
            self._startup_index_check_decision = "reconcile_known"
            self._apply_status_stats(None, stats)  # old index stays instantly searchable
            self._schedule_known_index_reconcile(token)
            return
        self._startup_index_check_decision = "use_existing"
        self._apply_status_stats(None, stats)

    def _index_file_live(self, path: str) -> None:
        """watcher 捕获保存 → 把这一个文件并入搜索索引（无需重扫全盘）。

        生产（有后台 live 线程）：仅入队即返回，**绝不在主线程 parse / 写库**——
        否则会抢后台 IndexWorker 的 SQLite 写锁（最长等 8s）把 UI 顶成「未响应」。
        无 live 线程（do_index=False 的测试）：同步兜底，保持可测。
        """
        # 全盘扫描一轮可能走一小时，新存的 PPT 不能等它结束。两者都在后台线程写库，
        # WAL 下只是轮流拿写锁，碰不到界面线程。
        self._submit_live_index(path)

    def _submit_live_index(self, path: str) -> None:
        if self._live is not None:
            self._live.submit(path)  # 后台线程 parse+写库，完成经 indexed 信号回主线程
            return
        from .. import indexer
        try:
            ok = indexer.index_single(
                self._conn,
                path,
                explicit_output_roots=self._explicit_output_roots,
                # 单文件实时并入只管内容索引；文件名索引是整份重建的，
                # 单个文件的增删由下一轮扫描收拢（见 _reconcile_inventory_dir）
                index_all_files=False,
            )
        except Exception:  # noqa: BLE001
            _log.warning("live index failed %s", path, exc_info=True)
            return
        if ok:
            self._after_live_index()

    def _flush_deferred_live_index(self) -> None:
        if self._closing or not self._live_deferred_paths:
            return
        batch_size = min(self._LIVE_FLUSH_BATCH, len(self._live_deferred_paths))
        for _ in range(batch_size):
            path = self._live_deferred_paths.pop()
            self._submit_live_index(path)
        if self._live_deferred_paths and not self._closing:
            QTimer.singleShot(self._LIVE_FLUSH_YIELD_MS, self._flush_deferred_live_index)

    def _on_live_indexed(self, path: str) -> None:
        """后台 live 线程索引完一个文件（信号已切回主线程）→ 刷新状态 / 结果。"""
        self._after_live_index()

    def _waiting_for_first_match(self, query: str) -> bool:
        """Only shorten the wait for a finished, still-visible zero-hit search."""
        return bool(
            query and self._last_query_text == query
            and self._search_pending_req is None and not self._results_raw
            and not self._debounce.isActive() and self.empty_hint.isVisible()
            and not self._sugg_btns["retry"].isVisible()
        )

    def _invalidate_name_store(self) -> None:
        if self._search_worker is not None:
            self._search_worker.invalidate_name_store()

    def _after_name_index_update(self) -> None:
        """文件名层更新后刷新「全部文件」结果。开发机上热层每秒都在重写，若每次都把
        2.5 秒去抖计时器往后推，刷新就永远轮不到；已经排上了就不再推迟。"""
        if self._live_refresh.isActive():
            self._live_refresh_pending = True
            return
        self._after_live_index()

    def _after_live_index(self) -> None:
        if self._closing:
            return
        self._index_status_cache = None
        if self._tray_standby:
            # 托盘待机：不排刷新定时器、不查库刷状态栏，只记脏，唤起时各补一次
            self._status_stale = True
            self._mark_view_stale_for_standby()
            return
        self._live_refresh_pending = True
        self._live_status_refresh.start()  # 合并 watcher 风暴下的状态 DB 查询
        # 批量保存时不能让后一个文件把先前已排好的刷新一直往后推。
        # 到点后仍由 _do_live_refresh 遵守输入礼让和后台重搜间隔。
        if not self._live_refresh.isActive():
            if self._waiting_for_first_match(self.search_box.text().strip()):
                self._schedule_live_refresh(self._EMPTY_REFRESH_DEBOUNCE_MS)
            else:
                self._schedule_live_refresh()

    def _schedule_live_refresh(self, delay_ms: int | None = None) -> None:
        """安排一次 live 尾刷新；重复调用只移动同一个 single-shot timer。"""
        if self._closing:
            return
        delay = self._LIVE_REFRESH_DEBOUNCE_MS if delay_ms is None else max(1, int(delay_ms))
        self._live_refresh.setInterval(delay)
        self._live_refresh.start()

    def _do_live_refresh(self) -> None:
        """live 索引去抖到点：把风暴期间累积的新文件一次性并入当前视图。"""
        if self._closing:
            return
        if self._tray_standby:
            # 窗口藏在托盘：不重搜、不刷概览、不排重试定时器，记脏等唤起
            self._mark_view_stale_for_standby()
            self._live_refresh_pending = False
            self._live_refresh.stop()
            return
        if self._search_pending_req is not None and self.search_box.text().strip():
            self._live_refresh_after_search = True
            return
        query = self.search_box.text().strip()
        refreshes_dashboard = (
            not query
            and getattr(self, "dashboard", None) is not None
            and self._showing_recent
        )
        if query or refreshes_dashboard:
            # 搜索页和空查询仪表盘共用同一个后台刷新预算。窗口内不执行，但 dirty latch
            # 不会被清掉；按最早允许时刻重新调度，保证最后一个 watcher 事件不会丢。
            now = time.monotonic()
            not_before = self._last_bg_research_ts + self._BG_RESEARCH_MIN_INTERVAL_SEC
            if query:
                grace = (self._EMPTY_INPUT_GRACE_SEC if self._waiting_for_first_match(query)
                         else self._USER_INPUT_GRACE_SEC)
                not_before = max(not_before, self._last_user_input_ts + grace)
            remaining = not_before - now
            if remaining > 0:
                self._schedule_live_refresh(int(remaining * 1000 + 0.999))
                return
            self._last_bg_research_ts = now
            self._live_refresh_pending = False
        if query:
            self._refresh_search_passive()
        elif refreshes_dashboard:
            self._show_recent(dashboard_force_refresh=True, recent_force_refresh=True)  # 空搜索停在仪表盘 → 新文件并入后刷新统计

    def _start_indexing(self, roots: list[str] | None, workers: int | None) -> bool:
        if hasattr(self, "_coverage_scan_timer"):
            self._coverage_scan_timer.stop()
            self._coverage_scan_roots = None
            self._coverage_scan_reason = ""
        if self._indexer is not None and self._indexer.isRunning():
            self._toast("正在扫描中，请稍候…")
            return False
        self._current_scan_automatic = bool(getattr(self, "_starting_automatic_coverage", False))
        if not self._current_scan_automatic:
            # 用户（或首建）主动发起的扫描不受自动退避限制，并把退避清零
            self._full_scan_failures = 0
            self._full_scan_backoff_until = 0.0
        if roots:
            self._index_roots = self._resolve_index_roots(roots)
            self._explicit_output_roots = explicit_project_output_roots(
                self._index_roots
            )
        roots = self.index_roots()
        # 完整扫描会把此刻之前的所有变动一并收进来，攒着的脏目录与溢出标记就此作废；
        # 扫描期间的新变动照常记，扫完再增量对账。
        if hasattr(self, "_dirty_inventory_dirs"):
            self._dirty_inventory_dirs.clear()
            self._inventory_dirs_overflowed = False
            self._doc_coverage_pending = False
            self._doc_coverage_pending_reason = ""
        # 两个低优先级隔离 worker 是“速度/前台流畅”折中上限；显式传入更大值
        # 也不允许应用把八个解析进程同时压到用户的 PowerPoint 上。
        worker_count = max(1, min(2, int(workers))) if workers is not None else 2
        self._indexer = IndexWorker(
            self._db_path,
            roots,
            workers=worker_count,
            background_priority=True,
            supported_exts=self._enabled_index_exts(),
            compute_groups=self._smart_grouping_enabled,
            feature_signature=self._current_index_feature_signature(),
            # 全盘文件名从此走平铺索引，不再往 SQLite 写盘点行——那 175 万行是
            # 1.19 GB 的来源。index_all_files 这条旧路留着但不再启用。
            index_all_files=False,
            build_name_index=self._index_all_files_enabled,
        )
        self._indexer.progress.connect(self._on_index_progress)
        self._indexer.finished_index.connect(self._on_index_done)
        self._indexer.finished.connect(self._flush_deferred_live_index)
        self._index_started_at = time.monotonic()
        self._index_search_ready = False
        self._index_last_done = 0
        self._index_last_total = 0
        self._index_last_current = ""
        self._index_last_summary = None
        self._index_progress_last_ui_at = 0.0
        self._index_progress_last_phase = None
        self._index_rate_ema = 0.0
        self._index_rate_last_done = 0
        self._index_rate_last_at = self._index_started_at
        self._index_status_cache = None
        # 记录本轮扫描是否带着「索引所有文件」启动：扫描中关开关时收尾要补 purge
        self._index_scan_had_inventory = self._index_all_files_enabled
        self.type_rail.hide()  # 避免建库写锁期间在 GUI 线程反复查 type_counts
        self.index_phase_label.setText("升级" if self._index_rebuild_reason else "查找文件")
        self.index_phase_label.show()
        self.index_count_label.setText("准备中")
        self.index_count_label.show()
        self.pct_label.clear()
        self.pct_label.hide()
        self.index_bar.setRange(0, 0)
        self.index_bar.show()
        self.status_dot.hide()
        if self._index_rebuild_reason:
            self.status_label.setText("正在升级索引：需要重新整理一次，不影响你同时搜索")
        elif self._index_all_files_enabled:
            # 全盘文件名盘点量级提示：首轮会登记几十万级文件名，耗时明显更长
            self.status_label.setText(
                f"正在查找文件：{', '.join(roots)} · 首次建立索引需要一些时间，不影响你同时搜索")
        else:
            self.status_label.setText(f"正在查找文件：{', '.join(roots)} · 不影响你同时搜索")
        self._indexer.start()
        return True

    @staticmethod
    def _format_remaining(seconds: float) -> str:
        seconds = max(0, int(round(seconds)))
        if seconds < 60:
            return f"约 {seconds} 秒"
        minutes, sec = divmod(seconds, 60)
        if minutes < 60:
            return f"约 {minutes} 分 {sec:02d} 秒"
        hours, minutes = divmod(minutes, 60)
        return f"约 {hours} 小时 {minutes:02d} 分"

    def _update_index_rate(self, done: int, total: int, now: float) -> tuple[float, float | None]:
        if total <= 0:
            return 0.0, None
        if self._index_progress_last_phase != "index":
            self._index_rate_last_done = done
            self._index_rate_last_at = now
            self._index_rate_ema = 0.0
            return 0.0, None
        delta_done = done - self._index_rate_last_done
        delta_t = now - self._index_rate_last_at
        if delta_done > 0 and delta_t > 0.05:
            instant = delta_done / delta_t
            self._index_rate_ema = (
                instant if self._index_rate_ema <= 0
                else self._index_rate_ema * 0.72 + instant * 0.28
            )
            self._index_rate_last_done = done
            self._index_rate_last_at = now
        eta = (
            max(0, total - done) / self._index_rate_ema
            if self._index_rate_ema > 0 and done < total else 0.0
        )
        return self._index_rate_ema, eta

    def _on_index_progress(self, done: int, total: int, cur: str) -> None:
        if self._closing:
            return
        self._status_refresh_token += 1
        self._index_last_done = done
        self._index_last_total = total
        self._index_last_current = cur
        phase = "scan" if total < 0 else "index"
        now = time.monotonic()
        rate, eta = self._update_index_rate(done, total, now)
        force_ui = done >= total > 0 or phase != self._index_progress_last_phase
        if (
            not force_ui
            and self._index_progress_last_ui_at
            and (now - self._index_progress_last_ui_at) * 1000 < self._INDEX_PROGRESS_UI_MS
        ):
            return
        self._index_progress_last_ui_at = now
        self._index_progress_last_phase = phase
        self.status_dot.hide()
        self.type_rail.hide()
        self.index_phase_label.show()
        self.index_count_label.show()
        self.index_bar.show()
        self._update_welcome_progress(done, total, cur)
        preserve_search_status = self._search_pending_req is not None
        if total < 0:
            self.index_bar.setRange(0, 0)
            self.index_phase_label.setText("升级" if self._index_rebuild_reason else "查找文件")
            found = re.search(r"发现\s*([\d,]+)", str(cur or ""))
            if found:
                self.index_count_label.setText(f"发现 {found.group(1)}")
            elif done > 0:
                self.index_count_label.setText(f"已整理 {done:,}")
            else:
                self.index_count_label.setText("查找中")
            self.pct_label.clear()
            self.pct_label.hide()
            self.status_label.setToolTip(str(cur or ""))
            if not preserve_search_status:
                prefix = "升级索引中" if self._index_rebuild_reason else "正在查找文件"
                self.status_label.setText(f"{prefix} · 不影响你同时搜索")
        else:
            self.index_bar.setRange(0, max(1, total))
            self.index_bar.setValue(done)
            self.index_phase_label.setText("升级" if self._index_rebuild_reason else "建立索引")
            self.index_count_label.setText(f"{done:,} / {total:,}")
            self.pct_label.setText(f"{int(done / max(1, total) * 100)}%")
            self.pct_label.show()
            self.status_label.setToolTip(str(cur or ""))
            if not preserve_search_status:
                speed = f" · {rate:.1f} 个/秒" if rate > 0 else ""
                remaining = (
                    f" · 预计剩余 {self._format_remaining(eta)}"
                    if eta is not None and done < total else ""
                )
                self.status_label.setText(
                    f"正在建立索引{speed}{remaining} · 不影响你同时搜索"
                )
        if self._name_index_error and not preserve_search_status:
            self.status_label.setText(
                self.status_label.text() + f" · 上次查找文件失败：{self._name_index_error}")

    def _update_welcome_progress(self, done: int, total: int, cur: str) -> None:
        if self._welcome is None:
            return
        if total < 0:
            found = re.search(r"发现\s*([\d,]+)", str(cur or ""))
            if found:
                self._welcome.update_progress(int(found.group(1).replace(",", "")))
        else:
            self._welcome.update_progress(done, total)

    def _remember_name_index_result(self, summary: dict | None) -> None:
        if summary is not None:
            if summary.get("name_index_error"):
                self._name_index_error = str(summary["name_index_error"])
            elif "name_index_entries" in summary:
                self._name_index_error = ""
        self.name_index_retry_btn.setVisible(bool(self._name_index_error))

    def _on_index_done(self, summary: dict) -> None:
        if self._closing:
            return
        self._index_search_ready = True
        self._index_last_summary = dict(summary or {})
        self._remember_name_index_result(summary)
        self._invalidate_name_store()
        self._schedule_standby_reslim()
        if self._welcome is not None:
            self._welcome.finish_index(summary)
        self._index_status_cache = None
        error = str((summary or {}).get("error") or "")
        cancelled = bool(int((summary or {}).get("cancelled", 0) or 0))
        if not error and not cancelled:
            self._last_full_scan_wall = time.time()
            self._full_scan_failures = 0
            self._full_scan_backoff_until = 0.0
        else:
            # 失败或中途取消：不更新上次全扫时间，同时按指数退避推迟下一次「自动」全扫，
            # 否则溢出标记仍在时对账定时器会每 15 秒重排一次全盘扫描
            self._full_scan_failures = int(getattr(self, "_full_scan_failures", 0)) + 1
            backoff = min(
                self._FULL_SCAN_BACKOFF_MAX_SEC,
                self._FULL_SCAN_BACKOFF_BASE_SEC * (2 ** (self._full_scan_failures - 1)),
            )
            self._full_scan_backoff_until = time.time() + backoff
            if error and getattr(self, "_current_scan_automatic", False):
                # 自动补漏全扫失败：保留补漏标记（或非全文件模式下按退避定时重排），仅等退避不等 24h 冷却
                self._doc_coverage_pending = True
                self._doc_coverage_pending_reason = "automatic_retry_backoff"
                self._inventory_dirs_overflowed = True
                if not self._index_all_files_enabled:
                    self._arm_doc_coverage_timer_for_due(
                        "automatic_retry_backoff", honor_cooldown=False
                    )
        if error or cancelled:
            self.index_bar.hide()
            self.index_phase_label.hide()
            self.index_count_label.hide()
            self.type_rail.hide()
            self._close_type_conn()
            self.pct_label.clear()
            self.pct_label.hide()
            self.status_dot.hide()
            self.status_label.setToolTip("")
            if error:
                self.status_label.setText(
                    f"建立索引遇到问题，已有结果仍可搜索 · {error}"
                )
            else:
                self.status_label.setText("建立索引已暂停，已完成的结果仍可搜索")
            if self._name_index_error:
                self.status_label.setText(
                    self.status_label.text() + f" · 查找文件失败：{self._name_index_error}")
            return
        if not self._index_all_files_enabled and getattr(
            self, "_index_scan_had_inventory", False
        ):
            # 扫描期间用户在设置里关了「索引所有文件」：关开关那一下的即时 purge
            # 清不掉在途扫描之后写入的盘点行，扫描收尾在这里补一次（后台线程）
            self._purge_inventory_rows()
        self._index_scan_had_inventory = False
        completed_signature = str((summary or {}).get("feature_signature") or "")
        if (
            completed_signature
            and completed_signature == self._current_index_feature_signature()
        ):
            set_completed_index_feature_signature(completed_signature)
        if self._index_rebuild_reason:
            try:
                db.delete_meta(self._conn, db.META_INDEX_REBUILD_REASON)
                self._conn.commit()
            except Exception:  # noqa: BLE001
                pass
            self._index_rebuild_reason = ""
        self.index_bar.hide()
        self.index_phase_label.hide()
        self.index_count_label.hide()
        self.type_rail.hide()
        self._close_type_conn()
        self.pct_label.clear()
        self.pct_label.hide()
        self.status_label.setToolTip("")
        celebrate = not getattr(self, "_index_celebrated", False)
        if celebrate:
            self._index_celebrated = True
        if getattr(self, "_tray_standby", False):
            # 托盘待机：不在隐藏态查库刷状态栏或重建最近/概览卡片，唤起时补刷
            self._status_stale = True
            self._dashboard_stale = True
            if celebrate:
                self._pending_index_celebrate = True
            self._mark_view_stale_for_standby()
            return
        self._refresh_status(summary, celebrate=celebrate)
        if self.search_box.text().strip():
            self._after_live_index()
        if not self.search_box.text().strip():
            self._show_recent(dashboard_force_refresh=True, recent_force_refresh=True)  # 索引完成后刷新最近（用户还没开始搜时，纳入新索引的文件）
    def _load_status_stats(self, conn_path: str | None) -> dict:
        exts = self._enabled_index_exts()
        if conn_path:
            own = db.connect_readonly(conn_path)
            try:
                stats = dict(db.stats(own, exts=exts))
                stats["index_rebuild_reason"] = db.meta_value(own, db.META_INDEX_REBUILD_REASON)
                stats["last_completed_scan_at"] = db.meta_value(own, db.META_LAST_COMPLETED_SCAN_AT, "0")
                stats["last_known_reconcile_at"] = db.meta_value(
                    own, db.META_LAST_KNOWN_RECONCILE_AT, "0")
                stats["scan_policy_version"] = db.meta_value(
                    own, db.META_SCAN_POLICY_VERSION, "")
                stats["last_scan_unreadable_dirs"] = db.meta_value(
                    own, db.META_LAST_SCAN_UNREADABLE_DIRS, "0")
                stats["last_scan_error_examples"] = db.meta_value(
                    own, db.META_LAST_SCAN_ERROR_EXAMPLES, "")
                stats["last_scan_error_paths"] = db.meta_value(
                    own, db.META_LAST_SCAN_ERROR_PATHS, "")
                stats["type_counts"] = db.type_counts(own)
                stats["completed_feature_signature"] = (
                    get_completed_index_feature_signature()
                )
                # 启动自愈自检：仅开关关闭时才需要数残留（全表 COUNT，避免开关开启时白付）
                stats["inventory_leftover_count"] = (
                    _count_inventory_leftovers(own)
                    if not self._index_all_files_enabled else 0
                )
                return stats
            finally:
                own.close()
        stats = dict(db.stats(self._conn, exts=exts))
        stats["index_rebuild_reason"] = db.meta_value(self._conn, db.META_INDEX_REBUILD_REASON)
        stats["last_completed_scan_at"] = db.meta_value(self._conn, db.META_LAST_COMPLETED_SCAN_AT, "0")
        stats["last_known_reconcile_at"] = db.meta_value(
            self._conn, db.META_LAST_KNOWN_RECONCILE_AT, "0")
        stats["scan_policy_version"] = db.meta_value(
            self._conn, db.META_SCAN_POLICY_VERSION, "")
        stats["last_scan_unreadable_dirs"] = db.meta_value(
            self._conn, db.META_LAST_SCAN_UNREADABLE_DIRS, "0")
        stats["last_scan_error_examples"] = db.meta_value(
            self._conn, db.META_LAST_SCAN_ERROR_EXAMPLES, "")
        stats["last_scan_error_paths"] = db.meta_value(
            self._conn, db.META_LAST_SCAN_ERROR_PATHS, "")
        stats["type_counts"] = db.type_counts(self._conn)
        stats["completed_feature_signature"] = get_completed_index_feature_signature()
        stats["inventory_leftover_count"] = (
            _count_inventory_leftovers(self._conn)
            if not self._index_all_files_enabled else 0
        )
        return stats

    def _refresh_status(self, summary: dict | None = None, *, celebrate: bool = False) -> None:
        if summary is None and not celebrate and getattr(self, "_tray_standby", False):
            # 托盘待机：状态栏没人看，不为它查库；唤起时补一次
            self._status_stale = True
            return
        payload_summary = dict(summary or {}) if summary else None
        if (
            payload_summary is None
            and not celebrate
            and self._status_refresh_inflight_token is not None
            and self._status_refresh_inflight_token == self._status_refresh_token
        ):
            return
        self._status_refresh_token += 1
        token = self._status_refresh_token
        conn_path = _sqlite_file_path(self._conn)
        if not conn_path:
            try:
                stats = self._load_status_stats(conn_path)
            except Exception as e:  # noqa: BLE001
                self._apply_status_error(token, e)
                return
            self._on_status_stats_loaded(token, payload_summary, celebrate, {"stats": stats})
            return
        task = BackgroundTask(
            lambda conn_path=conn_path: {"stats": self._load_status_stats(conn_path)},
            "index-status-refresh",
        )
        self._status_refresh_inflight_token = token
        self._bg_tasks.append(task)
        task.done.connect(
            lambda payload, token=token, summary=payload_summary, celebrate=celebrate:
                self._on_status_stats_loaded(token, summary, celebrate, payload)
        )
        task.finished.connect(
            lambda task=task, token=token: self._finish_status_refresh(task, token))
        task.start()

    def _finish_status_refresh(self, task, token: int) -> None:
        if task in self._bg_tasks:
            self._bg_tasks.remove(task)
        if self._status_refresh_inflight_token == token:
            self._status_refresh_inflight_token = None

    def _on_status_stats_loaded(self, token: int, summary: dict | None, celebrate: bool, payload: object) -> None:
        if self._closing or token != self._status_refresh_token:
            return
        if not isinstance(payload, dict) or "stats" not in payload:
            self._apply_status_error(token, RuntimeError("stats unavailable"))
            return
        stats = dict(payload.get("stats") or {})
        self._apply_status_stats(summary, stats)
        if celebrate:
            try:
                n = int(stats.get("file_count", 0))
            except (TypeError, ValueError):
                n = 0
            if (
                n > 0
                and self._search_pending_req is None
                and self.isVisible()
                and not self.isMinimized()
            ):
                self._toast(f"✓ 已整理好 {n} 个 PPT，搜搜看你写过的字吧")

    def _apply_status_stats(self, summary: dict | None, stats: dict) -> None:
        self._remember_name_index_result(summary)
        self._index_status_cache = dict(stats)
        self._index_status_cache_at = time.monotonic()
        if self._search_pending_req is not None:
            return
        # \u5c31\u7eea\u6001\uff08\u8bbe\u8ba1 F\uff09\uff1a\u300c\u7d22\u5f15\u5c31\u7eea\uff1aN \u4e2a\u6587\u4ef6 \u00b7 M \u9875\u300d+ \u5404\u7c7b\u578b\u5206\u5e03\uff0c\u66ff\u6389\u65e7\u7684\u300c\u5f85\u8865\u5efa/\u66f4\u65b0/\u79fb\u9664\u300d\u9ed1\u8bdd
        per_ext = stats.get("type_counts") or {}
        parts = []
        for label, bucket_exts, _color in self._enabled_type_buckets():
            total = sum(per_ext.get(e.lower(), (0, 0))[1] for e in bucket_exts)
            if total > 0:
                parts.append(f"{label} {total:,}")
        dist = (" \u00b7 " + " \u00b7 ".join(parts)) if parts else ""
        try:
            unreadable = int(
                (summary or {}).get(
                    "unreadable_dirs",
                    stats.get("last_scan_unreadable_dirs", 0),
                )
                or 0
            )
        except (TypeError, ValueError):
            unreadable = 0
        coverage_paths = (summary or {}).get(
            "scan_error_paths",
            stats.get("last_scan_error_paths", ""),
        )
        if isinstance(coverage_paths, (list, tuple)):
            coverage_paths = [str(path) for path in coverage_paths]
        else:
            coverage_paths = str(coverage_paths or "").splitlines()
        coverage_paths = [path for path in coverage_paths if path]
        self.status_dot.show()
        self.status_label.setText(
            f"\u7d22\u5f15\u5c31\u7eea\uff1a{stats.get('file_count', 0)} \u4e2a\u6587\u4ef6 \u00b7 {stats.get('page_count', 0)} \u9875{dist}"
       )
        if self._name_index_error:
            self.status_label.setText(f"PPT 内容可搜 · 查找文件失败：{self._name_index_error}")
        examples = (summary or {}).get(
            "scan_error_examples",
            stats.get("last_scan_error_examples", ""),
        )
        if isinstance(examples, (list, tuple)):
            examples = "\n".join(str(path) for path in examples)
        else:
            examples = str(examples or "")
        # 无权限文件夹静默跳过：不在界面提示，只在数量变化时记一行日志备查
        self.status_label.setToolTip("")
        if unreadable and unreadable != self._scan_unreadable_dirs:
            _log.info("scan skipped %d unreadable folders, e.g. %s",
                      unreadable, "; ".join((coverage_paths or examples.splitlines())[:5]))
        self._scan_unreadable_dirs = unreadable
        # 常驻「上次索引 HH:mm」：上次全量索引完成时间，提示数据新鲜度
        try:
            last_scan_at = float(stats.get("last_completed_scan_at", 0) or 0)
        except (TypeError, ValueError):
            last_scan_at = 0.0
        if last_scan_at > 0:
            last_dt = datetime.datetime.fromtimestamp(last_scan_at)
            fmt = "%H:%M" if last_dt.date() == datetime.datetime.now().date() else "%m-%d %H:%M"
            self.last_index_label.setText(f"上次索引 {last_dt.strftime(fmt)}")
            self.last_index_label.show()
        else:
            self.last_index_label.hide()

    def _apply_status_error(self, token: int, error: Exception) -> None:
        if self._closing or token != self._status_refresh_token:
            return
        if self._search_pending_req is not None:
            return
        self.status_dot.hide()
        self.status_label.setText(f"数据库读取异常：{error}")

    # ---------- 生命周期 ----------
    def force_quit(self) -> None:
        """真正退出（绕过托盘最小化），让更新 helper 接管文件替换 + 重启。

        close() 触发 _shutdown() 正常收尾线程并释放 PowerPoint COM / 文件句柄，
        随后 QApplication.quit() 确保进程退出（即使托盘图标驻留），
        helper 的 Wait-Process 才会返回、继续替换。
        """
        if not getattr(self, "_storage_force_quit", False):
            self._tray_before_quit = self._to_tray_on_close
        self._to_tray_on_close = False
        self._storage_force_quit = True
        self.close()
        if not getattr(self, '_storage_quit_pending', False):
            QApplication.quit()

    def _file_task_pending(self) -> bool:
        # An action lock without a registered worker cannot deliver finished.
        return self._active_heavy_op in self._FILE_OPS and any(
            getattr(task, "_label", "") == self._active_heavy_op for task in self._bg_tasks
        )

    def _storage_transaction_pending(self) -> bool:
        # 等 done 回调交付传输结果、finished 清理后才放行，不能只看 isRunning。
        if self._file_task_pending():
            return True
        labels = {'vault-storage-configure', 'vault-capacity-update'}
        if not getattr(self, '_transfer_quit_timed_out', False):
            labels.add('ppt-transfer')
            if self._active_heavy_op == 'ppt-transfer':
                return True
        return any(getattr(task, '_label', '') in labels for task in self._bg_tasks)

    def _finish_storage_quit(self) -> None:
        if self._closing or not getattr(self, '_storage_quit_pending', False):
            return
        file_deadline = getattr(self, "_file_quit_deadline", None)
        if (file_deadline is not None and self._file_task_pending()
                and time.monotonic() >= file_deadline):
            # Do not tear down a running QThread or leave an invisible quit request.
            if getattr(self, "_storage_force_quit", False):
                self._to_tray_on_close = self._tray_before_quit
            self._storage_quit_pending = self._storage_force_quit = False
            self._file_quit_deadline = None
            message = "文件操作仍在进行，已取消退出。请等操作完成后再退出。"
            self.statusBar().showMessage(message, 10000)
            notify = getattr(self, "_tray_notice", None)
            if not self.isVisible() and callable(notify):
                notify("PPT Doctor", message)
            return
        deadline = getattr(self, '_storage_quit_deadline', None)
        if (deadline is not None and time.monotonic() >= deadline
                and not getattr(self, '_transfer_quit_timed_out', False)):
            self._transfer_quit_timed_out = True
            _log.warning('ppt-transfer quit wait timed out after %.0f seconds; allowing shutdown',
                         self._PPT_TRANSFER_QUIT_WAIT_SEC)
        if (self._storage_transaction_pending()
                or (getattr(self, '_transfer_quit_wait_result', False)
                    and not getattr(self, '_transfer_quit_timed_out', False)
                    and self._toast_timer.isActive())):
            # 传输结果沿用现有提示的显示时长，避免刚报告成功/失败就把窗口关掉。
            QTimer.singleShot(100, self._finish_storage_quit)
            return
        self._storage_quit_pending = False
        self.close()
        if getattr(self, '_storage_force_quit', False):
            QApplication.quit()

    def closeEvent(self, e):  # noqa: N802
        # 关到托盘也要存：那是最常见的「关窗」动作，不存的话下次从托盘唤起又变回默认尺寸。
        self._save_window_geometry()
        if self._to_tray_on_close:
            e.ignore()
            self.hide()
            return
        if self._storage_transaction_pending():
            e.ignore()
            self._transfer_quit_wait_result = (
                self._active_heavy_op == 'ppt-transfer'
                or any(getattr(t, '_label', '') == 'ppt-transfer' for t in self._bg_tasks))
            message = ('正在完成幻灯片复制/插入，结果返回后自动退出…'
                       if self._transfer_quit_wait_result
                       else '正在安全完成版本库设置，完成后自动退出…')
            file_pending = self._file_task_pending()
            if file_pending:
                message = "正在完成文件操作，完成后自动退出…"
            self.statusBar().showMessage(message)
            if not getattr(self, '_storage_quit_pending', False):
                self._storage_quit_pending = True
                self._file_quit_deadline = (
                    time.monotonic() + self._FILE_QUIT_WAIT_SEC if file_pending else None)
                self._storage_quit_deadline = (
                    time.monotonic() + self._PPT_TRANSFER_QUIT_WAIT_SEC
                    if self._transfer_quit_wait_result else None)
                QTimer.singleShot(100, self._finish_storage_quit)
            return
        self._shutdown()
        e.accept()

    def _shutdown(self) -> None:
        if self._closing:
            return
        self._closing = True
        screenshot = getattr(self, "_screenshot_window", None)
        if screenshot is not None:
            screenshot.close()
        from ..ocr_session import session as ocr_session
        ocr_session.close()
        # 素材页嵌在主窗里收不到 closeEvent：由主窗统一让它停后台读取、关闭素材包句柄
        mat_shutdown = getattr(getattr(self, "_material_tab", None), "shutdown", None)
        if callable(mat_shutdown):
            try:
                mat_shutdown()
            except Exception:  # noqa: BLE001 best-effort cleanup
                _log.exception("material tab did not shut down cleanly")
        # The updater exits through ``force_quit`` instead of the tray action.
        # Keep optional watchers/version reconciliation tied to the window's
        # single shutdown path so an update can never leave background threads
        # alive while the helper waits for this process to disappear.
        feature_runtime = getattr(self, "_feature_runtime", None)
        if feature_runtime is not None:
            try:
                feature_runtime.stop()
            except Exception:  # noqa: BLE001 best-effort process cleanup
                _log.exception("feature runtime did not stop cleanly")
        app = QApplication.instance()
        if app is not None:
            try:
                app.removeEventFilter(self)
            except RuntimeError:
                pass
        self._render_gen += 1
        self._close_type_conn()  # 关分类型计数用的只读连接
        if self._search_worker is not None:
            self._search_worker.stop()
            self._search_worker.wait(self._SEARCH_SHUTDOWN_WAIT_MS)
        # 增量更新的检查/下载线程：显式 stop+wait+terminate，防「QThread 运行中被析构」崩溃
        # （它们也在 _bg_tasks 里走 light 预算，但那只 wait 不 terminate，下载>1s 关窗会崩）
        if getattr(self, "_updater", None) is not None:
            sd = getattr(self._updater, "shutdown", None)
            if callable(sd):
                sd()
        light_elapsed_ms = 0.0
        # Cancel tasks that have not acquired a background slot yet. Running
        # file operations remain untouched and still receive their normal wait.
        for t in list(self._bg_tasks):
            stop = getattr(t, "stop", None)
            if callable(stop):
                try:
                    stop()
                except RuntimeError:
                    pass
        for t in list(self._bg_tasks):
            wait = getattr(t, "wait", None)
            if callable(wait):
                timeout_ms = self._bg_task_shutdown_wait_ms(t)
                if not self._is_heavy_bg_task(t):
                    remaining_ms = max(0, self._BG_LIGHT_SHUTDOWN_TOTAL_WAIT_MS - int(light_elapsed_ms))
                    timeout_ms = min(timeout_ms, remaining_ms)
                    before = time.monotonic()
                    wait(timeout_ms)
                    light_elapsed_ms += max(0.0, (time.monotonic() - before) * 1000.0)
                else:
                    wait(timeout_ms)
        if self._live is not None:
            self._live.stop()
            self._live.wait(3000)
        if self._indexer is not None:
            self._indexer.stop()
            self._indexer.wait(5000)
        if self._owns_render:
            self._render.stop()
        if self._owns_render:
            if not self._render.wait(3000):
                abort = getattr(self._render, "abort_inflight", None)
                if callable(abort):
                    try:
                        abort()
                    except Exception:  # noqa: BLE001 best-effort exit cleanup
                        pass
                if not self._render.wait(5000):
                    _log.error("render worker did not stop after isolated renderer abort")

    def _bg_task_shutdown_wait_ms(self, task) -> int:
        if (getattr(task, '_label', '') == 'ppt-transfer'
                and getattr(self, '_transfer_quit_timed_out', False)):
            return 0  # 已用完传输等待预算，不再叠加重任务等待。
        if self._is_heavy_bg_task(task):
            return self._BG_HEAVY_SHUTDOWN_WAIT_MS
        return self._BG_LIGHT_SHUTDOWN_WAIT_MS

    def _is_heavy_bg_task(self, task) -> bool:
        label = getattr(task, "_label", "")
        return label in self._BG_HEAVY_LABELS
