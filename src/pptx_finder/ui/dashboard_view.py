"""库概览仪表盘（零搜索默认首屏）。

极光玻璃布局下的"驾驶舱"：KPI 大数字 + 主题分布环形图 + 最近活跃列表 + 库构成条形 +
本周改动趋势。数据优先取真实 db / version_mgr 统计，取不到则合理占位。图表自绘并跟随
主窗 `_tok` 变色。集成进主窗：无搜索词时显示本视图，有结果时隐藏（QStackedWidget 切换）。

仅 UI 层：不触碰搜索 / 版本 / 后台线程逻辑，只读 db 统计。
"""
from __future__ import annotations

import datetime
import logging
import os
import time

from PySide6.QtCore import QRectF, Qt, QTimer
from PySide6.QtGui import QColor, QFont, QPainter, QPen
from PySide6.QtWidgets import (
    QFrame, QGridLayout, QHBoxLayout, QLabel, QPushButton, QVBoxLayout, QWidget,
)
try:
    from shiboken6 import isValid as _qt_is_valid
except Exception:  # noqa: BLE001
    def _qt_is_valid(_obj) -> bool:
        return True

from ..config import PPT_EXTS
from .bg_task import BackgroundTask


def human_bytes(n) -> str:
    """延迟导入 health：它连带 stats / report_insights（年度报告词频），首屏用不到。"""
    from ..health import human_bytes as _impl
    return _impl(n)



_log = logging.getLogger(__name__)

_WEEK_LABELS = ["一", "二", "三", "四", "五", "六", "日"]


def _seg_colors(tok: dict) -> list[QColor]:
    base = QColor(tok.get("acc", "#0A84FF"))
    acc2 = QColor(tok.get("accd", base.name()))
    return [base, base.lighter(135), base.darker(122), acc2, base.lighter(165)]


def _rgb_of(tok: dict) -> tuple[int, int, int]:
    return (int(tok.get("hl_r", 10)), int(tok.get("hl_g", 132)), int(tok.get("hl_b", 255)))


def _ink(tok: dict, i: int) -> str:
    return tok.get(f"ink{i + 1}", ("#F0EEFC", "#C8C2E8", "#948CC0", "#6A6298")[i])


def _health_color(score: int, tok: dict) -> str:
    if score >= 85:
        return tok.get("grn", "#34c759")
    if score >= 60:
        return "#ff9f0a"
    return "#ff453a"


def _scan_health_summary(conn) -> dict | None:
    """后台顺带算一份库健康摘要（仅卡片所需字段）。失败返回 None，绝不打断仪表盘。"""
    if conn is None:
        return None
    from .. import health as _health
    try:
        r = _health.scan_health(conn, exts=PPT_EXTS)  # 仪表盘库健康只算 PPT
        return {
            "score": r.score,
            "deck_count": r.deck_count,
            "dup_groups": r.duplicate_groups_count,
            "dup_redundant": r.duplicate_redundant,
            "reclaimable": r.duplicate_reclaimable,
            "zombie": r.zombie_count,
            "parse_failed": r.parse_failed,
        }
    except Exception:  # noqa: BLE001
        _log.warning("health scan failed in dashboard", exc_info=True)
        return None


def _conn_path(conn) -> str | None:
    try:
        row = conn.execute("PRAGMA database_list").fetchone()
        if row is None:
            return None
        path = row["file"] if hasattr(row, "keys") else row[2]
        return path or None
    except Exception:  # noqa: BLE001
        return None


def _version_summary(version_mgr) -> dict[str, int | bool]:
    if version_mgr is None:
        return {
            "available": False,
            "protected_docs": 0,
            "total_versions": 0,
            "rollback_docs": 0,
        }
    try:
        if hasattr(version_mgr, "summary_stats"):
            raw = version_mgr.summary_stats() or {}
            return {
                "available": True,
                "protected_docs": int(raw.get("protected_docs", 0) or 0),
                "total_versions": int(raw.get("total_versions", 0) or 0),
                "rollback_docs": int(raw.get("rollback_docs", 0) or 0),
            }
        docs = (
            version_mgr.list_docs_details()
            if hasattr(version_mgr, "list_docs_details")
            else version_mgr.list_docs()
        )
        return {
            "available": True,
            "protected_docs": len(docs),
            "total_versions": 0,
            "rollback_docs": 0,
        }
    except Exception:  # noqa: BLE001
        return {
            "available": False,
            "protected_docs": 0,
            "total_versions": 0,
            "rollback_docs": 0,
        }


class _Donut(QWidget):
    """主题/构成占比环形图：data=[(label, value), ...]。"""

    def __init__(self, view: "DashboardView"):
        super().__init__()
        self._view = view
        self.setMinimumHeight(150)

    def paintEvent(self, e):  # noqa: N802
        data = self._view._topics
        if not data:
            return
        tok = self._view._tok()
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        rct = QRectF(self.rect())
        size = min(rct.width(), rct.height(), 230) - 12  # 封顶：大窗口下环不会撑成一大坨
        if size <= 0:
            p.end()
            return
        cx, cy = rct.center().x(), rct.center().y()
        thick = size * 0.20
        arc = QRectF(cx - size / 2 + thick / 2, cy - size / 2 + thick / 2, size - thick, size - thick)
        total = sum(v for _, v in data) or 1
        cols = _seg_colors(tok)
        start = 90 * 16
        for i, (_, v) in enumerate(data):
            span = -int(360 * 16 * v / total)
            p.setPen(QPen(cols[i % len(cols)], thick, Qt.SolidLine, Qt.FlatCap))
            p.drawArc(arc, start, span)
            start += span
        p.setPen(QColor(_ink(tok, 0)))
        p.setFont(QFont("Consolas", max(8, int(size * 0.14)), QFont.Bold))
        p.drawText(QRectF(cx - size / 2, cy - size * 0.16, size, size * 0.2),
                   Qt.AlignCenter, f"{int(total):,}")
        p.setPen(QColor(_ink(tok, 2)))
        p.setFont(QFont("Microsoft YaHei", max(8, int(size * 0.052))))
        p.drawText(QRectF(cx - size / 2, cy + size * 0.02, size, size * 0.16),
                   Qt.AlignCenter, "份 PPT")
        p.end()


class _HBars(QWidget):
    """库构成水平条形：data=[(label, value), ...]。"""

    def __init__(self, view: "DashboardView"):
        super().__init__()
        self._view = view
        self.setMinimumHeight(140)

    def paintEvent(self, e):  # noqa: N802
        data = self._view._folders
        if not data:
            return
        tok = self._view._tok()
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        rct = QRectF(self.rect())
        mx = max((v for _, v in data), default=1) or 1
        ar, ag, ab = _rgb_of(tok)
        n = len(data)
        rowh = min(rct.height() / n, 40)  # 文件夹少时不把一根条撑满整卡
        bx = min(170, max(96, int(rct.width() * 0.32)))
        bw = rct.width() - bx - 44
        if bw <= 0:
            p.end()
            return
        for i, (lab, v) in enumerate(data):
            h = min(rowh * 0.4, 14)
            y = i * rowh + (rowh - h) / 2
            p.setPen(QColor(_ink(tok, 1)))
            p.setFont(QFont("Microsoft YaHei", 9))
            fm = p.fontMetrics()
            p.drawText(QRectF(0, i * rowh, bx - 8, rowh), Qt.AlignRight | Qt.AlignVCenter,
                       fm.elidedText(str(lab), Qt.ElideLeft, bx - 8))
            p.setPen(Qt.NoPen)
            p.setBrush(QColor(ar, ag, ab, 38))
            p.drawRoundedRect(QRectF(bx, y, bw, h), h / 2, h / 2)
            p.setBrush(QColor(ar, ag, ab, 235))
            p.drawRoundedRect(QRectF(bx, y, bw * v / mx, h), h / 2, h / 2)
            p.setPen(QColor(_ink(tok, 2)))
            p.setFont(QFont("Consolas", 9))
            p.drawText(QRectF(bx + bw + 4, i * rowh, 40, rowh),
                       Qt.AlignLeft | Qt.AlignVCenter, str(v))
        p.end()


class _Spark(QWidget):
    """本周改动趋势柱：7 个值（周一→周日）。"""

    def __init__(self, view: "DashboardView"):
        super().__init__()
        self._view = view
        self.setMinimumHeight(70)

    def paintEvent(self, e):  # noqa: N802
        week = self._view._week
        if not week:
            return
        tok = self._view._tok()
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        rct = QRectF(self.rect())
        if not any(week):
            # 复用上面已开的画笔：同一个控件上再开第二支 QPainter 会直接崩溃
            p.setPen(QColor(_ink(tok, 3)))
            p.setFont(QFont("Microsoft YaHei", 9))
            p.drawText(QRectF(self.rect()), Qt.AlignCenter, "本周还没有改动过的 PPT")
            p.end()
            return
        mx = max(week) or 1
        n = len(week)
        ar, ag, ab = _rgb_of(tok)
        gap = 8
        bw = (rct.width() - gap * (n - 1)) / n
        if bw <= 0:
            p.end()
            return
        today_wd = datetime.date.today().weekday()
        for i, v in enumerate(week):
            bh = (rct.height() - 16) * v / mx
            x = i * (bw + gap)
            top = rct.height() - 14 - bh
            cur = i == today_wd
            p.setPen(Qt.NoPen)
            p.setBrush(QColor(ar, ag, ab, 245 if cur else 130))
            p.drawRoundedRect(QRectF(x, top, bw, bh), 3, 3)
            p.setPen(QColor(_ink(tok, 3)))
            p.setFont(QFont("Microsoft YaHei", 7))
            p.drawText(QRectF(x, rct.height() - 13, bw, 12), Qt.AlignCenter, _WEEK_LABELS[i])
        p.end()


class DashboardView(QWidget):
    """库概览首屏。`win` 提供 `_tok`（主题）/ `_conn`（db）/ `_version_mgr`（可 None）。

    refresh()：重算真实统计 + 重绘（主窗在切到首屏 / 切主题 / 索引完成时调）。
    """
    _REFRESH_MIN_INTERVAL_MS = 1000

    def __init__(self, win):
        super().__init__()
        self.setObjectName("dashView")
        self._win = win
        # 数据缓存（图表 paintEvent 读取；refresh 重算）
        self._topics: list[tuple[str, int]] = []
        self._folders: list[tuple[str, int]] = []
        self._week: list[int] = [0] * 7
        self._recent: list[tuple[str, str, str]] = []
        self._health: dict | None = None
        self._last_refresh_at = 0.0
        self._refresh_token = 0
        self._refresh_apply_token = 0
        self._refresh_inflight_token: int | None = None
        self._refresh_inflight_force = False
        self._pending_refresh_force = False
        self._refresh_tasks: list[BackgroundTask] = []
        self._parent_bg_tasks = getattr(win, "_bg_tasks", None)
        if not isinstance(self._parent_bg_tasks, list):
            self._parent_bg_tasks = None
        self._build()
        self._apply_data()
        self._restyle()

    def _tok(self) -> dict:
        return getattr(self._win, "_tok", {}) or {}

    # ---------- 布局 ----------
    def _build(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(24, 18, 24, 18)  # v2.0：页面贴边铺满后由概览自己留白
        root.setSpacing(14)

        head = QHBoxLayout()
        h1 = QLabel("库概览")
        h1.setObjectName("dashTitle")
        head.addWidget(h1)
        self._sub = QLabel("你的 PPT 资产全景")
        self._sub.setObjectName("dashSub")
        head.addWidget(self._sub)
        head.addStretch(1)
        root.addLayout(head)

        # KPI 行
        kpi = QHBoxLayout()
        kpi.setSpacing(14)
        self._kpi_nums: list[QLabel] = []
        self._kpi_labs: list[QLabel] = []
        self._kpi_subs: list[QLabel] = []
        kpi_tips = ("查看最近修改的 PPT", "打开版本管理，挑一份回到旧版本",
                    "去搜索：任意一页里的字都能搜到", "查看最近修改的 PPT")
        for i in range(4):
            card = _ClickCard(lambda i=i: self._open_kpi(i))
            card.setToolTip(kpi_tips[i])
            cl = QVBoxLayout(card)
            cl.setContentsMargins(18, 14, 18, 14)
            cl.setSpacing(2)
            num = QLabel("")
            num.setObjectName("kpiNumAcc" if i == 0 else "kpiNum")
            lab = QLabel("")
            lab.setObjectName("kpiLab")
            sub = QLabel("")
            sub.setObjectName("kpiSub")
            cl.addWidget(num)
            cl.addWidget(lab)
            cl.addWidget(sub)
            self._kpi_nums.append(num)
            self._kpi_labs.append(lab)
            self._kpi_subs.append(sub)
            kpi.addWidget(card)
        root.addLayout(kpi)

        # 库健康 banner（点击进体检中心）
        root.addWidget(self._build_health_banner())

        # 2x2 图表网格
        charts = QWidget()
        charts.setObjectName("dashCharts")
        grid = QGridLayout(charts)
        grid.setContentsMargins(0, 0, 0, 0)
        grid.setSpacing(14)
        self._card_topic = self._topic_card()
        self._card_recent = self._recent_card()
        self._card_folder = self._folder_card()
        self._card_week = self._week_card()
        # 库里不足 5 份 PPT 时，三张统计图数据过少：左侧换成摘要卡，右侧「最近活跃」仍保留以便直接打开已有文档
        self._few_card = self._build_few_card()
        self._few_card.hide()
        grid.addWidget(self._card_topic, 0, 0)
        grid.addWidget(self._few_card, 0, 0)
        grid.addWidget(self._card_recent, 0, 1)
        grid.addWidget(self._card_folder, 1, 0)
        grid.addWidget(self._card_week, 1, 1)
        grid.setColumnStretch(0, 1)
        grid.setColumnStretch(1, 1)
        grid.setRowStretch(0, 1)
        grid.setRowStretch(1, 1)
        self._charts_grid = grid
        self._charts = charts
        root.addWidget(charts, 1)

    #: 少于这个份数时，用摘要卡代替四张空图
    FEW_DOCS = 5

    def _build_few_card(self) -> QFrame:
        w, layout = self._card("库里的 PPT 还不多")
        self._few_text = QLabel("")
        self._few_text.setObjectName("dashSub")
        self._few_text.setWordWrap(True)
        layout.addWidget(self._few_text)
        row = QHBoxLayout()
        row.setSpacing(8)
        go = QPushButton("去搜索")
        go.setObjectName("primary")
        go.setCursor(Qt.PointingHandCursor)
        go.clicked.connect(lambda: self._open_kpi(2))
        scope = QPushButton("调整索引范围")
        scope.setCursor(Qt.PointingHandCursor)
        scope.clicked.connect(self._open_index_scope)
        row.addWidget(go)
        row.addWidget(scope)
        row.addStretch(1)
        layout.addLayout(row)
        layout.addStretch(1)
        return w

    def _open_index_scope(self) -> None:
        fn = getattr(self._win, "open_settings_page", None)
        if callable(fn):
            fn("索引范围")

    def _card(self, title: str) -> tuple[QFrame, QVBoxLayout]:
        w = QFrame()
        w.setObjectName("dashCard")
        layout = QVBoxLayout(w)
        layout.setContentsMargins(18, 15, 18, 16)
        layout.setSpacing(9)
        t = QLabel(title)
        t.setObjectName("dashCardT")
        layout.addWidget(t)
        return w, layout

    def _topic_card(self) -> QFrame:
        w, layout = self._card("新鲜度 · 按最后修改时间")
        row = QHBoxLayout()
        self._donut = _Donut(self)
        row.addWidget(self._donut, 1)
        self._leg_box = QVBoxLayout()
        self._leg_box.setSpacing(7)
        self._leg_rows: list[tuple[QLabel, QLabel, QLabel]] = []
        for _ in range(5):
            r = QHBoxLayout()
            r.setSpacing(8)
            dot = QLabel("●")
            nm = QLabel("")
            nm.setObjectName("legName")
            pc = QLabel("")
            pc.setObjectName("legPc")
            pc.setMinimumWidth(44)
            pc.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
            r.addWidget(dot)
            r.addWidget(nm, 1)
            r.addWidget(pc)
            self._leg_box.addLayout(r)
            self._leg_rows.append((dot, nm, pc))
        row.addLayout(self._leg_box, 1)
        layout.addLayout(row, 1)
        return w

    def _recent_card(self) -> QFrame:
        w, layout = self._card("最近活跃")
        self._rec_box = QVBoxLayout()
        self._rec_box.setSpacing(7)
        layout.addLayout(self._rec_box)
        layout.addStretch(1)
        return w

    def _folder_card(self) -> QFrame:
        w, layout = self._card("最近改动集中在 · 按文件夹")
        self._hbars = _HBars(self)
        layout.addWidget(self._hbars, 1)
        return w

    def _week_card(self) -> QFrame:
        w, layout = self._card("本周活跃 · 改动趋势")
        self._spark = _Spark(self)
        layout.addWidget(self._spark, 1)
        self._week_shield = QLabel("")
        self._week_shield.setObjectName("dashSub")
        self._week_shield.setWordWrap(True)
        self._week_shield.linkActivated.connect(lambda _link: self._open_version_settings())
        layout.addWidget(self._week_shield)
        return w

    def _build_health_banner(self) -> QFrame:
        """库健康横条：一眼看见重复/僵尸/可回收，点击直达体检中心。"""
        w = _ClickCard(self._open_health)  # 整条可点
        w.setToolTip("点击打开库体检中心：重复回收 / 僵尸 / 终版诅咒 / 解析失败")
        lay = QHBoxLayout(w)
        lay.setContentsMargins(18, 12, 18, 12)
        lay.setSpacing(12)
        icon = QLabel("🩺")
        icon.setStyleSheet("font-size:22px;background:transparent;")
        lay.addWidget(icon)
        col = QVBoxLayout()
        col.setSpacing(1)
        t = QLabel("库健康体检")
        t.setObjectName("dashCardT")
        col.addWidget(t)
        self._health_status = QLabel("点击给整个库做次体检")
        self._health_status.setObjectName("dashSub")
        self._health_status.setWordWrap(True)
        col.addWidget(self._health_status)
        lay.addLayout(col, 1)
        self._health_score = QLabel("")
        self._health_score.setObjectName("kpiNum")
        self._health_score.setMinimumWidth(72)
        self._health_score.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self._health_score.setToolTip("库健康分（0-100）")
        lay.addWidget(self._health_score)
        arrow = QLabel("›")
        arrow.setObjectName("dashSub")
        arrow.setStyleSheet("font-size:24px;font-weight:700;background:transparent;")
        lay.addWidget(arrow)
        return w

    def _open_kpi(self, i: int) -> None:
        """KPI 卡片是入口：文档数/本周改动 → 最近修改列表；可回退 → 版本页；页数 → 去搜索。"""
        win = self._win
        if i == 1:
            if callable(getattr(win, "_version_feature_enabled", None)) and win._version_feature_enabled():
                win._switch_page("version")
            else:
                self._open_version_settings()
            return
        if callable(getattr(win, "_switch_page", None)):
            win._switch_page("search")
        if i == 2 and callable(getattr(win, "focus_search", None)):
            win.focus_search()

    def _open_health(self) -> None:
        fn = getattr(self._win, "_open_health_center", None)
        if callable(fn):
            fn()

    def _version_is_enabled(self) -> bool:
        fn = getattr(self._win, "_version_feature_enabled", None)
        return bool(fn()) if callable(fn) else getattr(self._win, "_version_mgr", None) is not None

    def _open_version_settings(self) -> None:
        fn = getattr(self._win, "open_settings_page", None)
        if callable(fn):
            fn("功能")

    def _render_health(self, h: dict | None) -> None:
        if not h or not h.get("deck_count"):
            self._health_status.setText("点击给整个库做次体检")
            self._health_score.setText("")
            return
        score = int(h.get("score", 100))
        self._health_score.setText(str(score))
        self._health_score.setStyleSheet(
            f"color:{_health_color(score, self._tok())}; font-weight:800; background:transparent;")
        bits = []
        if h.get("dup_redundant"):
            bits.append(f"重复 {h.get('dup_groups', 0)} 组可回收 {human_bytes(h.get('reclaimable', 0))}")
        if h.get("zombie"):
            bits.append(f"僵尸 {h['zombie']}")
        if h.get("parse_failed"):
            bits.append(f"解析失败 {h['parse_failed']}")
        self._health_status.setText("　·　".join(bits) if bits else "库很健康，没发现明显问题 ✅")

    # ---------- 数据 ----------
    def schedule_refresh(self, *, force: bool = False, delay_ms: int = 0) -> None:
        """把统计重算推迟到事件循环空档，并合并短时间内的重复请求。"""
        if not self._ui_alive():
            return
        self._refresh_token += 1
        token = self._refresh_token
        self._pending_refresh_force = self._pending_refresh_force or force
        QTimer.singleShot(delay_ms, lambda token=token: self._run_scheduled_refresh(token))

    def _run_scheduled_refresh(self, token: int) -> None:
        if not self._ui_alive():
            return
        if token != self._refresh_token:
            return
        force = self._pending_refresh_force
        self._pending_refresh_force = False
        self.refresh(force=force)

    def refresh(self, *, force: bool = False) -> None:
        """重算真实统计并刷新 KPI/列表/图表（取不到则占位，绝不抛异常打断 UI）。"""
        if not self._ui_alive():
            return
        now = time.monotonic()
        if (
            not force
            and self._last_refresh_at
            and (now - self._last_refresh_at) * 1000 < self._REFRESH_MIN_INTERVAL_MS
        ):
            self._restyle()
            return
        if self._refresh_inflight_token is not None and (self._refresh_inflight_force or not force):
            self._restyle()
            return
        self._last_refresh_at = now
        self._refresh_apply_token += 1
        token = self._refresh_apply_token
        conn = self._conn()
        conn_path = _conn_path(conn) if conn is not None else None
        fallback_conn = conn if conn is not None and conn_path is None else None
        vm = getattr(self._win, "_version_mgr", None)
        task = BackgroundTask(
            lambda conn_path=conn_path, fallback_conn=fallback_conn, vm=vm: self._build_payload(
                conn_path=conn_path,
                fallback_conn=fallback_conn,
                version_mgr=vm,
            ),
            "dashboard-refresh",
            None,
        )
        self._refresh_inflight_token = token
        self._refresh_inflight_force = force
        self._track_refresh_task(task)
        task.done.connect(lambda payload, token=token: self._on_refresh_payload(token, payload))
        task.finished.connect(lambda task=task, token=token: self._forget_refresh_task(task, token))
        task.start()

    def _conn(self):
        return getattr(self._win, "_conn", None)

    def _ui_alive(self) -> bool:
        try:
            if not _qt_is_valid(self):
                return False
            return not getattr(self._win, "_closing", False)
        except RuntimeError:
            return False

    def _on_refresh_payload(self, token: int, payload: object) -> None:
        if not self._ui_alive() or token != self._refresh_apply_token:
            return
        if isinstance(payload, dict):
            self._apply_payload(payload)
            self._apply_data()
        self._restyle()

    def _track_refresh_task(self, task) -> None:
        self._refresh_tasks.append(task)
        if self._parent_bg_tasks is not None and task not in self._parent_bg_tasks:
            self._parent_bg_tasks.append(task)

    def _forget_refresh_task(self, task, token: int | None = None) -> None:
        parent_tasks = self._parent_bg_tasks
        try:
            if _qt_is_valid(self):
                if task in self._refresh_tasks:
                    self._refresh_tasks.remove(task)
                if token is not None and self._refresh_inflight_token == token:
                    self._refresh_inflight_token = None
                    self._refresh_inflight_force = False
        except RuntimeError:
            pass
        if parent_tasks is not None and task in parent_tasks:
            parent_tasks.remove(task)

    def _build_payload(self, *, conn_path: str | None = None, fallback_conn=None,
                       version_mgr=None) -> dict:
        conn = None
        own_conn = False
        if conn_path:
            from .. import db
            conn = db.connect_readonly(conn_path)
            own_conn = True
        else:
            conn = fallback_conn

        snap = _library_snapshot(conn)
        file_count, page_count = snap["file_count"], snap["page_count"]
        rows: list = snap["rows"]

        enabled_fn = getattr(self._win, "_version_feature_enabled", None)
        version_enabled = bool(enabled_fn()) if callable(enabled_fn) else version_mgr is not None
        version_summary = _version_summary(version_mgr if version_enabled else None)
        protected = int(version_summary["protected_docs"])
        total_versions = int(version_summary["total_versions"])
        rollback_docs = int(version_summary["rollback_docs"])
        version_available = bool(version_summary["available"])

        folder_counts: dict[str, int] = {}
        week = [0] * 7
        now = datetime.datetime.now()
        week_start = (now - datetime.timedelta(days=now.weekday())).date()
        recent_week = 0
        for r in rows:
            folder = _folder_label(r["path"])
            folder_counts[folder] = folder_counts.get(folder, 0) + 1
            try:
                dt = datetime.datetime.fromtimestamp(r["mtime"])
            except (OSError, OverflowError, ValueError):
                continue
            if dt.date() >= week_start:
                week[dt.weekday()] += 1
                recent_week += 1

        folders_sorted = sorted(folder_counts.items(), key=lambda kv: kv[1], reverse=True)
        top_folders = folders_sorted[:5]
        if len(folders_sorted) > 5:
            rest = sum(v for _, v in folders_sorted[5:])
            top_folders = folders_sorted[:4] + [("其他", rest)]

        recents: list[tuple[str, str, str, str]] = snap["recents"]
        age_buckets: list[tuple[str, int]] = snap["age_buckets"]

        health_summary = _scan_health_summary(conn)

        if own_conn and conn is not None:
            conn.close()

        return {
            "health": health_summary,
            "kpi_vals": [
                (f"{file_count:,}", "PPT 文档", "全文可搜"),
                (f"{rollback_docs:,}" if version_available else "—", "可回退 PPT",
                 f"已留版 {protected:,} · 共 {total_versions:,} 版" if version_available else
                 ("暂时读不到版本记录 · 点击查看" if version_enabled else "未开启 · 点击去设置开启")),
                (f"{page_count:,}", "PPT 页", "命中即定位"),
                (f"{recent_week:,}", "本周改动", "周一至今"),
            ],
            "folders": top_folders,
            # 「新鲜度」环图：全库按最后修改时间分档（原来这里复用了文件夹分布，和下方柱图是同一份数据）
            "topics": age_buckets or top_folders,
            "week": week if any(week) else [0] * 7,
            "week_shield_text": (
                f"已留版 {protected} 份 · {rollback_docs} 份可回退" if version_available
                else ("暂时读不到版本记录，请点击上方卡片查看" if version_enabled else
                      "版本管理未开启 · 开启后，每次保存可自动留存历史版本")),
            "recent": recents,
        }

    def _apply_payload(self, payload: dict) -> None:
        self._kpi_vals = list(payload.get("kpi_vals") or [("—", "", "")] * 4)
        self._folders = list(payload.get("folders") or [])
        self._topics = list(payload.get("topics") or [])
        self._week = list(payload.get("week") or [0] * 7)
        self._week_shield_text = str(payload.get("week_shield_text") or "")
        self._recent = list(payload.get("recent") or [])
        self._health = payload.get("health")

    def _recompute(self) -> None:
        conn = self._conn()
        snap = _library_snapshot(conn)
        file_count, page_count = snap["file_count"], snap["page_count"]
        rows: list = snap["rows"]

        # 版本 KPI 三数分开：留版文档 / 快照总数 / 真正可回退文档。
        vm = getattr(self._win, "_version_mgr", None)
        version_enabled = self._version_is_enabled()
        version_summary = _version_summary(vm if version_enabled else None)
        protected = int(version_summary["protected_docs"])
        total_versions = int(version_summary["total_versions"])
        rollback_docs = int(version_summary["rollback_docs"])
        version_available = bool(version_summary["available"])

        # 文件夹构成（top 5，其余并入"其他"）
        folder_counts: dict[str, int] = {}
        week = [0] * 7
        now = datetime.datetime.now()
        week_start = (now - datetime.timedelta(days=now.weekday())).date()
        recent_week = 0
        for r in rows:
            folder = _folder_label(r["path"])
            folder_counts[folder] = folder_counts.get(folder, 0) + 1
            try:
                dt = datetime.datetime.fromtimestamp(r["mtime"])
            except (OSError, OverflowError, ValueError):
                continue
            if dt.date() >= week_start:
                week[dt.weekday()] += 1
                recent_week += 1

        folders_sorted = sorted(folder_counts.items(), key=lambda kv: kv[1], reverse=True)
        top_folders = folders_sorted[:5]
        if len(folders_sorted) > 5:
            rest = sum(v for _, v in folders_sorted[5:])
            top_folders = folders_sorted[:4] + [("其他", rest)]

        # KPI 数值
        self._kpi_vals = [
            (f"{file_count:,}", "PPT 文档", "全文可搜"),
            (f"{rollback_docs:,}" if version_available else "—", "可回退 PPT",
             f"已留版 {protected:,} · 共 {total_versions:,} 版" if version_available else
             ("暂时读不到版本记录 · 点击查看" if version_enabled else "未开启 · 点击去设置开启")),
            (f"{page_count:,}", "PPT 页", "命中即定位"),
            (f"{recent_week:,}", "本周改动", "周一至今"),
        ]
        self._folders = top_folders
        # 主题分布：复用文件夹分布当"分布"语义（真实可得；无则占位）
        self._topics = top_folders
        self._week = week if any(week) else [0] * 7
        self._week_shield_text = (
            f"已留版 {protected} 份 · {rollback_docs} 份可回退" if version_available
            else ("暂时读不到版本记录，请点击上方卡片查看" if version_enabled else
                  "版本管理未开启 · 开启后，每次保存可自动留存历史版本"))

        # 最近活跃列表（取真实最近文件名 + 相对时间）
        if conn is not None:
            self._topics = snap["age_buckets"] or top_folders
        self._recent = snap["recents"]

    def _apply_data(self) -> None:
        for i, (num, lab, sub) in enumerate(getattr(self, "_kpi_vals",
                                                     [("—", "", "")] * 4)[:4]):
            if i == 1 and num == "—":
                # 方案 D：不显示孤零零的破折号——未开启时整张卡就是「开启版本留存」的行动入口
                enabled = self._version_is_enabled()
                num = "读取中" if enabled else "开启版本留存"
                lab = "可回退 PPT" if enabled else "改坏了也能找回"
                sub = sub if enabled else "每次保存自动留一版 · 点击开启"
                self._kpi_nums[i].setObjectName("kpiAction")
            elif i == 1:
                self._kpi_nums[i].setObjectName("kpiNum")
            self._kpi_nums[i].style().unpolish(self._kpi_nums[i])
            self._kpi_nums[i].style().polish(self._kpi_nums[i])
            self._kpi_nums[i].setText(num if num != "—" else "0")
            self._kpi_labs[i].setText(lab)
            self._kpi_subs[i].setText(sub)
        try:
            docs = int(str(getattr(self, "_kpi_vals", [("0",)])[0][0]).replace(",", ""))
        except (TypeError, ValueError, IndexError):
            docs = 0
        few = docs < self.FEW_DOCS
        if hasattr(self, "_few_card"):
            for card in (self._card_topic, self._card_folder, self._card_week):
                card.setVisible(not few)
            self._few_card.setVisible(few)
            self._card_recent.setVisible(True)
            self._charts_grid.setRowStretch(1, 0 if few else 1)
            if few:
                worker = getattr(self._win, "_indexer", None)
                scanning = worker is not None and worker.isRunning()
                self._few_text.setText(
                    (f"目前索引到 {docs} 份 PPT，正在继续查找；" if scanning else f"目前索引到 {docs} 份 PPT。")
                    + "份数多起来以后，这里会显示新鲜度、文件夹分布和本周改动。"
                    "现在就可以在右侧直接打开最近文档，或搜任意一页里的字；如果你的 PPT 放在别的盘或文件夹，把它加进索引范围。")

        total = sum(v for _, v in self._topics) or 1
        for i, (dot, nm, pc) in enumerate(self._leg_rows):
            if i < len(self._topics):
                lab, v = self._topics[i]
                dot.show()
                nm.show()
                pc.show()
                nm.setText(str(lab))
                pc.setText(f"{round(v / total * 100)}%")
                pc.setMinimumWidth(max(44, pc.fontMetrics().horizontalAdvance("100%") + 12))
            else:
                dot.hide()
                nm.hide()
                pc.hide()

        # 最近活跃列表：清旧建新
        while self._rec_box.count():
            it = self._rec_box.takeAt(0)
            if it.widget():
                w = it.widget()
                w.hide()
                w.setParent(None)
                w.deleteLater()
        if self._recent:
            for rec in self._recent:
                name, tm, ver = rec[0], rec[1], rec[2]
                path = rec[3] if len(rec) > 3 else ""
                it = _RecentRow(self._win, path)
                il = QHBoxLayout(it)
                il.setContentsMargins(11, 8, 12, 8)
                il.setSpacing(8)
                disp = name if len(name) < 18 else name[:16] + "…"
                nm = QLabel(disp)
                nm.setObjectName("recName")
                tml = QLabel(tm)
                tml.setObjectName("recTime")
                vr = QLabel(ver)
                vr.setObjectName("recVer")
                il.addWidget(nm, 1)
                il.addWidget(tml)
                il.addWidget(vr)
                self._rec_box.addWidget(it)
                it.show()
        else:
            worker = getattr(self._win, "_indexer", None)
            scanning = worker is not None and worker.isRunning()
            empty = QLabel("正在建立索引，已发现的 PPT 会陆续显示在这里" if scanning else
                           "暂未在索引范围内发现 PPT 文档")
            empty.setObjectName("dashSub")
            empty.setWordWrap(True)
            self._rec_box.addWidget(empty)
            empty.show()
        self._rec_box.invalidate()
        self._rec_box.activate()
        self.updateGeometry()

        if hasattr(self, "_week_shield"):
            text = getattr(self, "_week_shield_text", "")
            if not self._version_is_enabled():
                text += ' <a href="features">去设置开启 →</a>'
            self._week_shield.setText(text)

        self._render_health(getattr(self, "_health", None))
        self._health_score.setMinimumWidth(max(72, self._health_score.fontMetrics().horizontalAdvance("100") + 12))

        for ch in (getattr(self, "_donut", None), getattr(self, "_hbars", None),
                   getattr(self, "_spark", None)):
            if ch is not None:
                ch.update()

    def _restyle(self) -> None:
        """图例圆点颜色跟随主题（QSS 管不到自绘色，这里直接 setStyleSheet）。"""
        tok = self._tok()
        cols = _seg_colors(tok)
        for i, (dot, _nm, _pc) in enumerate(getattr(self, "_leg_rows", [])):
            dot.setStyleSheet(
                f"color:{cols[i % len(cols)].name()};background:transparent;font-size:11px;")

    def set_theme(self) -> None:
        """主题切换：重绘图表 + 刷新图例色（数据不变，无需重算 db）。"""
        for ch in (getattr(self, "_donut", None), getattr(self, "_hbars", None),
                   getattr(self, "_spark", None)):
            if ch is not None:
                ch.update()
        self._restyle()
        self._render_health(getattr(self, "_health", None))


class _ClickCard(QFrame):
    """可点的卡片：手型光标 + 悬停浮起（QSS #dashCardLink），单击执行入口动作。"""

    def __init__(self, on_click):
        super().__init__()
        self.setObjectName("dashCardLink")
        self.setAttribute(Qt.WA_Hover, True)
        self.setCursor(Qt.PointingHandCursor)
        self._on_click = on_click

    def mousePressEvent(self, e):  # noqa: N802
        if e.button() == Qt.LeftButton:
            self._on_click()
            e.accept()
            return
        super().mousePressEvent(e)


class _RecentRow(QFrame):
    """「最近活跃」一行：单击在搜索页预览，双击用 PowerPoint 打开，右键更多操作。"""

    def __init__(self, win, path: str):
        super().__init__()
        self.setObjectName("dashRec")
        self._win = win
        self.path = path
        self.setAttribute(Qt.WA_Hover, True)
        if path:
            self.setCursor(Qt.PointingHandCursor)
            self.setToolTip(f"{path}\n单击预览 · 双击打开 · 右键更多")

    def mousePressEvent(self, e):  # noqa: N802
        if e.button() == Qt.LeftButton and self.path:
            fn = getattr(self._win, "preview_path_in_search", None)
            if callable(fn):
                fn(self.path)
            e.accept()
            return
        super().mousePressEvent(e)

    def mouseDoubleClickEvent(self, e):  # noqa: N802
        if e.button() == Qt.LeftButton and self.path:
            fn = getattr(self._win, "_open_file_path", None)
            if callable(fn):
                fn(self.path)
            e.accept()
            return
        super().mouseDoubleClickEvent(e)

    def contextMenuEvent(self, e):  # noqa: N802
        if not self.path:
            return
        from PySide6.QtWidgets import QApplication, QMenu
        win = self._win
        menu = QMenu(self)
        menu.addAction("打开文件", lambda: win._open_file_path(self.path))
        menu.addAction("在搜索页预览", lambda: win.preview_path_in_search(self.path))
        menu.addAction("打开所在文件夹", lambda: win._open_folder_path(self.path))
        if getattr(win, "_version_mgr", None) is not None:
            menu.addAction("查看版本历史", lambda: win._open_version_window_for(path=self.path))
        menu.addSeparator()
        menu.addAction("复制文件（可粘贴到邮件 / 聊天）", lambda: win._copy_file_with_toast(self.path))
        menu.addAction("复制完整路径", lambda: (QApplication.clipboard().setText(self.path),
                                            win._toast("已复制完整路径")))
        menu.exec(e.globalPos())


def _folder_label(path: str) -> str:
    """「上一级/文件夹」：不同位置的同名文件夹（如两个「汇报」）不再并成一根柱。"""
    d = os.path.dirname(path)
    name = os.path.basename(d)
    parent = os.path.basename(os.path.dirname(d))
    if not name:
        return "根目录"
    return f"{parent}/{name}" if parent else name


_RECENT_ROWS = 400   # 文件夹构成 / 本周柱图取的「最近修改」行数
_RECENT_SHOW = 6     # 最近活跃列表条数（与 db.recent_files(limit=6) 同口径）

# 年龄分档的 5 个 SUM 片段；_age_buckets 与合并查询共用，保证口径一字不差。
_AGE_SUM_SQL = (
    "SUM(CASE WHEN mtime >= ? THEN 1 ELSE 0 END), "
    "SUM(CASE WHEN mtime < ? AND mtime >= ? THEN 1 ELSE 0 END), "
    "SUM(CASE WHEN mtime < ? AND mtime >= ? THEN 1 ELSE 0 END), "
    "SUM(CASE WHEN mtime < ? AND mtime >= ? THEN 1 ELSE 0 END), "
    "SUM(CASE WHEN mtime < ? THEN 1 ELSE 0 END)"
)


def _age_edges() -> list[tuple[str, float]]:
    """年龄分档的边界（本周一 0 点 / 30 天 / 182 天 / 365 天）。"""
    now = time.time()
    day = 86400
    week_start = datetime.datetime.combine(
        (datetime.datetime.now() - datetime.timedelta(days=datetime.datetime.now().weekday())).date(),
        datetime.time()).timestamp()
    return [("本周", week_start), ("本月", now - 30 * day), ("半年内", now - 182 * day),
            ("一年内", now - 365 * day)]


def _age_params(edges) -> tuple:
    return (edges[0][1], edges[0][1], edges[1][1], edges[1][1], edges[2][1],
            edges[2][1], edges[3][1], edges[3][1])


def _age_result(edges, counts) -> list[tuple[str, int]]:
    labels = [e[0] for e in edges] + ["更早"]
    return [(lab, n) for lab, n in zip(labels, counts) if n]


def _age_buckets(conn) -> list[tuple[str, int]]:
    """全库 PPT 按最后修改时间分档：本周 / 本月 / 半年内 / 一年内 / 更早（SQL 一次算完）。"""
    if conn is None:
        return []
    edges = _age_edges()
    try:
        exts = tuple(e.lower() for e in PPT_EXTS)
        marks = ",".join("?" * len(exts))
        row = conn.execute(
            f"SELECT {_AGE_SUM_SQL} FROM files WHERE lower(ext) IN ({marks})",
            (*_age_params(edges), *exts),
        ).fetchone()
    except Exception:  # noqa: BLE001
        _log.warning("age buckets failed in dashboard", exc_info=True)
        return []
    counts = [int(v or 0) for v in row] if row else []
    return _age_result(edges, counts)


def _recent_tuple(name, mtime, page_count, path) -> tuple[str, str, str, str]:
    return (name, _rel_time(mtime), f"{page_count}页" if page_count else "", path)


def _library_snapshot(conn) -> dict:
    """仪表盘要的 files 表统计，尽量少扫表（原来 7 条 SQL，现在 3 条）。

    - 文件数 + 年龄分档：一条聚合 SQL 同时算 COUNT(*) 与 5 个分档 SUM
      （替代 db.stats 的 COUNT / 按 status 分组 + _age_buckets；status 分组仪表盘从来没用）；
    - 页数：与 db.stats 完全相同的 pages_raw 计数 SQL；
    - 最近 400 条：多取 page_count 一列，前 6 条直接当「最近活跃」
      （db.recent_files 是同一 WHERE、同一 ORDER BY mtime DESC，只是 LIMIT 6；
       SQLite 排序对同 mtime 按扫描顺序稳定，前 6 条与 LIMIT 6 一致，有测试钉住）。

    任一合并查询失败就退回原来的逐条查询（db.stats / _age_buckets / db.recent_files），
    异常兜底与日志行为和改前一致。
    """
    out = {"file_count": 0, "page_count": 0, "rows": [], "recents": [], "age_buckets": []}
    if conn is None:
        return out
    from .. import db
    exts = tuple(e.lower() for e in PPT_EXTS)
    marks = ",".join("?" * len(exts))
    where = f" WHERE lower(ext) IN ({marks})"

    # ① 文件数 + 年龄分档 + 页数
    edges = _age_edges()
    try:
        row = conn.execute(
            f"SELECT COUNT(*), {_AGE_SUM_SQL} FROM files{where}",
            (*_age_params(edges), *exts),
        ).fetchone()
        pc = conn.execute(
            f"SELECT COUNT(*) FROM pages_raw WHERE file_id IN (SELECT id FROM files{where})", exts,
        ).fetchone()[0]
        out["file_count"], out["page_count"] = row[0], pc
        out["age_buckets"] = _age_result(edges, [int(v or 0) for v in row[1:]])
    except Exception:  # noqa: BLE001
        _log.debug("merged dashboard stats failed; falling back", exc_info=True)
        try:
            s = db.stats(conn, exts=PPT_EXTS)  # 仪表盘 KPI 只算 PPT
            out["file_count"], out["page_count"] = s["file_count"], s["page_count"]
        except Exception:  # noqa: BLE001
            _log.warning("db.stats failed in dashboard", exc_info=True)
        out["age_buckets"] = _age_buckets(conn)

    # ② 最近 400 条（顺带出最近 6 条）
    rows_ok = False
    try:
        out["rows"] = conn.execute(
            f"SELECT path, name, mtime, page_count FROM files{where} "
            f"ORDER BY mtime DESC LIMIT {_RECENT_ROWS}",
            exts,
        ).fetchall()
        rows_ok = True
    except Exception:  # noqa: BLE001
        _log.warning("db files query failed in dashboard", exc_info=True)
        out["rows"] = []
    recents: list[tuple[str, str, str, str]] = []
    try:
        if rows_ok:
            for r in out["rows"][:_RECENT_SHOW]:
                recents.append(_recent_tuple(r["name"], r["mtime"], r["page_count"], r["path"]))
        else:
            for fr in db.recent_files(conn, limit=_RECENT_SHOW, exts=PPT_EXTS):
                recents.append(_recent_tuple(fr.name, fr.mtime, fr.page_count, fr.path))
    except Exception:  # noqa: BLE001
        _log.warning("recent_files failed in dashboard", exc_info=True)
    out["recents"] = recents
    return out


def _rel_time(ts: float) -> str:
    try:
        dt = datetime.datetime.fromtimestamp(ts)
    except (OSError, OverflowError, ValueError):
        return ""
    now = datetime.datetime.now()
    d = (now.date() - dt.date()).days
    if d <= 0:
        return dt.strftime("今天 %H:%M")
    if d == 1:
        return dt.strftime("昨天 %H:%M")
    if dt.year == now.year:
        return dt.strftime("%m-%d")
    return dt.strftime("%Y-%m-%d")
