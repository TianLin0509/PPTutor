"""库体检中心：把「健康诊断」从给 App 量血压，升级成给用户 PPT 库做体检。

体检报告（health.scan_health）→ 5 类病灶卡片；头号治疗=重复回收（勾选重复组、
一键送系统回收站，可还原）。扫描 / 回收都走后台线程（BackgroundTask），不卡 UI。
样式直接复用全局 QSS 的玻璃卡 token（dashCard / dashTitle / primary…）+ 纯色窗底。
"""
from __future__ import annotations

import html
import os
import time

from PySide6.QtCore import QEvent, Qt, Signal
from PySide6.QtWidgets import (
    QCheckBox,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

try:
    from shiboken6 import isValid as _qt_is_valid
except Exception:  # noqa: BLE001
    def _qt_is_valid(_obj) -> bool:
        return True

from .. import actions  # 独立窗（embedded=False）拿不到主窗钩子时的降级：资源管理器定位文件
from .. import health
from ..health import human_bytes
from . import owner_actions
from .bg_task import BackgroundTask
from .index_activity_bar import IndexActivityBar

_DUP_SHOW_LIMIT = 40  # 极端库下避免一次塞太多行卡 UI
_RECYCLE_CHUNK = 20   # 底层 _shell_recycle 单次批量无进度回调 → 分块串行换确定态进度
_EXAMPLE_SHOW_LIMIT = 10  # 病灶卡最多列出的可点示例条数（数据层已 cap 10，UI 侧再挡一道）


class _ScoreRing(QWidget):
    """健康分圆环（QPainter 自绘，静态，无动画）。"""

    def __init__(self, owner: "HealthWindow", size: int = 132):
        super().__init__()
        self._owner = owner
        self._score: int | None = None
        self.setFixedSize(size, size)

    def set_score(self, score: int | None) -> None:
        self._score = score
        self.update()

    def paintEvent(self, e):  # noqa: N802
        from PySide6.QtCore import QRectF
        from PySide6.QtGui import QFont, QPainter, QPen

        from . import theme as _th
        tok = self._owner._tok
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        side = min(self.width(), self.height())
        r = QRectF(8, 8, side - 16, side - 16)
        track = QPen(_th.qcolor(tok.get("bd2"), "#E2E6EA"))
        track.setWidth(10)
        p.setPen(track)
        p.drawEllipse(r)
        score = self._score
        if score is not None:
            arc = QPen(_th.qcolor(self._owner._score_color(score), "#3A9E42"))
            arc.setWidth(10)
            arc.setCapStyle(Qt.RoundCap)
            p.setPen(arc)
            p.drawArc(r, 90 * 16, -int(360 * 16 * max(0, min(100, score)) / 100))
        p.setPen(_th.qcolor(tok.get("ink1"), "#182431"))
        f = QFont(self.font())
        f.setPixelSize(round(side * 0.26))
        f.setBold(True)
        p.setFont(f)
        p.drawText(r.adjusted(0, -8, 0, -8), Qt.AlignCenter, str(score) if score is not None else "…")
        f.setPixelSize(12)
        f.setBold(False)
        p.setFont(f)
        p.setPen(_th.qcolor(tok.get("ink3"), "#6E7781"))
        p.drawText(r.adjusted(0, side * 0.30, 0, 0), Qt.AlignCenter, "健康分")
        p.end()


class HealthWindow(QWidget):
    """库体检窗口。scan_fn() -> HealthReport（后台调）；recycle_fn(paths) -> dict（后台调）。"""

    recycle_progress = Signal(int, int)  # 分块回收进度 (done, total)，后台线程 emit，跨线程安全

    # 切进健康页时，库指纹没变且上次体检不到这么久，就直接沿用上次结果（僵尸文件按年算，10 分钟足够新）
    REUSE_SEC = 600

    def __init__(self, tok: dict, scan_fn, recycle_fn, parent=None, *, embedded: bool = False,
                 fingerprint_fn=None):
        super().__init__(parent)
        # fingerprint_fn() -> 可比较的值（后台调）：索引库内容的廉价摘要，变了才需要重新体检
        self._fingerprint_fn = fingerprint_fn
        self._report_fp = None
        self._report_at = 0.0
        self._scan_quiet = False
        self._embedded = embedded  # 嵌入主窗健康页时跳过顶层窗语义（Window flag/标题/尺寸/纯色窗底）
        self._tok = tok or {}
        self._scan_fn = scan_fn
        self._recycle_fn = recycle_fn
        self._report: health.HealthReport | None = None
        self._scan_tasks: list[BackgroundTask] = []
        self._recycle_tasks: list[BackgroundTask] = []
        self._scan_inflight = False
        self._recycle_inflight = False
        self._dup_checks: list[tuple[QCheckBox, health.DuplicateGroup]] = []
        self._recycle_btn: QPushButton | None = None
        self._recycle_all_btn: QPushButton | None = None
        self._progress: IndexActivityBar | None = None
        self._closing = False
        self._closing_owner = parent
        self._parent_bg_tasks = getattr(parent, "_bg_tasks", None)
        if not isinstance(self._parent_bg_tasks, list):
            self._parent_bg_tasks = None
        self.recycle_progress.connect(self._on_recycle_progress)

        self.setObjectName("healthWin")
        if not self._embedded:
            self.setWindowFlag(Qt.Window, True)   # 独立顶层窗口（即便有 parent）
            self.setWindowTitle("库体检 · PPT Doctor")
            self.resize(720, 760)
        self._build()
        self._apply_window_bg()
        self.refresh()

    # ---------- 结构 ----------
    def _build(self) -> None:
        root = QVBoxLayout(self)
        if self._embedded:
            root.setContentsMargins(18, 10, 18, 10)
            root.setSpacing(8)
        else:
            root.setContentsMargins(18, 16, 18, 16)
            root.setSpacing(12)

        head = QHBoxLayout()
        head.setSpacing(10)
        title = QLabel("库体检" if self._embedded else "库体检报告")
        title.setObjectName("dashTitle")
        head.addWidget(title)
        head.addStretch(1)
        self._score_lab = QLabel("—")
        self._score_lab.setObjectName("kpiNum")
        self._score_lab.setToolTip("库健康分（0-100）：重复 / 解析失败扣最狠，僵尸 / 命名诅咒次之")
        head.addWidget(self._score_lab)
        self._refresh_btn = QPushButton("重新体检")
        self._refresh_btn.setObjectName("suggBtn")
        self._refresh_btn.clicked.connect(self.refresh)
        head.addWidget(self._refresh_btn)
        root.addLayout(head)

        self._summary = QLabel("正在体检…")
        self._summary.setObjectName("dashSub")
        self._summary.setWordWrap(True)
        root.addWidget(self._summary)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        body = QWidget()
        self._body = QVBoxLayout(body)
        self._body.setContentsMargins(0, 0, 0, 2)
        self._body.setSpacing(12)
        self._body.addStretch(1)
        scroll.setWidget(body)
        if not self._embedded:
            root.addWidget(scroll, 1)
            return
        # 方案 D 健康页（嵌入主窗）：左侧评分环 + 可回收空间 + 一键回收重复副本；
        # 右侧 6 项体检卡（原样，冷文件 / 解析失败只提示不删除）；底部一行离线运行诊断灯。
        self._score_lab.hide()  # 分数在左侧圆环里
        mid = QHBoxLayout()
        mid.setSpacing(14)
        mid.addWidget(self._build_side())
        mid.addWidget(scroll, 1)
        root.addLayout(mid, 1)
        root.addWidget(self._build_diag_strip())

    def _build_side(self) -> QFrame:
        side = QFrame()
        side.setObjectName("dashCard")
        side.setFixedWidth(280)
        lay = QVBoxLayout(side)
        lay.setContentsMargins(16, 14, 16, 14)
        lay.setSpacing(6)
        self._ring = _ScoreRing(self, size=116)
        lay.addWidget(self._ring, 0, Qt.AlignHCenter)
        self._reclaim_lab = QLabel("…")
        self._reclaim_lab.setObjectName("kpiNum")
        self._reclaim_lab.setAlignment(Qt.AlignCenter)
        lay.addWidget(self._reclaim_lab)
        cap = self._muted("可回收空间\n只来自重复副本（每组保留最新 1 份）")
        cap.setAlignment(Qt.AlignCenter)
        lay.addWidget(cap)
        lay.addStretch(1)
        self._side_recycle_btn = QPushButton("回收全部重复副本")
        self._side_recycle_btn.setObjectName("primary")
        self._side_recycle_btn.setCursor(Qt.PointingHandCursor)
        self._side_recycle_btn.setToolTip("全部重复组各保留 1 份，其余送入系统回收站，可随时还原")
        self._side_recycle_btn.clicked.connect(self._recycle_all)
        self._side_recycle_btn.setEnabled(False)
        lay.addWidget(self._side_recycle_btn)
        note = self._muted("冷文件、解析失败只提醒，不删除；版本库的恢复点不参与回收。")
        note.setAlignment(Qt.AlignCenter)
        lay.addWidget(note)
        return side

    def _build_diag_strip(self) -> QFrame:
        """运行诊断：一行 4 盏灯（索引 / 版本库 / PowerPoint / 内源更新），全部离线检查。
        英文诊断全文不再摊开，收进「复制诊断信息」。数据由主窗经 set_diagnostics 填。"""
        strip = QFrame()
        strip.setObjectName("dashCard")
        lay = QHBoxLayout(strip)
        lay.setContentsMargins(18, 10, 12, 10)
        lay.setSpacing(18)
        t = QLabel("运行诊断")
        t.setObjectName("dashCardT")
        lay.addWidget(t)
        self._diag_box = QHBoxLayout()
        self._diag_box.setSpacing(22)
        lay.addLayout(self._diag_box, 1)
        self._copy_diag_btn = QPushButton("复制诊断信息…")
        self._copy_diag_btn.setObjectName("ghost")
        self._copy_diag_btn.setCursor(Qt.PointingHandCursor)
        self._copy_diag_btn.setToolTip("打开「设置 → 健康诊断」生成完整诊断文字，点「复制」即可发给维护者")
        self._copy_diag_btn.clicked.connect(self._copy_diagnostics)
        self._copy_diag_btn.setVisible(False)
        lay.addWidget(self._copy_diag_btn)
        self._diag_items: list = []
        self._copy_diag_fn = None
        return strip

    def set_diagnostics(self, items, copy_fn=None) -> None:
        """items: [(名称, 状态 'ok'|'warn'|'idle', 一行说明, 动作文字或 '', 回调或 None)]。"""
        self._diag_items = list(items or [])
        self._copy_diag_fn = copy_fn
        box = getattr(self, "_diag_box", None)
        if box is None:
            return
        self._clear(box)
        colors = {"ok": self._tok.get("grn", "#3A9E42"), "warn": "#E8780C",
                  "idle": self._tok.get("ink4", "#A2A8AF")}
        for name, state, text, action, cb in self._diag_items:
            cell = QWidget()
            cl = QVBoxLayout(cell)
            cl.setContentsMargins(0, 0, 0, 0)
            cl.setSpacing(1)
            head = QLabel(f'<span style="color:{colors.get(state, colors["idle"])}">●</span>&nbsp;<b>{html.escape(name)}</b>')
            head.setTextFormat(Qt.RichText)
            head.setObjectName("recName")
            cl.addWidget(head)
            line = QHBoxLayout()
            line.setSpacing(6)
            d = QLabel(text)
            d.setObjectName("dashSub")
            line.addWidget(d)
            if action and cb is not None:
                b = QPushButton(action)
                b.setObjectName("linkBtn")
                b.setCursor(Qt.PointingHandCursor)
                b.clicked.connect(lambda _c=False, f=cb: f())
                line.addWidget(b)
            line.addStretch(1)
            cl.addLayout(line)
            box.addWidget(cell, 1)
        self._copy_diag_btn.setVisible(copy_fn is not None)

    def _copy_diagnostics(self) -> None:
        fn = self._copy_diag_fn
        if fn is not None:
            fn()

    def _apply_window_bg(self) -> None:
        if self._embedded:
            return  # 嵌入主窗页面：透明底随主窗 central，不套纯色窗底
        win = self._tok.get("win", "#1d1d1f")
        self.setStyleSheet(f"QWidget#healthWin {{ background: {win}; }}")

    def set_theme(self, tok: dict) -> None:
        self._tok = tok or self._tok
        self._apply_window_bg()
        if self._report is not None:
            # 换肤只是换颜色：版本库占用沿用上次统计，不再为此把整个版本库目录再遍历一遍
            self._render(self._report, reuse_vault=True)

    # ---------- 生命周期 ----------
    def _ui_alive(self) -> bool:
        if self._closing or not _qt_is_valid(self):
            return False
        owner = self._closing_owner
        try:
            return owner is None or not getattr(owner, "_closing", False)
        except RuntimeError:
            return False

    def _track(self, task: BackgroundTask, bucket: list) -> None:
        bucket.append(task)
        if self._parent_bg_tasks is not None and task not in self._parent_bg_tasks:
            self._parent_bg_tasks.append(task)

    def _forget(self, task: BackgroundTask, bucket: list) -> None:
        try:
            if task in bucket:
                bucket.remove(task)
        except RuntimeError:
            pass
        if self._parent_bg_tasks is not None and task in self._parent_bg_tasks:
            self._parent_bg_tasks.remove(task)

    def closeEvent(self, event):  # noqa: N802
        self._closing = True
        super().closeEvent(event)

    # ---------- 扫描 ----------
    def refresh(self, *_signal_args) -> None:
        """立即重新体检（「重新体检」按钮、回收之后）：显示「正在体检…」并锁住按钮。"""
        if self._recycle_inflight or not self._ui_alive():
            return
        if self._scan_inflight:
            if self._scan_quiet:
                # 静默复检途中用户点了「重新体检」：转成可见状态，结果到了照常渲染
                self._scan_quiet = False
                self._summary.setText("正在体检…")
                self._set_controls_enabled(False)
            return
        self._start_scan(quiet=False)

    def refresh_if_stale(self) -> None:
        """切进健康页用：已有结果时不闪「正在体检…」、不锁按钮，后台比对库指纹；
        指纹没变且结果够新就原样沿用，变了才静默重扫、拿到新结果再换上。"""
        if self._recycle_inflight or self._scan_inflight or not self._ui_alive():
            return
        if self._report is None or self._fingerprint_fn is None:
            if self._report is None:
                self._start_scan(quiet=False)
            else:
                self._start_scan(quiet=True)
            return
        if time.monotonic() - self._report_at >= self.REUSE_SEC:
            self._start_scan(quiet=True)
            return
        self._scan_inflight = True
        self._scan_quiet = True
        task = BackgroundTask(self._safe_fingerprint, "health-fingerprint", self)
        self._track(task, self._scan_tasks)
        task.done.connect(self._on_fingerprint)
        task.finished.connect(lambda t=task: self._forget(t, self._scan_tasks))
        task.start()

    def _safe_fingerprint(self):
        fn = self._fingerprint_fn
        if fn is None:
            return None
        try:
            return fn()
        except Exception:  # noqa: BLE001 —— 指纹取不到就当作「变了」，走一次完整体检
            return None

    def _on_fingerprint(self, fp: object) -> None:
        if not self._ui_alive():
            return
        self._scan_inflight = False
        quiet = self._scan_quiet
        self._scan_quiet = False
        if fp is not None and fp == self._report_fp and quiet:
            return  # 库没变：沿用上次体检，界面一动不动
        self._start_scan(quiet=quiet)

    def _start_scan(self, *, quiet: bool) -> None:
        self._scan_inflight = True
        self._scan_quiet = quiet
        if not quiet:
            self._summary.setText("正在体检…")
            self._set_controls_enabled(False)
        scan_fn = self._scan_fn
        fp_fn = self._safe_fingerprint if self._fingerprint_fn is not None else None

        def run():
            fp = fp_fn() if fp_fn is not None else None  # 先取指纹再扫：扫的途中再变，下次一定重扫
            return fp, scan_fn()

        task = BackgroundTask(run, "health-scan", self)
        self._track(task, self._scan_tasks)
        task.done.connect(self._on_scan_payload)
        task.finished.connect(lambda t=task: self._forget(t, self._scan_tasks))
        task.start()

    def _on_scan_payload(self, payload: object) -> None:
        fp, report = payload if isinstance(payload, tuple) and len(payload) == 2 else (None, payload)
        if not self._ui_alive():
            return
        quiet = self._scan_quiet
        self._scan_quiet = False
        if isinstance(report, health.HealthReport):
            self._report_fp = fp
            self._report_at = time.monotonic()
        elif quiet and self._report is not None:
            # 静默复检失败：保留上次结果，不把好好的页面换成失败提示
            self._scan_inflight = False
            return
        self._on_scanned(report)

    def _on_scanned(self, report: object) -> None:
        if not self._ui_alive():
            return
        self._scan_inflight = False
        if not isinstance(report, health.HealthReport):
            self._report_fp = None
            self._summary.setText("体检失败，请点「重新体检」重试")
            self._set_controls_enabled(True)
            return
        self._report = report
        self._render(report)
        self._set_controls_enabled(True)

    def _set_controls_enabled(self, on: bool) -> None:
        self._refresh_btn.setEnabled(on)
        side = getattr(self, "_side_recycle_btn", None)
        if side is not None:
            r = self._report
            side.setEnabled(on and r is not None and bool(r.duplicate_groups))
        for attr in ("_recycle_btn", "_recycle_all_btn"):
            btn = getattr(self, attr)
            if btn is not None:
                try:
                    btn.setEnabled(on)
                except RuntimeError:
                    setattr(self, attr, None)

    # ---------- 渲染 ----------
    def _render(self, r: health.HealthReport, *, reuse_vault: bool = False) -> None:
        self._score_lab.setText(str(r.score) if r.deck_count else "—")
        self._score_lab.setStyleSheet(f"color:{self._score_color(r.score)}; font-weight:800;")
        if getattr(self, "_ring", None) is not None:
            self._ring.set_score(r.score if r.deck_count else None)
            self._reclaim_lab.setText(human_bytes(r.duplicate_reclaimable) if r.duplicate_groups else "0 B")
            self._side_recycle_btn.setText(
                f"回收 {len(r.duplicate_groups)} 组重复副本" if r.duplicate_groups else "没有可回收的副本")
        self._summary.setText(self._verdict(r))
        self._clear(self._body)
        self._dup_checks = []
        self._recycle_btn = None
        self._recycle_all_btn = None
        self._progress = None
        self._body.addWidget(self._dup_card(r))
        # 其余 5 张卡多是两三行短句：两列排，1440x900 一屏看全（Antigravity 第 5 轮审查）
        grid_host = QWidget()
        grid = QGridLayout(grid_host)
        grid.setContentsMargins(0, 0, 0, 0)
        grid.setHorizontalSpacing(12)
        grid.setVerticalSpacing(12)
        cards = (self._zombie_card(r), self._curse_card(r), self._bloat_card(r),
                 self._parse_card(r), self._vault_card())
        for i, card in enumerate(cards):
            grid.addWidget(card, i // 2, i % 2)
        grid.setColumnStretch(0, 1)
        grid.setColumnStretch(1, 1)
        self._body.addWidget(grid_host)
        self._body.addStretch(1)
        cached = getattr(self, "_vault_payload", None)
        if reuse_vault and cached is not None:
            self._on_vault_probed(cached)
        else:
            self._start_vault_probe()

    # ---------- 版本库占用（异步填充：要遍历整个版本库目录，不能阻塞体检渲染） ----------
    def _vault_card(self) -> QFrame:
        w, lay = self._card("版本库占用")
        # 占用明细单独放一个子布局：结果来了先清空再画，重复到达（换肤复用缓存后
        # 在途统计又回来）也只留一组数字
        body = QVBoxLayout()
        body.setContentsMargins(0, 0, 0, 0)
        body.setSpacing(8)
        lay.addLayout(body)
        self._vault_lines = body
        self._vault_placeholder = self._muted("正在统计版本库占用…")
        body.addWidget(self._vault_placeholder)
        return w

    def _start_vault_probe(self) -> None:
        if getattr(self, "_vault_probe_inflight", False):
            return
        self._vault_probe_inflight = True
        task = BackgroundTask(_vault_health_off_ui, "health-vault-probe")
        self._track(task, self._scan_tasks)
        task.done.connect(self._on_vault_probed)
        task.finished.connect(lambda task=task: self._finish_vault_probe(task))
        task.start()

    def _finish_vault_probe(self, task) -> None:
        self._vault_probe_inflight = False
        self._forget(task, self._scan_tasks)

    def _on_vault_probed(self, payload: object) -> None:
        self._vault_payload = payload
        lay = getattr(self, "_vault_lines", None)
        # 只看明细布局本身还在不在：占位标签第一次结果到达时就被清掉了，
        # 拿它判断会让之后到达的新统计被丢掉
        if lay is None or not _qt_is_valid(lay):
            return
        try:
            self._clear(lay)       # 幂等：清掉占位和上一组数字再画
        except RuntimeError:       # 卡片已随重新渲染销毁
            return
        if not isinstance(payload, dict) or not payload.get("available"):
            lay.addWidget(self._muted("未开启版本管理，或版本库尚未建立。"))
            return
        total = int(payload.get("vault_bytes", 0))
        ghosts = int(payload.get("ghost_docs", 0))
        gvers = int(payload.get("ghost_versions", 0))
        gbytes = int(payload.get("ghost_bytes_estimate", 0))
        docs = int(payload.get("docs", 0))
        lay.addWidget(self._line(
            f"版本库当前占用 {human_bytes(total)}，受管文档 {docs} 份"))
        if ghosts:
            lay.addWidget(self._line(
                f"其中 {ghosts} 份的源文件已经不在磁盘上，留下 {gvers} 个版本"
                f"（估计可回收 {human_bytes(gbytes)}）"))
            lay.addWidget(self._muted(
                "自动维护会在确认缺失满 30 天后收割它们；想立刻回收，"
                "去「设置 → 功能 → 版本管理 → 清理失效版本」。"))
        else:
            lay.addWidget(self._muted("没有源文件已删除的失效留底"))

    def _score_color(self, score: int) -> str:
        if score >= 85:
            return self._tok.get("grn", "#34c759")
        if score >= 60:
            return "#ff9f0a"
        return "#ff453a"

    def _verdict(self, r: health.HealthReport) -> str:
        if r.deck_count == 0:
            return "库里还没有 PPT，等索引跑完再来体检。"
        bits = []
        if r.duplicate_redundant:
            bits.append(f"{r.duplicate_redundant} 份重复可回收 {human_bytes(r.duplicate_reclaimable)}")
        if r.zombie_count:
            bits.append(f"{r.zombie_count} 份僵尸冷文件")
        if r.parse_failed:
            bits.append(f"{r.parse_failed} 份解析失败")
        if not bits:
            return f"共 {r.deck_count} 份 · 库很健康，没发现明显问题"
        return f"共 {r.deck_count} 份 · " + "　·　".join(bits)

    # ---------- 卡片 ----------
    def _card(self, title: str) -> tuple[QFrame, QVBoxLayout]:
        w = QFrame()
        w.setObjectName("dashCard")
        lay = QVBoxLayout(w)
        lay.setContentsMargins(18, 15, 18, 16)
        lay.setSpacing(8)
        t = QLabel(title)
        t.setObjectName("dashCardT")
        lay.addWidget(t)
        return w, lay

    def _line(self, text: str) -> QLabel:
        lbl = QLabel(text)
        lbl.setObjectName("recName")
        lbl.setWordWrap(True)
        return lbl

    def _muted(self, text: str) -> QLabel:
        lbl = QLabel(text)
        lbl.setObjectName("dashSub")
        lbl.setWordWrap(True)
        return lbl

    # ---------- 病灶条目链接 ----------
    def _mk_link(self, name: str, path: str, max_chars: int = 26) -> QLabel:
        """可点条目：acc 色链接、hover 下划线、tooltip 全路径；点击经主窗钩子跳转定位。"""
        disp = (name or os.path.basename(path)).strip() or path
        if len(disp) > max_chars:
            disp = disp[:max_chars - 1] + "…"
        acc = self._tok.get("acc", "#0A84FF")
        esc = html.escape(disp)
        lbl = QLabel()
        lbl.setObjectName("healthLink")
        lbl.setTextFormat(Qt.RichText)
        lbl.setOpenExternalLinks(False)
        lbl.setCursor(Qt.PointingHandCursor)
        lbl.setToolTip(path)
        plain = f'<a href="loc" style="color:{acc}; text-decoration:none;">{esc}</a>'
        hover = f'<a href="loc" style="color:{acc}; text-decoration:underline;">{esc}</a>'
        lbl.setProperty("_link_plain", plain)  # eventFilter hover 切换下划线用
        lbl.setProperty("_link_hover", hover)
        lbl.setText(plain)
        lbl.installEventFilter(self)
        lbl.linkActivated.connect(lambda _l, p=path, n=name: self._activate_health_link(p, n))
        return lbl

    def eventFilter(self, obj, event):  # noqa: N802
        if isinstance(obj, QLabel) and obj.objectName() == "healthLink":
            if event.type() == QEvent.Enter:
                obj.setText(obj.property("_link_hover") or obj.text())
            elif event.type() == QEvent.Leave:
                obj.setText(obj.property("_link_plain") or obj.text())
        return super().eventFilter(obj, event)

    def _activate_health_link(self, path: str, name: str) -> None:
        """统一跳转：主窗在手（embedded）经 _locate_health_item 切搜索页定位；
        独立窗拿不到钩子时降级为资源管理器打开所在文件夹。"""
        owner = self._closing_owner
        try:
            hook = getattr(owner, "_locate_health_item", None)
        except RuntimeError:
            hook = None
        if callable(hook):
            hook(path, name)
            return
        # 后台打开：网络盘上 explorer 慢，不能卡住界面
        owner_actions.open_folder(self, path)

    def _add_example_links(self, lay: QVBoxLayout, examples) -> None:
        for ex in examples[:_EXAMPLE_SHOW_LIMIT]:
            lay.addWidget(self._mk_link(ex.name, ex.path))

    def _dup_card(self, r: health.HealthReport) -> QFrame:
        w, lay = self._card("重复副本 · 可回收")
        groups = r.duplicate_groups
        if not groups:
            lay.addWidget(self._muted("没有完全相同的副本，干净"))
            return w
        lay.addWidget(self._muted(
            f"发现 {len(groups)} 组完全相同的副本，共 {r.duplicate_redundant} 份冗余 · "
            f"可回收 {human_bytes(r.duplicate_reclaimable)}"))
        shown = groups[:_DUP_SHOW_LIMIT]
        for g in shown:
            row_g = QHBoxLayout()
            row_g.setSpacing(8)
            # 文件名做成可点链接（定位保留项）；复选框结构不变，_recycle_selected 遍历不受影响
            cb = QCheckBox(f"{g.copies} 份　·　可回收 {human_bytes(g.reclaimable)}")
            cb.setChecked(True)
            cb.setToolTip(
                "保留：" + g.keep_path
                + "\n送回收站其余 " + str(g.redundant) + " 份：\n" + "\n".join(g.paths[1:]))
            row_g.addWidget(cb)
            row_g.addWidget(self._mk_link(os.path.basename(g.keep_path), g.keep_path), 1)
            # 回收前要看得到：要送回收站的是哪几份（原来只藏在复选框的悬停提示里）
            toggle = QToolButton()
            toggle.setObjectName("dupToggle")
            toggle.setCheckable(True)
            toggle.setText(f"查看要回收的 {g.redundant} 份")
            toggle.setCursor(Qt.PointingHandCursor)
            row_g.addWidget(toggle)
            lay.addLayout(row_g)
            copies = QWidget()
            copies.setObjectName("dupCopies")
            cl = QVBoxLayout(copies)
            cl.setContentsMargins(22, 0, 0, 4)
            cl.setSpacing(2)
            for cp in g.paths[1:]:
                line = QHBoxLayout()
                line.setSpacing(6)
                tag = QLabel("送回收站")
                tag.setStyleSheet("color:#B4472F;font-size:11px;background:transparent;")
                line.addWidget(tag)
                line.addWidget(self._mk_link(os.path.basename(cp), cp))
                folder = QLabel(os.path.dirname(cp))
                folder.setStyleSheet("font-size:11px;background:transparent;")
                folder.setObjectName("detailMuted")
                line.addWidget(folder, 1)
                cl.addLayout(line)
            copies.hide()
            toggle.toggled.connect(
                lambda on, w=copies, t=toggle, n=g.redundant: (
                    w.setVisible(on),
                    t.setText(("收起" if on else f"查看要回收的 {n} 份"))))
            lay.addWidget(copies)
            self._dup_checks.append((cb, g))
        if len(groups) > len(shown):
            lay.addWidget(self._muted(f"（仅列出可回收最多的前 {len(shown)} 组，共 {len(groups)} 组）"))
        row = QHBoxLayout()
        row.addStretch(1)
        self._progress = IndexActivityBar()
        self._progress.set_accent_color(self._tok.get("acc", "#0A84FF"))
        self._progress.setRange(0, 100)
        self._progress.hide()  # 回收开始才显示，完成后隐藏
        row.addWidget(self._progress)
        self._recycle_btn = QPushButton("一键回收所选（送回收站，可还原）")
        self._recycle_btn.setObjectName("primary")
        self._recycle_btn.setToolTip("每组保留 1 份，其余送入系统回收站，可随时还原")
        self._recycle_btn.clicked.connect(self._recycle_selected)
        row.addWidget(self._recycle_btn)
        self._recycle_all_btn = QPushButton("全部回收")
        self._recycle_all_btn.setToolTip("全部重复组各保留 1 份，其余送入系统回收站（含未展开列出的组）")
        self._recycle_all_btn.clicked.connect(self._recycle_all)
        row.addWidget(self._recycle_all_btn)
        lay.addLayout(row)
        return w

    def _zombie_card(self, r: health.HealthReport) -> QFrame:
        w, lay = self._card("一年没动的冷文件 · 只提醒")
        if r.zombie_count:
            lay.addWidget(self._line(f"{r.zombie_count} 份超过一年没动过，占 {human_bytes(r.zombie_bytes)}"))
            self._add_example_links(lay, r.zombie_examples)
            lay.addWidget(self._muted("老旧素材可考虑归档，给常用库瘦身。"))
        else:
            lay.addWidget(self._muted("没有一年以上没碰的冷文件"))
        return w

    def _curse_card(self, r: health.HealthReport) -> QFrame:
        w, lay = self._card("命名混乱（多个「终版」）")
        if r.curse_count:
            lay.addWidget(self._line(f"{r.curse_count} 份命中「最终版 / 终版 / 定稿 / v9」等命名梗"))
            self._add_example_links(lay, r.curse_examples)
            lay.addWidget(self._muted("「最终版」往往不是最终版——交给版本管理，别再手动改名续命。"))
        else:
            lay.addWidget(self._muted("命名很克制，没有终版诅咒"))
        return w

    def _bloat_card(self, r: health.HealthReport) -> QFrame:
        w, lay = self._card("体积巨无霸 · 超长页数")
        if r.bloat_biggest:
            lay.addWidget(self._bloat_row("最大", r.bloat_biggest, human_bytes(r.bloat_biggest[1])))
        if r.bloat_longest:
            lay.addWidget(self._bloat_row("最长", r.bloat_longest, f"{r.bloat_longest[1]} 页"))
        if not r.bloat_biggest and not r.bloat_longest:
            lay.addWidget(self._muted("暂无数据"))
        return w

    def _bloat_row(self, prefix: str, item, value: str) -> QWidget:
        """巨无霸条目：名字可点跳转（数据层已带 path；兼容旧二元组时退化为纯文本）。"""
        name = item[0]
        path = item[2] if len(item) > 2 else ""
        w = QWidget()
        row = QHBoxLayout(w)
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(6)
        # 两列网格里窄窗/大字号时：短标签不许折行成竖排，长文件名收短（全路径看悬停提示）
        head = self._line(f"{prefix}：")
        head.setWordWrap(False)
        row.addWidget(head)
        if path:
            row.addWidget(self._mk_link(name, path, max_chars=16))
        else:
            row.addWidget(self._line(name))
        tail = self._muted(f"·　{value}")
        tail.setWordWrap(False)
        row.addWidget(tail)
        row.addStretch(1)
        return w

    def _parse_card(self, r: health.HealthReport) -> QFrame:
        w, lay = self._card("解析失败 · 只提醒")
        if r.parse_failed:
            names = {"encrypted": "加密", "too_large": "超大跳过", "error": "无法读取",
                     "cloud_placeholder": "云盘未下载", "corrupt": "文件损坏", "timeout": "解析超时",
                     "scanned": "扫描件无文字", "filename_only": "仅收录文件名", "pending": "等待解析",
                     "unsupported": "格式不支持"}
            detail = "、".join(f"{names.get(k, k)} {v} 份" for k, v in r.parse_failed_by_status.items())
            lay.addWidget(self._line(f"{r.parse_failed} 份没能提取内容（{detail}）"))
            self._add_example_links(lay, r.parse_failed_examples)
            lay.addWidget(self._muted("多为加密 / 损坏 / 超大跳过；这些文件搜不到内文。"))
        else:
            lay.addWidget(self._muted("全部文件都成功解析"))
        return w

    @staticmethod
    def _clear(box: QVBoxLayout) -> None:
        while box.count():
            it = box.takeAt(0)
            w = it.widget()
            if w is not None:
                w.deleteLater()

    # ---------- 治疗：回收 ----------
    def _recycle_selected(self) -> None:
        if self._recycle_inflight or self._scan_inflight or not self._ui_alive():
            return
        paths: list[str] = []
        freed_est = 0
        for cb, g in self._dup_checks:
            if cb.isChecked():
                paths.extend(g.paths[1:])
                freed_est += g.reclaimable
        if not paths:
            QMessageBox.information(self, "回收", "没有勾选要清理的重复组")
            return
        msg = (f"将把 {len(paths)} 份冗余副本送入系统回收站（每组保留 1 份），"
               f"预计回收 {human_bytes(freed_est)}。\n\n文件进回收站，可随时还原。继续？")
        if not owner_actions.ask(self, "一键回收重复", msg, "送回收站", "取消"):
            return
        self._start_recycle(paths)

    def _recycle_all(self) -> None:
        """全部回收：收集 report 全量重复组（不受 _DUP_SHOW_LIMIT 展示上限影响），每组保留 keep_path。"""
        if self._recycle_inflight or self._scan_inflight or not self._ui_alive():
            return
        r = self._report
        if r is None:
            return
        paths: list[str] = []
        freed_est = 0
        for g in r.duplicate_groups:
            paths.extend(g.paths[1:])
            freed_est += g.reclaimable
        if not paths:
            QMessageBox.information(self, "回收", "没有可清理的重复组")
            return
        msg = (f"将把全部 {len(r.duplicate_groups)} 组共 {len(paths)} 份冗余副本送入系统回收站"
               f"（每组保留 1 份），预计回收 {human_bytes(freed_est)}。\n\n文件进回收站，可随时还原。继续？")
        if not owner_actions.ask(self, "全部回收重复", msg, "全部送回收站", "取消"):
            return
        self._start_recycle(paths)

    def _start_recycle(self, paths: list[str]) -> None:
        """统一回收入口：一个后台任务内按 _RECYCLE_CHUNK 分块串行调 recycle_fn，
        每块完成经 recycle_progress Signal 回报 (done, total)；各块结果汇总成原 dict 形状。"""
        self._recycle_inflight = True
        self._summary.setText("正在送回收站…")
        self._set_controls_enabled(False)
        total = len(paths)
        bar = self._progress
        if bar is not None:
            bar.setRange(0, total)
            bar.setValue(0)
            bar.show()
        recycle_fn = self._recycle_fn

        def _run() -> dict:
            merged = {"ok": True, "recycled": 0, "recycled_paths": [], "failed": [],
                      "freed_bytes": 0, "index_deleted": 0, "error": ""}
            for i in range(0, total, _RECYCLE_CHUNK):
                chunk = paths[i:i + _RECYCLE_CHUNK]
                res = recycle_fn(chunk) or {}
                merged["recycled"] += int(res.get("recycled", 0) or 0)
                merged["recycled_paths"].extend(res.get("recycled_paths") or [])
                merged["failed"].extend(res.get("failed") or [])
                merged["freed_bytes"] += int(res.get("freed_bytes", 0) or 0)
                merged["index_deleted"] += int(res.get("index_deleted", 0) or 0)
                if res.get("index_error"):
                    merged["index_error"] = res["index_error"]
                if not res.get("ok"):
                    merged["ok"] = False
                    if not merged["error"]:
                        merged["error"] = str(res.get("error", "") or "")
                done = min(total, i + len(chunk))
                try:
                    self.recycle_progress.emit(done, total)
                except RuntimeError:
                    pass  # 窗口已销毁：进度无人接收，回收继续跑完
            return merged

        task = BackgroundTask(_run, "health-recycle", self)
        self._track(task, self._recycle_tasks)
        task.done.connect(self._on_recycled)
        task.finished.connect(lambda t=task: self._forget(t, self._recycle_tasks))
        task.start()

    def _on_recycle_progress(self, done: int, total: int) -> None:
        if not self._ui_alive():
            return
        bar = self._progress
        if bar is not None:
            bar.setValue(done)
        self._summary.setText(f"正在送回收站… {done}/{total}")

    def _on_recycled(self, result: object) -> None:
        if not self._ui_alive():
            return
        self._recycle_inflight = False
        if self._progress is not None:
            self._progress.hide()
        res = result if isinstance(result, dict) else {}
        n = int(res.get("recycled", 0))
        freed = int(res.get("freed_bytes", 0))
        if res.get("ok"):
            QMessageBox.information(
                self, "已回收",
                f"已把 {n} 份送入回收站，回收 {human_bytes(freed)}。可在系统回收站还原。")
        else:
            QMessageBox.warning(
                self, "回收未完成",
                f"已回收 {n} 份（{human_bytes(freed)}）；部分未成功：{res.get('error', '') or '请稍后重试'}")
        owner = self._closing_owner
        try:
            hook = getattr(owner, "_after_health_recycle", None)
        except RuntimeError:
            hook = None
        if callable(hook):
            hook(res)
        self.refresh()


def _vault_health_off_ui() -> dict:
    """后台线程里读版本库体检快照（遍历整个版本库目录 + 一次幽灵判定，不能在 UI 线程跑）。"""
    from ..versioning import vault as vault_mod

    return vault_mod.vault_health_snapshot()
