"""预览卡内嵌详情区：四个 Tab —— 预览（内容由主窗注入）/ 大纲 / 历史 / 详情。
大纲点击跳页；历史 Tab 是 HistoryTimeline 的窄版；详情 Tab 为文件元信息与 PPT 瘦身入口。
"""
from __future__ import annotations

import datetime

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QFrame, QHBoxLayout, QLabel, QPushButton, QScrollArea, QTabWidget, QVBoxLayout, QWidget,
)

from .history_view import HistoryTimeline


def _fmt_ts(ts: float) -> str:
    try:
        return datetime.datetime.fromtimestamp(ts).strftime("%Y-%m-%d %H:%M:%S")  # 精确到秒
    except (OSError, OverflowError, ValueError):
        return ""


def _fmt_size(n: int) -> str:
    if not n or n <= 0:
        return ""
    f = float(n)
    for u in ("B", "KB", "MB", "GB"):
        if f < 1024:
            return f"{int(f)} {u}" if u == "B" else f"{f:.1f} {u}"
        f /= 1024
    return f"{f:.1f} TB"


class DetailPanel(QWidget):
    page_requested = Signal(int)          # 大纲点击 → 跳到该页
    slim_requested = Signal(str)          # 单文件 PPT 瘦身体检
    copy_path_requested = Signal(str)     # 详情 Tab「复制路径」→ 主窗复制并 toast
    open_folder_requested = Signal(str)   # 详情 Tab「打开所在文件夹」→ 主窗后台打开

    def __init__(self, tok: dict, parent=None, *, run_bg=None):
        super().__init__(parent)
        self.setObjectName("detailPanel")
        self._tok = tok
        self._path = None
        self._file_actions_enabled = True
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)
        self.tabs = QTabWidget()
        self.tabs.setObjectName("detailTabs")
        self._outline_page = self._build_outline_tab()
        # 主窗换主题后 _tok 整个换新，画的时候再取
        self.timeline = HistoryTimeline(
            lambda: getattr(self.window(), "_tok", None) or self._tok, compact=True, run_bg=run_bg)
        self._version_page = self.timeline
        self._info_page = self._build_info_tab()
        # 预览 Tab 由主窗注入（set_preview_widget 插到 index 0）
        self.tabs.addTab(self._outline_page, "大纲")
        self.tabs.addTab(self._version_page, "历史")
        self.tabs.addTab(self._info_page, "详情")
        root.addWidget(self.tabs, 1)

    # ---------- 结构 ----------
    def set_preview_widget(self, w: QWidget) -> None:
        """主窗把预览内容作为第一个 Tab 注入，最终顺序固定 预览/大纲/历史/详情。"""
        self.tabs.insertTab(0, w, "预览")
        self.tabs.setCurrentIndex(0)

    def version_tab_index(self) -> int:
        """「历史」Tab 的当前下标（预览 Tab 注入后为 2）。"""
        return self.tabs.indexOf(self._version_page)

    def _scroll(self) -> tuple[QScrollArea, QVBoxLayout]:
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        c = QWidget()
        lay = QVBoxLayout(c)
        lay.setContentsMargins(13, 12, 13, 16)
        scroll.setWidget(c)
        return scroll, lay

    def _build_outline_tab(self) -> QWidget:
        scroll, lay = self._scroll()
        lay.setSpacing(2)
        ol_c = QWidget()
        self._outline_box = QVBoxLayout(ol_c)
        self._outline_box.setContentsMargins(0, 0, 0, 0)
        self._outline_box.setSpacing(0)
        lay.addWidget(ol_c)
        lay.addStretch(1)
        return scroll

    def _build_info_tab(self) -> QWidget:
        scroll, lay = self._scroll()
        lay.setSpacing(8)
        self._meta_label = QLabel("← 选中左侧文件查看详情")  # 文件信息（紧凑，置顶）
        self._meta_label.setObjectName("detailMeta")
        self._meta_label.setWordWrap(True)
        lay.addWidget(self._meta_label)
        lay.addWidget(self._sec_title("文件"))
        self._path_label = QLabel("")
        self._path_label.setObjectName("detailPath")
        self._path_label.setWordWrap(True)
        self._path_label.setTextInteractionFlags(Qt.TextSelectableByMouse)
        lay.addWidget(self._path_label)
        # 路径原来只能拖选复制；给两个直接的出口
        path_ops = QHBoxLayout()
        path_ops.setSpacing(8)
        self._copy_path_btn = QPushButton("复制路径")
        self._copy_path_btn.setObjectName("verBtn")
        self._copy_path_btn.clicked.connect(
            lambda: self._path and self.copy_path_requested.emit(str(self._path)))
        self._open_folder_btn = QPushButton("打开所在文件夹")
        self._open_folder_btn.setObjectName("verBtn")
        self._open_folder_btn.clicked.connect(
            lambda: self._path and self.open_folder_requested.emit(str(self._path)))
        path_ops.addWidget(self._copy_path_btn)
        path_ops.addWidget(self._open_folder_btn)
        path_ops.addStretch(1)
        self._path_ops = QWidget()
        self._path_ops.setLayout(path_ops)
        self._path_ops.hide()
        lay.addWidget(self._path_ops)
        self._slim_btn = QPushButton("PPT 瘦身")
        self._slim_btn.setObjectName("detailAction")
        self._slim_btn.setToolTip("分析体积来源，并生成一个不覆盖源文件的瘦身副本")
        self._slim_btn.setEnabled(False)
        self._slim_btn.clicked.connect(lambda: self._path and self.slim_requested.emit(self._path))
        lay.addWidget(self._slim_btn, 0, Qt.AlignLeft)
        lay.addStretch(1)
        return scroll

    # ---------- 交互 ----------
    def _sec_title(self, text: str) -> QLabel:
        lbl = QLabel(text)
        lbl.setObjectName("detailSecT")
        return lbl

    @staticmethod
    def _clear(box: QVBoxLayout) -> None:
        while box.count():
            it = box.takeAt(0)
            if it.widget():
                it.widget().deleteLater()

    # ---------- 数据 ----------
    def clear_selection(self) -> None:
        self._path = None
        self._meta_label.setText("← 选中左侧文件查看详情")
        self._path_label.setText("")
        self._path_ops.hide()
        self._sync_slim_button()
        self.timeline.clear("选中一份稿子，看它的历史版本")
        self._set_version_count(0)
        self._clear(self._outline_box)

    def set_file_actions_enabled(self, enabled: bool) -> None:
        self._file_actions_enabled = bool(enabled)
        for btn in self.findChildren(QPushButton):
            if btn.objectName() in {"verBtn", "outlineItem"}:
                btn.setEnabled(enabled)
        self._sync_slim_button()

    def _sync_slim_button(self) -> None:
        is_pptx = bool(self._path and str(self._path).lower().endswith(".pptx"))
        self._slim_btn.setEnabled(self._file_actions_enabled and is_pptx)

    def _set_version_count(self, count: int) -> None:
        self.tabs.setTabText(self.version_tab_index(), f"历史 {count}" if count > 1 else "历史")

    def update_for(self, r, versions: int = 0, *, versioning_enabled: bool = True) -> None:
        self._path = r.path
        self._sync_slim_button()
        parts = []
        sz = _fmt_size(r.size)
        if sz:
            parts.append(f"大小 {sz}")
        if r.page_count:
            parts.append(f"{r.page_count} 页")
        mtime = getattr(r, "mtime", 0) or 0
        if mtime > 0:
            tm = _fmt_ts(mtime)
            if tm:
                parts.append(f"修改于 {tm}")
        self._meta_label.setText("　·　".join(parts))
        self._path_label.setText(str(r.path))
        self._path_ops.show()
        self._path_label.setToolTip(str(r.path))

        self._set_version_count(int(versions or 0) if versioning_enabled else 0)

    def set_outline(self, titles: list) -> None:
        """titles: [(page_no, title)]，点击跳到该页预览。"""
        self._clear(self._outline_box)
        if not titles:
            tip = QLabel("（无可提取的页标题）")
            tip.setObjectName("detailMuted")
            self._outline_box.addWidget(tip)
            return
        for page_no, title in titles:
            b = QPushButton(f"{page_no}. {title}")
            b.setObjectName("outlineItem")
            b.clicked.connect(lambda _=False, p=page_no: self.page_requested.emit(p))
            self._outline_box.addWidget(b)
