"""历史版本界面：点一个时间，看那时候的样子；合适就换回去。

只有两件东西：
  * HistoryTimeline —— 一份稿子的时间线（大预览 + 时间点）。版本页和右侧详情「历史」共用。
  * HistoryPage     —— 左边最近改过的稿子，右边它的时间线。

这里不碰文件：换版本、另开、导出都发信号交给主窗口，主窗口统一排队执行并把结果告诉
``show_notice``。版本数据与预览图经 manager 在后台线程取。
"""
from __future__ import annotations

import datetime
import os

from PySide6.QtCore import QRect, QSize, Qt, QTimer, Signal
from PySide6.QtGui import QColor, QFont, QPainter, QPixmap
from PySide6.QtWidgets import (
    QAbstractItemView, QBoxLayout, QFrame, QHBoxLayout, QLabel, QLineEdit, QListWidget, QListWidgetItem, QMenu,
    QPushButton, QSizePolicy, QStyle, QStyledItemDelegate, QVBoxLayout, QWidget,
)

from .bg_task import BackgroundTask

_WEEKDAYS = "一二三四五六日"
_ROLE = Qt.UserRole
_NARROW_BELOW = 560   # 组件窄于这个宽度，时间点列表放到预览下面
_FILTER_FROM = 8   # 稿子多到这个数才需要筛选框
EMPTY_TEXT = "改过的稿子会出现在这里\n\n用 PowerPoint 或 WPS 打开、修改、保存，就会自动留下一版"


def day_label(ts: float, now: datetime.datetime | None = None) -> str:
    when = datetime.datetime.fromtimestamp(ts)
    today = (now or datetime.datetime.now()).date()
    gap = (today - when.date()).days
    if gap == 0:
        return "今天"
    if gap == 1:
        return "昨天"
    if when.year != today.year:
        return f"{when.year} 年 {when.month} 月 {when.day} 日"
    return f"{when.month} 月 {when.day} 日 周{_WEEKDAYS[when.weekday()]}"


def moment_label(ts: float, now: datetime.datetime | None = None) -> str:
    return f"{day_label(ts, now).split(' 周')[0]} {datetime.datetime.fromtimestamp(ts):%H:%M}"


def run_detached(owner: QWidget, fn, done, label: str) -> None:
    """没有主窗口代管时的后台执行：任务挂在 owner 上，窗口没了就不再回调。"""
    tasks = owner.__dict__.setdefault("_history_tasks", [])
    task = BackgroundTask(fn, label)
    tasks.append(task)
    task.done.connect(done)
    task.finished.connect(lambda: tasks.remove(task) if task in tasks else None)
    task.start()


class _ElidedLabel(QLabel):
    """一行放不下就中间省略，完整内容在提示里。"""

    def __init__(self, text: str = "", parent=None):
        super().__init__(parent)
        self._full = ""
        self.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        self.set_full_text(text)

    def set_full_text(self, text: str) -> None:
        self._full = text
        self.setToolTip(text)
        self._elide()

    def resizeEvent(self, event):  # noqa: N802
        super().resizeEvent(event)
        self._elide()

    def _elide(self) -> None:
        self.setText(self.fontMetrics().elidedText(self._full, Qt.ElideMiddle, max(20, self.width())))


class _RowDelegate(QStyledItemDelegate):
    """两行一条：上面粗体标题（右侧可带小标签），下面一行灰字；header 行只有小标题。"""

    def __init__(self, tok, parent=None):
        super().__init__(parent)
        self._tok = tok

    def sizeHint(self, option, index):  # noqa: N802
        data = index.data(_ROLE) or {}
        if data.get("header"):
            return QSize(10, 30)
        return QSize(10, 52 if data.get("sub") else 36)

    def paint(self, painter: QPainter, option, index) -> None:
        data = index.data(_ROLE) or {}
        tok = self._tok()
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing)
        rect = option.rect.adjusted(0, 2, -2, -2)
        base = QFont(option.font)
        if data.get("header"):
            base.setPixelSize(11)
            painter.setFont(base)
            painter.setPen(_color(tok.get("ink3")))
            painter.drawText(rect.adjusted(8, 4, -8, 0), Qt.AlignVCenter | Qt.AlignLeft, data["header"])
            painter.restore()
            return
        selected = bool(option.state & QStyle.State_Selected)
        if selected or option.state & QStyle.State_MouseOver:
            painter.setPen(Qt.NoPen)
            painter.setBrush(_color(tok.get("sel" if selected else "hover")))
            painter.drawRoundedRect(rect, 8, 8)
        inner = rect.adjusted(10, 0, -10, 0)
        sub = str(data.get("sub") or "")
        title_rect = QRect(inner.left(), rect.top() + (6 if sub else 0), inner.width(), 20 if sub else rect.height())
        tag = str(data.get("tag") or "")
        if tag:
            base.setPixelSize(11)
            painter.setFont(base)
            width = painter.fontMetrics().horizontalAdvance(tag)
            painter.setPen(_color(tok.get("acc")))
            painter.drawText(title_rect, Qt.AlignVCenter | Qt.AlignRight, tag)
            title_rect.setRight(title_rect.right() - width - 8)
        base.setPixelSize(13)
        base.setWeight(QFont.DemiBold if selected or data.get("strong") else QFont.Medium)
        painter.setFont(base)
        painter.setPen(_color(tok.get("ink1")))
        painter.drawText(title_rect, Qt.AlignVCenter | Qt.AlignLeft, painter.fontMetrics().elidedText(
            str(data.get("title") or ""), data.get("elide", Qt.ElideRight), title_rect.width()))
        if sub:
            base.setPixelSize(12)
            base.setWeight(QFont.Normal)
            painter.setFont(base)
            painter.setPen(_color(tok.get("ink3")))
            sub_rect = QRect(inner.left(), title_rect.bottom() + 1, inner.width(), 18)
            painter.drawText(sub_rect, Qt.AlignVCenter | Qt.AlignLeft,
                             painter.fontMetrics().elidedText(sub, Qt.ElideRight, sub_rect.width()))
        painter.restore()


def _color(value) -> QColor:
    """主题色既有 #RRGGBB 也有 rgba(r,g,b,a)，QColor 不认后一种。"""
    text = str(value or "#888888").strip()
    if text.startswith("rgba("):
        r, g, b, a = (part.strip() for part in text[5:-1].split(","))
        return QColor(int(r), int(g), int(b), round(float(a) * 255))
    return QColor(text)


def _list(tok, name: str) -> QListWidget:
    widget = QListWidget()
    widget.setObjectName("historyList")
    widget.setAccessibleName(name)
    widget.setItemDelegate(_RowDelegate(tok, widget))
    widget.setMouseTracking(True)
    widget.setFrameShape(QFrame.NoFrame)
    widget.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
    widget.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
    return widget


def _row(data: dict) -> QListWidgetItem:
    item = QListWidgetItem()
    item.setData(_ROLE, data)
    item.setData(Qt.AccessibleTextRole, data.get("header") or f"{data.get('title', '')} {data.get('sub', '')}")
    if data.get("tip"):
        item.setToolTip(data["tip"])
    if data.get("header"):
        item.setFlags(Qt.NoItemFlags)
    return item


class _Preview(QWidget):
    """按比例铺满的页面图；没有图时居中显示一句话。"""

    clicked = Signal()

    def __init__(self, tok, parent=None):
        super().__init__(parent)
        self._tok = tok
        self._pixmap = QPixmap()
        self._scaled = QPixmap()
        self._text = ""
        self.setMinimumWidth(160)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)

    def show_image(self, path: str) -> bool:
        pixmap = QPixmap(path)
        if pixmap.isNull():
            return False
        self._pixmap, self._scaled, self._text = pixmap, QPixmap(), ""
        self.update()
        return True

    def show_text(self, text: str, *, keep_image: bool = False) -> None:
        """keep_image：换版本途中先留着旧图、压一层淡色，画面不闪白。"""
        if not keep_image:
            self._pixmap = self._scaled = QPixmap()
        self._text = text
        self.update()

    def has_image(self) -> bool:
        return not self._pixmap.isNull()

    def text(self) -> str:
        return self._text

    def aspect(self) -> float:
        """高 / 宽；还没有图时按 16:9 占位。"""
        return self._pixmap.height() / self._pixmap.width() if self.has_image() else 0.5625

    def resizeEvent(self, event):  # noqa: N802
        self._scaled = QPixmap()
        super().resizeEvent(event)

    def mousePressEvent(self, event):  # noqa: N802
        if event.button() == Qt.LeftButton:
            self.clicked.emit()
        super().mousePressEvent(event)

    def paintEvent(self, _event):  # noqa: N802
        tok = self._tok()
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        area = self.rect().adjusted(1, 1, -1, -1)
        if self.has_image():
            if self._scaled.isNull():
                ratio = self.devicePixelRatioF()
                self._scaled = self._pixmap.scaled(
                    area.size() * ratio, Qt.KeepAspectRatio, Qt.SmoothTransformation)
                self._scaled.setDevicePixelRatio(ratio)
            size = self._scaled.deviceIndependentSize().toSize()
            target = QRect(area.left() + (area.width() - size.width()) // 2,
                           area.top() + (area.height() - size.height()) // 2,
                           size.width(), size.height())
            painter.drawPixmap(target.topLeft(), self._scaled)
            painter.setPen(_color(tok.get("bd")))
            painter.setBrush(Qt.NoBrush)
            painter.drawRect(target.adjusted(0, 0, -1, -1))
            if self._text:
                veil = _color(tok.get("win"))
                veil.setAlpha(170)
                painter.fillRect(target, veil)
                area = target
        else:
            painter.setPen(Qt.NoPen)
            painter.setBrush(_color(tok.get("field")))
            painter.drawRoundedRect(area, 10, 10)
        if self._text:
            painter.setPen(_color(tok.get("ink2")))
            painter.drawText(area.adjusted(16, 8, -16, -8), Qt.AlignCenter | Qt.TextWordWrap, self._text)


class HistoryTimeline(QWidget):
    switch_requested = Signal(str, str)     # 恢复成这一版：path, version_id
    view_requested = Signal(str, str)       # 另开一份看
    export_requested = Signal(str, str)     # 导出为文件
    folder_requested = Signal(str)

    def __init__(self, tok, *, compact: bool = False, run_bg=None, parent=None):
        """tok：返回当前主题色表的函数。run_bg(fn, done, label)：主窗口代管的后台执行。"""
        super().__init__(parent)
        self._tok = tok
        self._run = run_bg or (lambda fn, done, label: run_detached(self, fn, done, label))
        self._mgr = None
        self._path = ""
        self._versions: list[dict] = []
        self._exists = True
        self._current_id = ""        # 与磁盘上现在这份一致的那一版
        self._page = 1
        self._page_pinned = False    # 用户自己翻过页：换版本时停在同一页，方便前后对着看
        self._load_token = 0
        self._shown: tuple[str, int] | None = None
        self._rendering = False
        self._active = False
        self._busy = False
        self._follow = False
        self._compact = compact
        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.setInterval(120)
        self._timer.timeout.connect(self._render_now)
        self._build()
        self._sync()

    # ---------- 结构 ----------
    def _build(self) -> None:
        self.preview = _Preview(self._tok)
        self.preview.clicked.connect(self._retry_preview)
        self.prev_btn, self.next_btn = QPushButton("‹"), QPushButton("›")
        for button, step, name in ((self.prev_btn, -1, "上一页"), (self.next_btn, 1, "下一页")):
            button.setObjectName("ghost")
            button.setFixedWidth(34)
            button.setToolTip(name)
            button.setAccessibleName(name)
            button.clicked.connect(lambda _=False, step=step: self._turn(step))
        self.page_label = QLabel("")
        self.page_label.setObjectName("historyPage")
        self.page_label.setAlignment(Qt.AlignCenter)
        self.switch_btn = QPushButton("恢复成这一版")
        self.switch_btn.setObjectName("primary")
        self.switch_btn.setToolTip("稿子换成这时候的样子；现在的内容会先自动留一版，随时能换回来")
        self.switch_btn.clicked.connect(lambda: self._emit(self.switch_requested))
        self.view_btn = QPushButton("另开一份看")
        self.view_btn.setToolTip("用 PowerPoint 打开这一版的只读副本，不影响现在的稿子")
        self.view_btn.clicked.connect(lambda: self._emit(self.view_requested))
        self.more_btn = QPushButton("…")
        self.more_btn.setObjectName("ghost")
        self.more_btn.setFixedWidth(36)
        self.more_btn.setAccessibleName("更多")
        self.more_btn.clicked.connect(self._show_more)
        self.notice = QLabel("")
        self.notice.setObjectName("historyNotice")
        self.notice.setWordWrap(True)
        self.notice_btn = QPushButton("")
        self.notice_btn.setObjectName("ghost")
        self._notice_action = None
        self.notice_btn.clicked.connect(self._run_notice_action)
        self.notice_bar = QWidget()
        bar = QHBoxLayout(self.notice_bar)
        bar.setContentsMargins(0, 0, 0, 0)
        bar.addWidget(self.notice, 1)
        bar.addWidget(self.notice_btn)
        self.notice_bar.hide()
        self.list = _list(self._tok, "历史版本")
        self.list.currentItemChanged.connect(lambda *_: self._on_select())
        self.list.itemDoubleClicked.connect(lambda *_: self._emit(self.view_requested))

        self._body = QWidget()
        nav = QHBoxLayout()
        nav.setSpacing(4)
        nav.addWidget(self.prev_btn)
        nav.addWidget(self.page_label)
        nav.addWidget(self.next_btn)
        ops = QHBoxLayout()
        ops.setSpacing(8)
        ops.addWidget(self.switch_btn)
        ops.addWidget(self.view_btn)
        ops.addWidget(self.more_btn)
        self.empty = QLabel("")
        self.empty.setObjectName("historyEmpty")
        self.empty.setAlignment(Qt.AlignCenter)
        self.empty.setWordWrap(True)
        root = QVBoxLayout(self)
        root.setSpacing(8)
        if self._compact:   # 详情面板里上方已有文件名
            root.setContentsMargins(13, 12, 13, 12)
        else:
            root.setContentsMargins(0, 0, 0, 0)
            head = QVBoxLayout()
            head.setSpacing(1)
            self.name_label = _ElidedLabel()
            self.name_label.setObjectName("historyName")
            self.folder_label = _ElidedLabel()
            self.folder_label.setObjectName("historyFolder")
            head.addWidget(self.name_label)
            head.addWidget(self.folder_label)
            root.addLayout(head)
        self._flow = QBoxLayout(QBoxLayout.LeftToRight, self._body)
        self._flow.setContentsMargins(0, 0, 0, 0)
        self._flow.setSpacing(14)
        left = QVBoxLayout()
        left.setSpacing(10)
        left.addWidget(self.preview)
        foot = QHBoxLayout()
        foot.setSpacing(0)
        foot.addLayout(nav)
        foot.addStretch(1)
        foot.addLayout(ops)
        left.addLayout(foot)
        left.addWidget(self.notice_bar)
        self._flow.addLayout(left, 1)
        self._flow.addWidget(self.list)
        self._fit_timer = QTimer(self)
        self._fit_timer.setSingleShot(True)
        self._fit_timer.setInterval(0)
        self._fit_timer.timeout.connect(self._fit_preview)
        left.addStretch(1)
        root.addWidget(self._body, 1)
        root.addWidget(self.empty, 1)

    def resizeEvent(self, event):  # noqa: N802
        super().resizeEvent(event)
        self._fit_timer.start()

    def _fit_preview(self) -> None:
        """预览框正好包住页面，按钮贴在图下面；窄了就把时间点挪到图下面。"""
        whole = self._body.width()
        narrow = whole < _NARROW_BELOW
        self._flow.setDirection(QBoxLayout.TopToBottom if narrow else QBoxLayout.LeftToRight)
        self._flow.setStretch(0, 0 if narrow else 1)
        self._flow.setStretch(1, 1 if narrow else 0)
        side = 190 if self._compact else 244
        if narrow:
            self.list.setMinimumWidth(0)
            self.list.setMaximumWidth(16777215)
        else:
            self.list.setFixedWidth(side)
        width = whole if narrow else whole - side - self._flow.spacing()
        room = self._body.height() * (0.45 if narrow else 1) - self.switch_btn.sizeHint().height() - 60
        self.preview.setFixedHeight(max(112, min(round(room), round(width * self.preview.aspect()))))

    # ---------- 数据 ----------
    def set_manager(self, manager) -> None:
        self._mgr = manager
        if manager is None:
            self.clear("历史版本已关闭\n\n可在「设置 → 功能」里打开")

    def path(self) -> str:
        return self._path

    def clear(self, text: str = "") -> None:
        self._load_token += 1
        self._path = ""
        self._versions = []
        self._shown = None
        self.list.clear()
        self.preview.show_text("")
        self.empty.setText(text)
        self._sync()

    def set_active(self, active: bool) -> None:
        """看得见时才生成预览；看不见就不碰 PowerPoint。"""
        if active == self._active:
            return
        self._active = active
        if active:
            self._queue_preview()
        else:
            self._timer.stop()

    def show_document(self, path: str, *, keep_position: bool = True) -> None:
        """换到某份稿子；同一份再次调用就是刷新，保留正在看的位置。"""
        if self._mgr is None or not path:
            return
        same = keep_position and os.path.normcase(path) == os.path.normcase(self._path)
        if not same:
            self._path = path
            self._page_pinned = False
            self._versions = []
            self.list.clear()
            self._shown = None
            self.preview.show_text("")
            self.empty.setText("")
            self.hide_notice()
        self._load_token += 1
        token, mgr = self._load_token, self._mgr
        self._run(lambda: mgr.history(path), lambda result: self._loaded(token, result), "history-load")
        self._sync()

    def follow_newest(self) -> None:
        """下一次刷新选中最上面那版（刚换完版本，「现在」就是它）。"""
        self._follow = True

    def _loaded(self, token: int, result: object) -> None:
        if token != self._load_token:
            return
        if not isinstance(result, dict):
            self.empty.setText("历史版本暂时读不出来，稍后再试")
            self._sync()
            return
        newest, self._follow = self._follow, False
        follow_newest = newest or not self._versions or self.selected_id() == str(self._versions[0]["version_id"])
        keep = "" if follow_newest else self.selected_id()
        self._versions = list(result.get("versions") or [])
        self._exists = bool(result.get("exists", True))
        self._current_id = str(result.get("current_id") or "")
        if not self._versions:
            self.empty.setText("这份稿子还没有历史版本\n\n打开改一改、保存一下，就会自动留下一版")
        self._fill(keep)
        self._sync()

    def _fill(self, keep: str) -> None:
        self.list.blockSignals(True)
        self.list.clear()
        now = datetime.datetime.now()
        day = ""
        target = None
        last = len(self._versions) - 1
        for index, version in enumerate(self._versions):
            ts = float(version.get("ts") or 0)
            label = day_label(ts, now)
            if label != day:
                day = label
                self.list.addItem(_row({"header": day}))
            vid = str(version["version_id"])
            broken = str(version.get("health") or "ok") != "ok"
            sub = str(version.get("changed") or "").strip()
            if broken:
                sub = "这一版已损坏，不能恢复"
            elif not sub:
                sub = "最早的一版" if index == last else "有改动"
            item = _row({"title": f"{datetime.datetime.fromtimestamp(ts):%H:%M}", "sub": sub,
                         "tag": "现在" if vid == self._current_id else "", "tip": sub, "vid": vid,
                         "version": version, "broken": broken})
            self.list.addItem(item)
            if target is None and (vid == keep or not keep):
                target = item
        self.list.blockSignals(False)
        if target is None:
            target = next((self.list.item(i) for i in range(self.list.count())
                           if (self.list.item(i).data(_ROLE) or {}).get("vid")), None)
        if target is not None:
            self.list.setCurrentItem(target)
            if self.list.row(target) <= 1:
                self.list.scrollToTop()   # 第一版上面还有一行日期，别被卷走
            self._on_select()

    # ---------- 选择与翻页 ----------
    def _selected(self) -> dict:
        item = self.list.currentItem()
        data = item.data(_ROLE) if item is not None else None
        return data if isinstance(data, dict) and data.get("vid") else {}

    def selected_id(self) -> str:
        return str(self._selected().get("vid") or "")

    def page(self) -> int:
        return self._page

    def _page_count(self) -> int:
        version = self._selected().get("version") or {}
        return max(1, int(version.get("page_count") or 1))

    def _on_select(self) -> None:
        version = self._selected().get("version") or {}
        if version:
            wanted = self._page if self._page_pinned else int(version.get("first_page") or 1)
            self._page = min(max(1, wanted), self._page_count())
        self._sync()
        self._queue_preview()

    def _turn(self, step: int) -> None:
        page = min(max(1, self._page + step), self._page_count())
        if page != self._page:
            self._page = page
            self._page_pinned = True
            self._sync()
            self._queue_preview()

    def keyPressEvent(self, event):  # noqa: N802
        if event.key() in (Qt.Key_Left, Qt.Key_Right):
            self._turn(-1 if event.key() == Qt.Key_Left else 1)
            return
        super().keyPressEvent(event)

    # ---------- 预览：同时只生成一张，途中换了就接着生成最后那张 ----------
    def _queue_preview(self) -> None:
        if not self._active or not self._selected() or self._selected().get("broken"):
            if self._selected().get("broken"):
                self._shown = None
                self.preview.show_text("这一版已损坏，看不了也恢复不了")
            return
        if (self.selected_id(), self._page) == self._shown:
            self.preview.show_text("", keep_image=True)
            return
        self._timer.start()

    def _retry_preview(self) -> None:
        if self._selected() and not self.preview.has_image():
            self._shown = None
            self._queue_preview()

    def _render_now(self) -> None:
        if self._rendering or not self._active or self._mgr is None or not self._selected():
            return
        want = (self.selected_id(), self._page)
        if want == self._shown:
            return
        self._rendering = True
        self.preview.show_text("正在打开这一版…", keep_image=True)
        mgr = self._mgr
        self._run(lambda: mgr.version_preview(*want), lambda image: self._rendered(want, image),
                  "history-preview")

    def _rendered(self, want: tuple[str, int], image: object) -> None:
        self._rendering = False
        if not self._active:
            return
        if want != (self.selected_id(), self._page):
            self._render_now()
            return
        if image and self.preview.show_image(str(image)):
            self._shown = want
            self._fit_preview()
        else:
            self._shown = None
            self.preview.show_text("这一页暂时没法预览，点一下重试\n（不影响恢复和另开）")

    # ---------- 动作 ----------
    def _emit(self, signal) -> None:
        vid = self.selected_id()
        if vid and not self._busy and not self._selected().get("broken"):
            signal.emit(self._path, vid)

    def _show_more(self) -> None:
        menu = QMenu(self)
        menu.addAction("导出为文件…", lambda: self._emit(self.export_requested))
        menu.addAction("打开所在文件夹", lambda: self.folder_requested.emit(self._path))
        menu.popup(self.more_btn.mapToGlobal(self.more_btn.rect().bottomLeft()))
        menu.aboutToHide.connect(menu.deleteLater)

    def set_busy(self, busy: bool) -> None:
        self._busy = bool(busy)
        self._sync()

    def show_notice(self, text: str, action_text: str = "", action=None) -> None:
        self.notice.setText(text)
        self._notice_action = action
        self.notice_btn.setText(action_text)
        self.notice_btn.setVisible(bool(action_text and action))
        self.notice_bar.show()

    def hide_notice(self) -> None:
        self._notice_action = None
        self.notice_bar.hide()

    def _run_notice_action(self) -> None:
        action = self._notice_action
        self.hide_notice()
        if action is not None:
            action()

    def _sync(self) -> None:
        has = bool(self._versions)
        if has and not self._body.isVisible():
            self._fit_timer.start()
        self._body.setVisible(has)
        self.empty.setVisible(not has)
        if not self._compact:
            name = os.path.basename(self._path)
            self.name_label.set_full_text(name)
            folder = os.path.dirname(self._path)
            self.folder_label.set_full_text(folder if self._exists or not name else f"原文件已不在：{folder}")
        data = self._selected()
        usable = bool(data) and not data.get("broken") and not self._busy
        is_current = bool(data) and data.get("vid") == self._current_id
        count = self._page_count()
        self.page_label.setText(f"第 {self._page} / {count} 页" if has else "")
        self.prev_btn.setEnabled(has and self._page > 1)
        self.next_btn.setEnabled(has and self._page < count)
        self.switch_btn.setText("找回这份稿子" if has and not self._exists else
                                "就是现在的样子" if is_current else "恢复成这一版")
        self.switch_btn.setEnabled(usable and not is_current)
        self.view_btn.setEnabled(usable)
        self.more_btn.setEnabled(bool(data) and not self._busy)


class HistoryPage(QWidget):
    """左：最近改过的稿子；右：选中那份的时间线。"""

    left = Signal()   # 页面看不见了，可以放掉预览占的东西

    def __init__(self, tok, *, run_bg=None, parent=None):
        super().__init__(parent)
        self.setObjectName("historyPage")
        self._tok = tok
        self._run = run_bg or (lambda fn, done, label: run_detached(self, fn, done, label))
        self._mgr = None
        self._docs: list[dict] = []
        self._focus = ""
        self._token = 0
        self._dirty = True
        root = QHBoxLayout(self)
        root.setContentsMargins(16, 12, 16, 14)
        root.setSpacing(16)
        self._side = QWidget()
        self._side.setFixedWidth(270)
        side = QVBoxLayout(self._side)
        side.setContentsMargins(0, 0, 0, 0)
        side.setSpacing(8)
        self.filter = QLineEdit()
        self.filter.setPlaceholderText("按文件名找")
        self.filter.setClearButtonEnabled(True)
        self.filter.textChanged.connect(lambda _text: self._fill())
        side.addWidget(self.filter)
        self.docs = _list(self._tok, "改过的稿子")
        self.docs.currentItemChanged.connect(lambda *_: self._on_doc())
        side.addWidget(self.docs, 1)
        self.timeline = HistoryTimeline(tok, run_bg=run_bg)
        root.addWidget(self._side)
        root.addWidget(self.timeline, 1)
        self._side.hide()

    def set_manager(self, manager) -> None:
        self._mgr = manager
        self.timeline.set_manager(manager)
        self._docs = []
        self._dirty = True
        if self.isVisible():
            self.refresh()

    def showEvent(self, event):  # noqa: N802
        super().showEvent(event)
        self.timeline.set_active(True)
        self.refresh()

    def hideEvent(self, event):  # noqa: N802
        super().hideEvent(event)
        self.timeline.set_active(False)
        self.timeline.hide_notice()
        self.left.emit()

    def refresh(self) -> None:
        if self._mgr is None:
            return
        self._dirty = False
        self._token += 1
        token, mgr = self._token, self._mgr
        self._run(lambda: mgr.recent_history(), lambda docs: self._loaded(token, docs), "history-docs")

    def note_saved(self, path: str) -> None:
        """刚留了一版：正看着就刷新，没在看就等下次进来。"""
        if self.isVisible():
            self._focus = self._focus or self.timeline.path()
            self.refresh()
            if os.path.normcase(path) == os.path.normcase(self.timeline.path()):
                self.timeline.show_document(path)

    def focus_document(self, path: str) -> None:
        """从搜索结果、首页跳过来：直接看这一份，它不在列表里也照样显示。"""
        self._focus = path
        self.filter.clear()
        self.timeline.show_document(path)
        self._fill()

    def _loaded(self, token: int, docs: object) -> None:
        if token != self._token:
            return
        if not isinstance(docs, list):
            self.timeline.clear("历史版本暂时读不出来，稍后再试")
            return
        self._docs = docs
        self._fill()

    def _fill(self) -> None:
        wanted = os.path.normcase(self._focus or self.timeline.path())
        needle = self.filter.text().strip().casefold()
        docs = [d for d in self._docs if needle in os.path.basename(str(d["path"])).casefold()]
        if self._focus and not needle and all(
                os.path.normcase(str(d["path"])) != wanted for d in self._docs):
            docs.insert(0, {"path": self._focus, "versions": 0, "latest_ts": 0})
        self.filter.setVisible(len(self._docs) >= _FILTER_FROM or bool(needle))
        self._side.setVisible(bool(docs) or bool(needle))
        self.docs.blockSignals(True)
        self.docs.clear()
        target = None
        for doc in docs:
            path = str(doc["path"])
            name = os.path.splitext(os.path.basename(path))[0]
            count = int(doc.get("versions") or 0)
            sub = f"{moment_label(float(doc['latest_ts']))} · {count} 版" if count else ""
            item = _row({"title": name, "sub": sub, "tip": path, "path": path})
            self.docs.addItem(item)
            if os.path.normcase(path) == wanted:
                target = item
        self.docs.blockSignals(False)
        if not docs:
            if not needle:
                self.timeline.clear(EMPTY_TEXT)
            return
        if target is None and not needle:
            target = self.docs.item(0)
        if target is not None:
            self.docs.blockSignals(True)
            self.docs.setCurrentItem(target)
            self.docs.blockSignals(False)
            self._on_doc()

    def _on_doc(self) -> None:
        item = self.docs.currentItem()
        data = item.data(_ROLE) if item is not None else None
        if not data:
            return
        path = data["path"]
        if self._focus and os.path.normcase(path) != os.path.normcase(self._focus):
            self._focus = ""
        if os.path.normcase(path) != os.path.normcase(self.timeline.path()):
            self.timeline.show_document(path)
