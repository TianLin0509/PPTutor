"""版本管理窗口：受管文档 → 版本时间线 → 恢复 / 导出 / 找回 + 跨版本搜。

全部经 manager 访问（manager 内 RLock 串行，线程安全）；不直接碰 conn。
全局 QSS 自动套用主题。
"""
from __future__ import annotations

import datetime
import os

from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QPixmap
from PySide6.QtWidgets import (
    QFileDialog,
    QComboBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMenu,
    QMessageBox,
    QPushButton,
    QSplitter,
    QVBoxLayout,
    QWidget,
)
try:
    from shiboken6 import isValid as _qt_is_valid
except Exception:  # noqa: BLE001
    def _qt_is_valid(_obj) -> bool:
        return True

from . import owner_actions
from .bg_task import BackgroundTask
from .path_helpers import ensure_pptx_suffix
from .vault_storage_dialog import VaultStorageDialog, supports_storage, storage_summary


def _fmt_ts(ts: float) -> str:
    try:
        return datetime.datetime.fromtimestamp(ts).strftime("%Y-%m-%d %H:%M:%S")
    except (OSError, OverflowError, ValueError):
        return ""


def _vget(v, key, default=""):
    try:
        return v[key]
    except (KeyError, IndexError, TypeError):
        return default


def _manager_supports(manager, name: str) -> bool:
    """Probe a lazy manager without triggering its ``__getattr__`` factory."""
    supports = getattr(type(manager), "supports", None)
    if callable(supports):
        try:
            return bool(supports(manager, name))
        except Exception:  # noqa: BLE001 capability hints are optional
            return False
    return callable(getattr(manager, name, None))


class VersionWindow(QWidget):
    _FILE_OP_BUSY_NOTICE = "已有文件操作正在进行，请稍候…"
    _DOC_POPULATE_BATCH = 160

    def __init__(self, manager, parent=None, *, embedded: bool = False):
        super().__init__(parent)
        self._embedded = embedded  # 嵌入主窗页面时跳过顶层窗语义（标题/尺寸/纯色窗底）
        self._mgr = manager
        self._cur_doc = None  # (doc_id, path, status)
        self._docs_load_token = 0
        self._docs_inflight_token: int | None = None
        self._search_token = 0
        self._search_inflight_token: int | None = None
        self._search_inflight_query: str | None = None
        self._versions_load_token = 0
        self._versions_inflight_token: int | None = None
        self._versions_inflight_doc_id: str | None = None
        self._docs_tasks: list[BackgroundTask] = []
        self._search_tasks: list[BackgroundTask] = []
        self._version_tasks: list[BackgroundTask] = []
        self._version_preview_tasks: list[BackgroundTask] = []
        self._version_preview_inflight: set[str] = set()
        self._file_tasks: list[BackgroundTask] = []
        self._storage_tasks: list[BackgroundTask] = []
        self._closing_owner = parent
        self._parent_bg_tasks = getattr(parent, "_bg_tasks", None)
        if not isinstance(self._parent_bg_tasks, list):
            self._parent_bg_tasks = None
        self._active_file_op = False
        self._reload_docs_after_file_op = False
        self._pending_versions_after_file_op: tuple[int, str, object] | None = None
        self._closing = False
        self._all_docs: list[dict] = []
        self._pending_focus: str | None = None   # 外部跳转要选中的文档路径（列表铺好再选）
        self._pending_focus_name = ""
        self._doc_population_done = False
        self._doc_filter_signature: tuple | None = None
        self._doc_filter_token = 0
        self._doc_population_token = 0
        self.setObjectName("versionWin")
        if not self._embedded:
            self.setWindowTitle("版本管理 · PPT 版 git")
            self.resize(940, 580)

        root = QVBoxLayout(self)
        root.setContentsMargins(14, 12, 14, 12)
        root.setSpacing(10)

        storage_row = QHBoxLayout()
        self.storage_label = QLabel('正在读取版本库容量…')
        self.storage_label.setWordWrap(True)
        storage_row.addWidget(self.storage_label, 1)
        self.storage_settings = QPushButton('容量与存储位置…')
        self.storage_settings.clicked.connect(self._open_storage_settings)
        storage_row.addWidget(self.storage_settings)
        self.storage_label.setVisible(supports_storage(manager))
        self.storage_settings.setVisible(supports_storage(manager))
        root.addLayout(storage_row)

        # 顶：跨版本内容搜索
        top = QHBoxLayout()
        top.addWidget(QLabel("跨版本搜内容："))
        self.search = QLineEdit()
        self.search.setPlaceholderText("找以前版本里出现过、现在可能已删的内容（某段话 / 某个词）…")
        self.search.returnPressed.connect(self._do_search)
        top.addWidget(self.search, 1)
        self.search_btn = QPushButton("搜索历史")
        self.search_btn.clicked.connect(self._do_search)
        top.addWidget(self.search_btn)
        root.addLayout(top)

        split = QSplitter(Qt.Horizontal)
        # 左：受管文档
        left = QWidget()
        ll = QVBoxLayout(left)
        ll.setContentsMargins(0, 0, 0, 0)
        ll.addWidget(QLabel("受管文档"))
        doc_filter_row = QHBoxLayout()
        self.doc_filter = QLineEdit()
        self.doc_filter.setPlaceholderText("按文件名或路径筛选…")
        self.doc_filter.textChanged.connect(self._schedule_doc_filter)
        doc_filter_row.addWidget(self.doc_filter, 1)
        self.doc_scope = QComboBox()
        self.doc_scope.addItem("全部", "all")
        self.doc_scope.addItem("现存", "active")
        self.doc_scope.addItem("已删除", "deleted")
        self.doc_scope.currentIndexChanged.connect(self._apply_doc_filter)
        doc_filter_row.addWidget(self.doc_scope)
        ll.addLayout(doc_filter_row)
        self.btn_clear_filter = QPushButton("清空筛选")
        self.btn_clear_filter.setToolTip("清空文件名筛选，并显示全部受管文档")
        self.btn_clear_filter.clicked.connect(self.clear_doc_filter)
        self.btn_clear_filter.hide()
        ll.addWidget(self.btn_clear_filter)
        self.doc_list = QListWidget()
        self.doc_list.setUniformItemSizes(True)
        self.doc_list.currentItemChanged.connect(self._on_doc)
        # 双击打开文件、右键更多操作（和搜索结果列表的手感一致）
        self.doc_list.itemDoubleClicked.connect(self._on_doc_double_clicked)
        self.doc_list.setContextMenuPolicy(Qt.CustomContextMenu)
        self.doc_list.customContextMenuRequested.connect(self._doc_context_menu)
        self.doc_list.setToolTip("双击打开文件 · 右键更多操作")
        ll.addWidget(self.doc_list, 1)
        split.addWidget(left)

        # 右：版本时间线 + 操作
        right = QWidget()
        rl = QVBoxLayout(right)
        rl.setContentsMargins(0, 0, 0, 0)
        self.right_title = QLabel("← 选择左侧文档查看版本历史")
        self.right_title.setStyleSheet("font-weight:700;")
        rl.addWidget(self.right_title)
        self.ver_list = QListWidget()
        self.ver_list.setUniformItemSizes(True)
        self.ver_list.currentItemChanged.connect(lambda *_args: self._on_version_selection_changed())
        # 双击某个版本 = 生成它的预览；右键 = 预览 / 恢复 / 导出
        self.ver_list.itemDoubleClicked.connect(self._on_version_double_clicked)
        self.ver_list.setContextMenuPolicy(Qt.CustomContextMenu)
        self.ver_list.customContextMenuRequested.connect(self._version_context_menu)
        rl.addWidget(self.ver_list, 1)
        preview_row = QHBoxLayout()
        self.version_preview = QLabel("选择版本后可生成预览")
        self.version_preview.setObjectName("versionPreview")
        self.version_preview.setFixedSize(180, 101)
        self.version_preview.setAlignment(Qt.AlignCenter)
        preview_row.addWidget(self.version_preview)
        preview_ops = QVBoxLayout()
        self.btn_preview = QPushButton("生成预览")
        self.btn_preview.clicked.connect(self._preview_selected_version)
        preview_ops.addWidget(self.btn_preview)
        preview_ops.addStretch(1)
        preview_row.addLayout(preview_ops, 1)
        rl.addLayout(preview_row)
        ops = QHBoxLayout()
        # 方案 D：主按钮是不改动任何文件的「导出此版本」；恢复会覆盖当前文件，降为次按钮并先确认
        self.btn_restore = QPushButton("恢复（覆盖当前）…")
        self.btn_restore.setToolTip("先给当前版留底，再用所选版本覆盖当前文件；会先弹窗确认")
        self.btn_restore.clicked.connect(self._restore)
        self.btn_export = QPushButton("导出此版本…")
        self.btn_export.setObjectName("primary")
        self.btn_export.clicked.connect(self._export)
        self.btn_recover = QPushButton("找回文件")
        self.btn_recover.clicked.connect(self._recover)
        self.btn_recover.setVisible(False)
        # 导出成功后出现：一键打开导出文件所在文件夹
        self.btn_open_export = QPushButton("打开导出所在文件夹")
        self.btn_open_export.hide()
        self._last_export_path = ""
        self.btn_open_export.clicked.connect(
            lambda: self._last_export_path and owner_actions.open_folder(self, self._last_export_path))
        for b in (self.btn_export, self.btn_restore, self.btn_recover, self.btn_open_export):
            ops.addWidget(b)
        # 选中版本停 0.3 秒再自动出预览（后台生成，只操作本程序自己的临时 PowerPoint 对象；
        # 结果回来时若选中已变就丢弃，见 _on_version_preview_ready）
        from PySide6.QtCore import QTimer as _DebounceTimer  # 独立引用：测试会把模块级 QTimer 换成只有 singleShot 的假件
        self._auto_preview_timer = _DebounceTimer(self)
        self._auto_preview_timer.setSingleShot(True)
        self._auto_preview_timer.setInterval(300)
        self._auto_preview_timer.timeout.connect(self._auto_preview)
        ops.addStretch(1)
        rl.addLayout(ops)
        split.addWidget(right)
        split.setSizes([300, 640])
        root.addWidget(split, 1)

        self._update_file_ops_state()
        self._apply_glass()
        self.schedule_reload_docs()
        self._storage_timer = None
        if supports_storage(manager):
            self._storage_timer = QTimer(self)
            self._storage_timer.setInterval(60000)
            self._storage_timer.timeout.connect(self._refresh_storage)
            self._refresh_storage()
            self._storage_timer.start()

    def _open_storage_settings(self):
        VaultStorageDialog(self._mgr, self).exec()
        self._refresh_storage()

    def _refresh_storage(self):
        if self._storage_tasks or not self._ui_alive():
            return
        if self._storage_timer is not None and self._storage_timer.isActive() and not self.isVisible():
            return
        def read():
            try:
                return {'ok': True, 'state': self._mgr.storage_status()}
            except Exception as exc:
                import logging
                logging.getLogger(__name__).warning('version storage status unavailable', exc_info=True)
                return {'ok': False, 'error': str(exc)}
        task = BackgroundTask(read, 'vault-storage-status', None)
        self._track_bg_task(task, self._storage_tasks)
        def ready(result):
            if not self._ui_alive():
                return
            if not isinstance(result, dict) or not result.get('ok'):
                self.storage_label.setText('容量无法读取：' + str((result or {}).get('error', '任务未完成')))
                return
            state = result['state']
            self.storage_label.setText(storage_summary(state))
            self.storage_label.setToolTip(state['directory'] + '\n' + str(state.get('last_error') or ''))
            self.storage_label.setStyleSheet('color:#b54708;' if state.get('blocked') or state.get('last_error') else '')
        task.done.connect(ready)
        task.finished.connect(lambda: self._forget_bg_task(task, self._storage_tasks))
        task.start()

    def _apply_glass(self) -> None:
        """玻璃质感：给独立窗口套当前主题的纯色窗底（默认透明底在深色主题下显得「挫」）。
        嵌入主窗页面时跳过：透明底随主窗 central，与其它页一致。"""
        if self._embedded:
            return
        try:
            from ..config import get_theme
            from . import theme as _th
            t = _th.tok(get_theme())
            self.setStyleSheet(f"QWidget#versionWin {{ background: {t['win']}; }}")
        except Exception:  # noqa: BLE001 样式失败不影响功能
            pass

    def _ui_alive(self) -> bool:
        if self._closing or not _qt_is_valid(self):
            return False
        owner = getattr(self, "_closing_owner", None)
        try:
            return owner is None or not getattr(owner, "_closing", False)
        except RuntimeError:
            return False

    def _track_bg_task(self, task, bucket: list) -> None:
        bucket.append(task)
        if self._parent_bg_tasks is not None and task not in self._parent_bg_tasks:
            self._parent_bg_tasks.append(task)

    def _forget_bg_task(self, task, bucket: list) -> None:
        parent_tasks = self._parent_bg_tasks
        try:
            if task in bucket:
                bucket.remove(task)
        except RuntimeError:
            pass
        if parent_tasks is not None and task in parent_tasks:
            parent_tasks.remove(task)

    def closeEvent(self, event):  # noqa: N802
        self._closing = True
        if self._storage_timer is not None:
            self._storage_timer.stop()
        self._docs_load_token += 1
        self._search_token += 1
        self._versions_load_token += 1
        self._doc_population_token += 1
        super().closeEvent(event)

    def _set_file_ops_enabled(self, enabled: bool) -> None:
        if not enabled:
            for btn in (self.btn_restore, self.btn_export, self.btn_recover, self.btn_preview):
                btn.setEnabled(False)
            return
        self._update_file_ops_state()

    def _set_navigation_enabled(self, enabled: bool) -> None:
        self.doc_list.setEnabled(enabled)
        self.ver_list.setEnabled(enabled)
        self.doc_filter.setEnabled(enabled)
        self.doc_scope.setEnabled(enabled)
        self.search.setEnabled(enabled)
        self.search_btn.setEnabled(enabled)

    def _update_file_ops_state(self) -> None:
        on = not self._active_file_op
        ctx = self._sel_version_context()
        has_version = ctx is not None
        version_id = ctx[0] if ctx else ""
        current_item = self.ver_list.currentItem()
        current_data = current_item.data(Qt.UserRole) if current_item else None
        healthy = not isinstance(current_data, dict) or str(
            current_data.get("health") or "ok"
        ) == "ok"
        recoverable = isinstance(self._cur_doc, tuple) and self._cur_doc[2] == "deleted"
        self.btn_restore.setEnabled(on and has_version and healthy)
        self.btn_export.setEnabled(on and has_version and healthy)
        self.btn_recover.setEnabled(on and recoverable)
        self.btn_preview.setEnabled(
            on
            and has_version
            and healthy
            and _manager_supports(self._mgr, "ensure_version_preview")
            and version_id not in self._version_preview_inflight
        )

    def _block_if_file_op_active(self) -> bool:
        if not self._active_file_op:
            return False
        self.right_title.setText(self._FILE_OP_BUSY_NOTICE)
        return True

    def _on_version_selection_changed(self) -> None:
        self._update_file_ops_state()
        self._show_selected_version_preview()
        timer = getattr(self, "_auto_preview_timer", None)
        if timer is not None:
            it = self.ver_list.currentItem()
            data = it.data(Qt.UserRole) if it is not None else None
            needs = (isinstance(data, dict) and data.get("version_id")
                     and str(data.get("health") or "ok") == "ok" and not data.get("thumb_path"))
            if needs:
                timer.start()   # 连续切换时只留最后一次
            else:
                timer.stop()

    def _auto_preview(self) -> None:
        """去抖后的自动预览：窗口不可见、正在做文件操作或已有预览时不触发。"""
        if not self._ui_alive() or not self.isVisible() or self._active_file_op:
            return
        self._preview_selected_version()

    def _clear_version_preview(self, text: str = "选择版本后可生成预览") -> None:
        self.version_preview.setPixmap(QPixmap())
        self.version_preview.setText(text)
        self.version_preview.setToolTip("")

    def _set_version_preview_image(self, image_path: str | None) -> bool:
        if not image_path:
            self._clear_version_preview("暂无预览")
            return False
        pm = QPixmap(str(image_path))
        if pm.isNull():
            self._clear_version_preview("预览不可用")
            return False
        self.version_preview.setText("")
        self.version_preview.setPixmap(
            pm.scaled(self.version_preview.size(), Qt.KeepAspectRatio, Qt.SmoothTransformation)
        )
        self.version_preview.setToolTip(str(image_path))
        return True

    def _show_selected_version_preview(self) -> None:
        it = self.ver_list.currentItem()
        data = it.data(Qt.UserRole) if it is not None else None
        if not isinstance(data, dict) or not data.get("version_id"):
            self._clear_version_preview()
            return
        if str(data.get("health") or "ok") != "ok":
            reason = str(data.get("health_error") or "完整性检查未通过")
            self._clear_version_preview("恢复点已隔离")
            self.version_preview.setToolTip(reason)
            return
        thumb_path = str(data.get("thumb_path") or "")
        if not self._set_version_preview_image(thumb_path):
            self._clear_version_preview("点击生成预览")

    def _preview_selected_version(self) -> None:
        ctx = self._sel_version_context()
        if not ctx or not _manager_supports(self._mgr, "ensure_version_preview"):
            return
        if self._block_if_file_op_active():
            return
        version_id = ctx[0]
        if version_id in self._version_preview_inflight:
            return
        self._version_preview_inflight.add(version_id)
        self._clear_version_preview("预览生成中...")
        self._update_file_ops_state()
        task = BackgroundTask(lambda: self._mgr.ensure_version_preview(version_id), "version-preview", self)
        self._track_bg_task(task, self._version_preview_tasks)
        task.done.connect(lambda image_path, version_id=version_id: self._on_version_preview_ready(version_id, image_path))
        task.finished.connect(
            lambda task=task, version_id=version_id: self._finish_version_preview(task, version_id))
        task.start()

    def _finish_version_preview(self, task, version_id: str) -> None:
        self._version_preview_inflight.discard(version_id)
        self._forget_bg_task(task, self._version_preview_tasks)
        if self._ui_alive():
            self._update_file_ops_state()

    def _on_version_preview_ready(self, version_id: str, image_path: object) -> None:
        if not self._ui_alive():
            return
        image = str(image_path) if image_path else ""
        for i in range(self.ver_list.count()):
            item = self.ver_list.item(i)
            data = item.data(Qt.UserRole)
            if isinstance(data, dict) and data.get("version_id") == version_id:
                new_data = dict(data)
                new_data["thumb_path"] = image
                item.setData(Qt.UserRole, new_data)
                break
        if self._sel_version() == version_id:
            self._set_version_preview_image(image)

    def _defer_doc_reload_if_file_op_active(self) -> bool:
        if not self._active_file_op:
            return False
        self._reload_docs_after_file_op = True
        return True

    # ---------- 数据加载 ----------
    def _prepare_doc_reload(self) -> int:
        self._docs_load_token += 1
        if self._search_inflight_token is not None:
            self._search_token += 1
        if self._versions_inflight_token is not None:
            self._versions_load_token += 1
        token = self._docs_load_token
        self._cur_doc = None
        self._search_inflight_token = None
        self._search_inflight_query = None
        self._versions_inflight_token = None
        self._versions_inflight_doc_id = None
        self.doc_list.clear()
        self.ver_list.clear()
        self._clear_version_preview()
        self.right_title.setText("正在加载版本文档…")
        it = QListWidgetItem("正在加载版本文档…")
        it.setData(Qt.UserRole, None)
        self.doc_list.addItem(it)
        return token

    def schedule_reload_docs(self, *, delay_ms: int = 0) -> None:
        if self._defer_doc_reload_if_file_op_active():
            return
        token = self._prepare_doc_reload()
        QTimer.singleShot(delay_ms, lambda token=token: self._run_reload_docs(token))

    def _run_reload_docs(self, token: int) -> None:
        if not self._ui_alive() or token != self._docs_load_token:
            return
        if self._docs_inflight_token == token:
            return
        task = BackgroundTask(self._load_docs, "version-doc-list-load", self)
        self._docs_inflight_token = token
        self._track_bg_task(task, self._docs_tasks)
        task.done.connect(lambda result, token=token: self._on_docs_loaded(token, result))
        task.finished.connect(
            lambda task=task, token=token: self._finish_doc_list_load(task, token))
        task.start()

    def _finish_doc_list_load(self, task, token: int) -> None:
        self._forget_bg_task(task, self._docs_tasks)
        if self._docs_inflight_token == token:
            self._docs_inflight_token = None
            # 读完时列表若已铺完，补判一次外部跳转的目标（铺列表发生在 done、早于这里）
            if getattr(self, "_doc_population_done", False):
                self._finish_pending_focus(population_done=True)

    def _load_docs(self) -> list[dict]:
        if hasattr(self._mgr, "list_docs_details"):
            return list(self._mgr.list_docs_details())
        return list(self._mgr.list_docs())

    def reload_docs(self) -> None:
        if self._defer_doc_reload_if_file_op_active():
            return
        token = self._prepare_doc_reload()
        self._run_reload_docs(token)

    def _on_docs_loaded(self, token: int, result: object) -> None:
        if not self._ui_alive() or token != self._docs_load_token:
            return
        if self._active_file_op:
            self._reload_docs_after_file_op = True
            return
        docs = list(result or []) if isinstance(result, list) else []
        self._populate_docs(docs)

    def _populate_docs(self, docs: list[dict]) -> None:
        self._all_docs = list(docs)
        self._doc_filter_signature = None
        self._apply_doc_filter()

    def _schedule_doc_filter(self, *_args) -> None:
        """Coalesce rapid typing without keeping another always-live timer."""
        self._doc_filter_token += 1
        token = self._doc_filter_token
        QTimer.singleShot(180, lambda: self._apply_scheduled_doc_filter(token))

    def _apply_scheduled_doc_filter(self, token: int) -> None:
        if token != self._doc_filter_token or self._closing:
            return
        self._apply_doc_filter()

    def _apply_doc_filter(self, *_args) -> None:
        selected = None
        current = self.doc_list.currentItem()
        if current is not None:
            data = current.data(Qt.UserRole)
            if isinstance(data, tuple):
                selected = data[0]
        query = self.doc_filter.text().strip().casefold()
        scope = str(self.doc_scope.currentData() or "all")
        signature = (query, scope, len(self._all_docs), id(self._all_docs))
        if signature == self._doc_filter_signature:
            return
        self._doc_filter_signature = signature
        docs = [
            doc
            for doc in self._all_docs
            if (scope == "all" or str(_vget(doc, "status", "active") or "active") == scope)
            and (
                not query
                or query in str(_vget(doc, "path", "") or "").casefold()
                or query in os.path.basename(
                    str(_vget(doc, "path", "") or "")
                ).casefold()
            )
        ]
        self._doc_population_token += 1
        population_token = self._doc_population_token
        self._doc_population_done = False
        self.doc_list.clear()
        filtered = bool(query) or scope != "all"
        self.btn_clear_filter.setVisible(filtered)
        if not docs:
            self._cur_doc = None
            self.ver_list.clear()
            if filtered and self._all_docs:
                # 有文档、只是被筛选挡住了：别说成「没有版本历史」，那像数据丢了
                self._clear_version_preview("没有匹配的文档")
                it = QListWidgetItem("没有匹配的文档 · 点下方「清空筛选」查看全部")
                self.right_title.setText("没有匹配的文档")
            else:
                self._clear_version_preview("还没有可恢复的版本历史")
                it = QListWidgetItem("还没有受管文档")
                self.right_title.setText("还没有可恢复的版本历史")
            it.setData(Qt.UserRole, None)
            self.doc_list.addItem(it)
            self._update_file_ops_state()
            self._doc_population_done = True
            self._finish_pending_focus(population_done=True)
            return
        selected_row = next(
            (row for row, d in enumerate(docs) if selected and d["doc_id"] == selected),
            0,
        )
        self._append_doc_population_batch(population_token, docs, 0, selected_row)

    def _append_doc_population_batch(
        self,
        token: int,
        docs: list[dict],
        start: int,
        selected_row: int,
    ) -> None:
        """Build large document lists incrementally so scope changes never freeze Qt."""
        if token != self._doc_population_token or self._closing:
            return
        end = min(start + self._DOC_POPULATE_BATCH, len(docs))
        self.doc_list.setUpdatesEnabled(False)
        try:
            for d in docs[start:end]:
                name = os.path.basename(d["path"])
                label = ("🗑 " + name + "（已删·可找回）") if d["status"] == "deleted" else name
                it = QListWidgetItem(label)
                it.setToolTip(str(d["path"]))
                it.setData(Qt.UserRole, (d["doc_id"], d["path"], d["status"]))
                self.doc_list.addItem(it)
        finally:
            self.doc_list.setUpdatesEnabled(True)
        if self._select_pending_focus():
            pass
        elif self.doc_list.currentRow() < 0 and selected_row < end:
            self.doc_list.setCurrentRow(selected_row)
        if end < len(docs):
            QTimer.singleShot(
                0,
                lambda token=token, docs=docs, start=end, selected_row=selected_row:
                    self._append_doc_population_batch(token, docs, start, selected_row),
            )
        else:
            self._doc_population_done = True
            self._finish_pending_focus(population_done=True)

    def _on_doc(self, cur, prev=None) -> None:
        if not self._ui_alive():
            return
        if cur is None:
            return
        data = cur.data(Qt.UserRole)
        if not isinstance(data, tuple):
            return
        if self._block_if_file_op_active():
            return
        self._search_token += 1
        self._search_inflight_token = None
        self._search_inflight_query = None
        self._cur_doc = data
        did, path, status = data
        deleted = status == "deleted"
        self.right_title.setText(os.path.basename(path) + ("　[已删除，可找回]" if deleted else ""))
        self.btn_recover.setVisible(deleted)
        self._fill_versions(did)

    def _fill_versions(self, doc_id: str) -> None:
        if not self._ui_alive():
            return
        if (
            self._versions_inflight_token is not None
            and self._versions_inflight_token == self._versions_load_token
            and self._versions_inflight_doc_id == doc_id
        ):
            return
        self._versions_load_token += 1
        token = self._versions_load_token
        self.ver_list.clear()
        self._clear_version_preview("正在加载版本时间线...")
        it = QListWidgetItem("正在加载版本时间线…")
        it.setData(Qt.UserRole, None)
        self.ver_list.addItem(it)
        self._update_file_ops_state()

        def _work():
            if hasattr(self._mgr, "list_versions_by_doc_details"):
                return self._mgr.list_versions_by_doc_details(doc_id)
            return [
                {
                    "version_id": v["version_id"],
                    "ts": v["ts"],
                    "page_count": v["page_count"],
                    "changed": _vget(v, "changed", ""),
                    "thumb_path": _vget(v, "thumb_path", ""),
                }
                for v in self._mgr.list_versions_by_doc(doc_id)
            ]

        task = BackgroundTask(_work, "version-list-load", self)
        self._versions_inflight_token = token
        self._versions_inflight_doc_id = doc_id
        self._track_bg_task(task, self._version_tasks)
        task.done.connect(
            lambda result, token=token, doc_id=doc_id: self._on_versions_loaded(token, doc_id, result))
        task.finished.connect(
            lambda task=task, token=token, doc_id=doc_id: self._finish_version_list_load(task, token, doc_id))
        task.start()

    def _finish_version_list_load(self, task, token: int, doc_id: str) -> None:
        self._forget_bg_task(task, self._version_tasks)
        if self._versions_inflight_token == token and self._versions_inflight_doc_id == doc_id:
            self._versions_inflight_token = None
            self._versions_inflight_doc_id = None

    def _on_versions_loaded(self, token: int, doc_id: str, result: object) -> None:
        if not self._ui_alive() or token != self._versions_load_token:
            return
        if self._active_file_op:
            self._pending_versions_after_file_op = (token, doc_id, result)
            return
        self.ver_list.clear()
        rows = list(result or []) if isinstance(result, list) else []
        if not rows:
            it = QListWidgetItem("暂无版本记录")
            it.setData(Qt.UserRole, None)
            self.ver_list.addItem(it)
            self._clear_version_preview("暂无版本记录")
            self._update_file_ops_state()
            return
        # 按会话聚类（同 session_id 连续聚为一组；无 session_id 退化为按天），每组加分组头
        groups: list[tuple[str, list]] = []
        for v in rows:
            key = self._session_key(v)
            if groups and groups[-1][0] == key:
                groups[-1][1].append(v)
            else:
                groups.append((key, [v]))
        # 批量插入期间关掉重绘，避免几百个版本逐条重排重绘；finally 保证异常时也恢复。
        self.ver_list.setUpdatesEnabled(False)
        try:
            for _key, vs in groups:
                header = self._session_label(vs)
                for j, v in enumerate(vs):
                    # 会话头作为该组首个版本项的前缀行：既呈现分组，又保持「每版一项、row 0 是版本」
                    self.ver_list.addItem(self._make_version_item(v, doc_id, header if j == 0 else ""))
        finally:
            self.ver_list.setUpdatesEnabled(True)
        self.ver_list.setCurrentRow(0)
        self._update_file_ops_state()

    def _session_key(self, v) -> str:
        sid = str(_vget(v, "session_id", "") or "").strip()
        if sid:
            return "s:" + sid
        ts = _vget(v, "ts", 0)
        try:
            return "d:" + datetime.datetime.fromtimestamp(float(ts or 0)).strftime("%Y-%m-%d")
        except (OSError, OverflowError, ValueError):
            return "d:?"

    def _session_label(self, vs: list) -> str:
        """会话分组头：日期 + 时间跨度 + 版本数（vs 为新→旧）。"""
        n = len(vs)
        try:
            d_new = datetime.datetime.fromtimestamp(float(_vget(vs[0], "ts", 0) or 0))
            d_old = datetime.datetime.fromtimestamp(float(_vget(vs[-1], "ts", 0) or 0))
        except (OSError, OverflowError, ValueError):
            return f"🗂 {n} 版"
        if d_new.date() != d_old.date():
            return f"🗂 {d_old.strftime('%m月%d日')} – {d_new.strftime('%m月%d日')}　·　{n} 版"
        if n > 1:
            return (f"🗂 {d_new.strftime('%m月%d日')}　"
                    f"{d_old.strftime('%H:%M')}–{d_new.strftime('%H:%M')}　·　{n} 版")
        return f"🗂 {d_new.strftime('%m月%d日 %H:%M')}　·　{n} 版"

    def _make_version_item(self, v, doc_id: str, header: str = "") -> QListWidgetItem:
        changed = str(_vget(v, "changed", "") or "").strip()
        health = str(_vget(v, "health", "ok") or "ok")
        body = f"{_fmt_ts(_vget(v, 'ts', 0))}　·　{_vget(v, 'page_count', 0)} 页"
        if changed:
            body = f"{body}\n  ✎ {changed}"
        if health != "ok":
            body = f"{body}\n  ⚠ 无效恢复点（已隔离）"
        label = f"{header}\n{body}" if header else body
        it = QListWidgetItem(label)
        if health != "ok":
            it.setToolTip(str(_vget(v, "health_error", "") or "完整性检查未通过"))
        doc_path = None
        if isinstance(self._cur_doc, tuple) and self._cur_doc[0] == doc_id:
            doc_path = self._cur_doc[1]
        it.setData(Qt.UserRole, {
            "version_id": _vget(v, "version_id", ""),
            "doc_path": doc_path,
            "changed": changed,
            "thumb_path": _vget(v, "thumb_path", ""),
            "health": health,
            "health_error": _vget(v, "health_error", ""),
        })
        return it

    def _sel_version(self) -> str | None:
        ctx = self._sel_version_context()
        return ctx[0] if ctx else None

    def _sel_version_context(self) -> tuple[str, str | None] | None:
        it = self.ver_list.currentItem()
        if not it:
            return None
        data = it.data(Qt.UserRole)
        if isinstance(data, dict):
            vid = data.get("version_id")
            if not vid:
                return None
            return str(vid), data.get("doc_path")
        return (data, None) if data else None

    # ---------- 操作 ----------
    def _doc_path_for_version(self, vid: str) -> str | None:
        """从版本 id 反查其所属文档的真实路径。

        跨版本搜索的命中可能属于**另一个**文档，绝不能用左侧当前选中文档(_cur_doc)的
        路径——否则会把 docB 的版本恢复/导出到 docA 的文件上（覆盖错文件，数据安全 bug）。
        """
        v = self._mgr.get_version(vid)
        if not v:
            return None
        doc = self._mgr.get_doc(v["doc_id"])
        return doc["path"] if doc else None

    def _restore(self) -> None:
        ctx = self._sel_version_context()
        if not ctx:
            return
        vid, path = ctx
        if self._block_if_file_op_active():
            return
        prev_title = self.right_title.text()
        self._active_file_op = True
        self._set_file_ops_enabled(False)
        self._set_navigation_enabled(False)
        self.right_title.setText("正在读取版本差异…")

        def prepare_restore():
            resolved_path = path or self._doc_path_for_version(vid)
            diff = None
            if resolved_path and _manager_supports(self._mgr, "describe_version_diff"):
                try:
                    diff = self._mgr.describe_version_diff(vid)
                except Exception:  # noqa: BLE001 diff is helpful but not required
                    diff = None
            return {"path": resolved_path, "diff": diff}

        task = BackgroundTask(prepare_restore, "version-restore-prepare", self)
        self._track_bg_task(task, self._file_tasks)
        task.done.connect(
            lambda payload, vid=vid, prev_title=prev_title:
            self._on_restore_prepared(vid, prev_title, payload)
        )
        task.finished.connect(
            lambda task=task: self._forget_bg_task(task, self._file_tasks)
        )
        task.start()

    def _on_restore_prepared(self, vid: str, prev_title: str, payload: object) -> None:
        if not self._ui_alive() or not self._active_file_op:
            return
        data = payload if isinstance(payload, dict) else {}
        path = str(data.get("path") or "")
        if not path:
            self._finish_restore_prepare(prev_title)
            QMessageBox.warning(self, "恢复", "找不到该版本对应的文档路径")
            return
        it = self.ver_list.currentItem()
        ver_label = (it.text().splitlines()[0].strip() if it is not None and it.text() else "所选版本")
        msg = (
            f"文档：{os.path.basename(path)}\n"
            f"位置：{os.path.dirname(path)}\n"
            f"恢复到：{ver_label}\n\n"
            "这会用所选版本覆盖当前文件。覆盖前先给当前版留底，之后随时能在时间线里找回；"
            "若当前文件本身已损坏，则直接用所选健康版本恢复。\n"
            "PowerPoint 正打开这份文件时，请先保存并关闭它。"
        )
        diff = data.get("diff")
        if isinstance(diff, dict):
            lines = [str(x).strip() for x in (diff.get("lines") or []) if str(x).strip()]
            if lines:
                msg = (
                    "这版的主要变化：\n"
                    + "\n".join(f"• {line}" for line in lines[:6])
                    + "\n\n"
                    + msg
                )
        if not owner_actions.ask(self, "恢复到所选版本？", msg, "先留底，再恢复", "取消"):
            self._finish_restore_prepare(prev_title)
            return

        # Hand the busy state directly to the actual restore task; pending
        # timeline refreshes remain queued across both phases.
        self._active_file_op = False
        self.right_title.setText(prev_title)
        self._run_file_op(
            "version-restore",
            lambda: self._mgr.restore_to(path, vid),
            "恢复",
            "正在恢复版本…",
            "已恢复到该版本",
            "恢复失败",
            lambda: self._on_doc(self.doc_list.currentItem()) if self.doc_list.currentItem() else None,
        )

    def _finish_restore_prepare(self, prev_title: str) -> None:
        reload_after = self._reload_docs_after_file_op
        self._reload_docs_after_file_op = False
        self._active_file_op = False
        self._set_navigation_enabled(True)
        if reload_after:
            self._pending_versions_after_file_op = None
            self.schedule_reload_docs()
        else:
            self._apply_pending_versions_after_file_op()
        self._set_file_ops_enabled(True)
        if self.right_title.text() in ("正在读取版本差异…", self._FILE_OP_BUSY_NOTICE):
            self.right_title.setText(prev_title)

    def _export(self) -> None:
        ctx = self._sel_version_context()
        if not ctx:
            return
        vid, path = ctx
        if self._block_if_file_op_active():
            return
        path = path or self._doc_path_for_version(vid)
        if not path:
            QMessageBox.warning(self, "导出", "找不到该版本对应的文档路径")
            return
        base = os.path.splitext(os.path.basename(path))[0]
        dest, _f = QFileDialog.getSaveFileName(self, "导出此版本", base + "_导出.pptx", "PowerPoint (*.pptx)")
        if dest:
            dest = ensure_pptx_suffix(dest)
            self._run_file_op(
                "version-export",
                lambda: self._mgr.export(path, vid, dest),
                "导出",
                "正在导出版本…",
                f"已导出到：\n{dest}",
                "导出失败",
                ok_folder=dest,
            )

    def _recover(self) -> None:
        if not self._cur_doc:
            return
        if self._block_if_file_op_active():
            return
        did, _path, _ = self._cur_doc
        self._run_file_op(
            "version-recover",
            lambda: self._mgr.recover(did),
            "找回",
            "正在从版本库重建文件…",
            "已从版本库重建出文件",
            "找回失败",
            self.schedule_reload_docs,
        )

    def _failure_text(self, fail_text: str) -> str:
        """把「恢复失败」换成可执行的下一步。

        最常见的失败是用户正开着 PowerPoint 编辑这份稿，目标文件被独占——
        此时原文件毫发无损，只需要关掉再点一次。不说清楚等于让人去猜。
        """
        reason = ""
        getter = getattr(self._mgr, "last_restore_error", None)
        if callable(getter):
            try:
                reason = str(getter() or "")
            except Exception:  # noqa: BLE001 取原因失败就退回原文案
                reason = ""
        from ..versioning import vault as vault_mod

        if reason == vault_mod.REBUILD_ERR_LOCKED:
            return (f"{fail_text}：这个文件正被 PowerPoint（或其它程序）打开。\n"
                    "请先关闭它再试一次——你的原文件没有被改动。")
        if reason == vault_mod.REBUILD_ERR_CORRUPT:
            return f"{fail_text}：这个恢复点已损坏，无法重组。请换一个版本。"
        if reason == vault_mod.REBUILD_ERR_MISSING:
            return f"{fail_text}：这个恢复点的数据已不在版本库里。请换一个版本。"
        return fail_text

    def _run_file_op(self, label: str, fn, title: str, busy_text: str,
                     ok_text: str, fail_text: str, on_ok=None, ok_folder: str = "") -> None:
        if self._block_if_file_op_active():
            return
        prev_title = self.right_title.text()
        self._active_file_op = True
        self._set_file_ops_enabled(False)
        self._set_navigation_enabled(False)
        self.right_title.setText(busy_text)
        task = BackgroundTask(fn, label, self)
        self._track_bg_task(task, self._file_tasks)

        def _done(result):
            if not self._ui_alive():
                return
            reload_after_file_op = self._reload_docs_after_file_op
            self._reload_docs_after_file_op = False
            self._active_file_op = False
            self._set_navigation_enabled(True)
            if reload_after_file_op:
                self._pending_versions_after_file_op = None
            else:
                self._apply_pending_versions_after_file_op()
            self._set_file_ops_enabled(True)
            ok = bool(result)
            if self.right_title.text() in (busy_text, self._FILE_OP_BUSY_NOTICE):
                self.right_title.setText(prev_title)
            if ok and ok_folder:
                self._last_export_path = ok_folder
                self.btn_open_export.show()
            QMessageBox.information(
                self, title, ok_text if ok else self._failure_text(fail_text))
            if ok and on_ok is not None:
                on_ok()
            if reload_after_file_op and not self._callback_is_doc_reload(on_ok):
                self.schedule_reload_docs()

        task.done.connect(_done)
        task.finished.connect(
            lambda task=task: self._forget_bg_task(task, self._file_tasks))
        task.start()

    def _apply_pending_versions_after_file_op(self) -> None:
        pending = self._pending_versions_after_file_op
        self._pending_versions_after_file_op = None
        if pending is None:
            return
        token, doc_id, result = pending
        self._on_versions_loaded(token, doc_id, result)

    def _callback_is_doc_reload(self, callback) -> bool:
        return (
            getattr(callback, "__self__", None) is self
            and getattr(callback, "__name__", "") == "schedule_reload_docs"
        )

    def focus_doc(self, path: str) -> None:
        """外部跳转（搜索结果右键「查看版本历史」）：选中这份文件。

        先清空筛选、范围设回「全部」——否则用户之前输过的筛选词会把目标挡住，
        跳过来什么都没选中。列表分批加载、或还在后台读取时，等加载到再选中；
        确实没有这份文件时明确说「还没有历史版本」，而不是静默。
        """
        if not path:
            return
        self._pending_focus = os.path.normcase(os.path.abspath(str(path)))
        self._pending_focus_name = os.path.basename(str(path))
        self.raise_()
        self.activateWindow()
        changed = False
        if self.doc_filter.text():
            self.doc_filter.blockSignals(True)
            self.doc_filter.clear()
            self.doc_filter.blockSignals(False)
            changed = True
        if self.doc_scope.currentIndex() != 0:
            self.doc_scope.blockSignals(True)
            self.doc_scope.setCurrentIndex(0)
            self.doc_scope.blockSignals(False)
            changed = True
        if changed:
            self._doc_filter_signature = None
            self._apply_doc_filter()
            return
        if self._select_pending_focus():
            return
        loading = self._docs_inflight_token is not None
        if not loading and self.doc_list.count() >= len(self._all_docs):
            self._finish_pending_focus(population_done=True)

    def _select_pending_focus(self) -> bool:
        target = getattr(self, "_pending_focus", None)
        if not target:
            return False
        for i in range(self.doc_list.count()):
            data = self.doc_list.item(i).data(Qt.UserRole)
            if isinstance(data, tuple) and len(data) >= 2 and data[1]:
                try:
                    if os.path.normcase(os.path.abspath(str(data[1]))) == target:
                        self._pending_focus = None
                        self.doc_list.setCurrentRow(i)
                        self.doc_list.scrollToItem(self.doc_list.item(i))
                        return True
                except (OSError, ValueError):
                    pass
        return False

    def _finish_pending_focus(self, *, population_done: bool) -> None:
        if not getattr(self, "_pending_focus", None) or not population_done:
            return
        if self._docs_inflight_token is not None:
            return  # 文档还在后台读取，读完会重新铺列表，那时再判
        if self._select_pending_focus():
            return
        name = getattr(self, "_pending_focus_name", "") or "这份文件"
        self._pending_focus = None
        text = f"「{name}」还没有历史版本：改存一次后会自动留版"
        self.right_title.setText(text)
        owner_actions.notify(self, text)

    def clear_doc_filter(self) -> None:
        self.doc_filter.blockSignals(True)
        self.doc_filter.clear()
        self.doc_filter.blockSignals(False)
        self.doc_scope.blockSignals(True)
        self.doc_scope.setCurrentIndex(0)
        self.doc_scope.blockSignals(False)
        self._doc_filter_signature = None
        self._apply_doc_filter()

    # ---------- 列表双击 / 右键 ----------
    def _doc_item_path(self, item) -> str:
        data = item.data(Qt.UserRole) if item is not None else None
        if isinstance(data, tuple) and len(data) >= 2 and data[1]:
            return str(data[1])
        return ""

    def _on_doc_double_clicked(self, item) -> None:
        path = self._doc_item_path(item)
        if not path:
            return
        data = item.data(Qt.UserRole)
        if len(data) >= 3 and data[2] == "deleted":
            owner_actions.notify(self, "这份文件已删除，可以点「找回文件」从版本库重建")
            return
        owner_actions.open_file(self, path)

    def _doc_context_menu(self, pos) -> None:
        item = self.doc_list.itemAt(pos)
        path = self._doc_item_path(item)
        if not path:
            return
        self.doc_list.setCurrentItem(item)
        deleted = item.data(Qt.UserRole)[2] == "deleted"
        menu = QMenu(self)
        act_open = menu.addAction("打开文件", lambda: owner_actions.open_file(self, path))
        act_open.setEnabled(not deleted)
        if owner_actions.find_owner(self) is not None:
            act_prev = menu.addAction("在搜索页预览", lambda: owner_actions.preview_in_search(self, path))
            act_prev.setEnabled(not deleted)
        menu.addAction("打开所在文件夹", lambda: owner_actions.open_folder(self, path))
        if deleted:
            menu.addAction("找回文件", self._recover)
        menu.addSeparator()
        menu.addAction("复制完整路径", lambda: owner_actions.copy_text(self, path))
        self._last_menu = menu
        owner_actions.popup(menu, self.doc_list.viewport().mapToGlobal(pos))

    def _on_version_double_clicked(self, item) -> None:
        if item is None or not item.data(Qt.UserRole):
            return
        self.ver_list.setCurrentItem(item)
        self._preview_selected_version()

    def _version_context_menu(self, pos) -> None:
        item = self.ver_list.itemAt(pos)
        if item is None or not item.data(Qt.UserRole):
            return
        self.ver_list.setCurrentItem(item)
        menu = QMenu(self)
        menu.addAction("生成预览", self._preview_selected_version)
        act_restore = menu.addAction("恢复此版本（覆盖当前）…", self._restore)
        act_restore.setEnabled(self.btn_restore.isEnabled())
        act_export = menu.addAction("导出此版本…", self._export)
        act_export.setEnabled(self.btn_export.isEnabled())
        self._last_menu = menu
        owner_actions.popup(menu, self.ver_list.viewport().mapToGlobal(pos))

    def search_history(self, query: str) -> None:
        """外部跳转：在跨版本搜框里直接搜某词。"""
        if not query:
            return
        self.search.setText(str(query))
        self._do_search()
        self.raise_()
        self.activateWindow()

    def _do_search(self) -> None:
        if not self._ui_alive():
            return
        if self._block_if_file_op_active():
            return
        q = self.search.text().strip()
        if not q:
            self._search_token += 1
            self._search_inflight_token = None
            self._search_inflight_query = None
            self.ver_list.clear()
            self._update_file_ops_state()
            if isinstance(self._cur_doc, tuple):
                did, path, status = self._cur_doc
                deleted = status == "deleted"
                self.right_title.setText(os.path.basename(path) + ("　[已删除，可找回]" if deleted else ""))
                self.btn_recover.setVisible(deleted)
                self._fill_versions(did)
            else:
                self.right_title.setText("← 选择左侧文档查看版本历史")
            return
        if (
            self._search_inflight_token is not None
            and self._search_inflight_query == q
        ):
            self.right_title.setText(f"正在搜索历史「{q}」…")
            return
        self._search_token += 1
        token = self._search_token
        self.right_title.setText(f"正在搜索历史「{q}」…")
        self.ver_list.clear()
        it = QListWidgetItem("正在搜索历史版本…")
        it.setData(Qt.UserRole, None)
        self.ver_list.addItem(it)
        self._update_file_ops_state()

        def _work():
            if hasattr(self._mgr, "search_history_details"):
                return self._mgr.search_history_details(q, limit=200)
            hits = list(self._mgr.search_history(q))
            return {"query": q, "total": len(hits), "rows": [
                {
                    "doc_path": h["doc_id"],
                    "ts": 0,
                    "page_no": h["page_no"],
                    "version_id": h["version_id"],
                }
                for h in hits[:200]
            ]}

        task = BackgroundTask(_work, "version-history-search", self)
        self._search_inflight_token = token
        self._search_inflight_query = q
        self._track_bg_task(task, self._search_tasks)
        task.done.connect(
            lambda result, token=token, query=q: self._on_history_search_done(token, query, result))
        task.finished.connect(
            lambda task=task, token=token, query=q: self._finish_history_search(task, token, query))
        task.start()

    def _finish_history_search(self, task, token: int, query: str) -> None:
        self._forget_bg_task(task, self._search_tasks)
        if self._search_inflight_token == token and self._search_inflight_query == query:
            self._search_inflight_token = None
            self._search_inflight_query = None

    def _on_history_search_done(self, token: int, query: str, result: object) -> None:
        if not self._ui_alive() or token != self._search_token:
            return
        if self._active_file_op:
            return
        self.ver_list.clear()
        self._update_file_ops_state()
        if not isinstance(result, dict):
            self.right_title.setText(f"跨版本搜「{query}」失败，请稍后重试")
            return
        rows = list(result.get("rows") or [])
        total = int(result.get("total") or 0)
        self.right_title.setText(f"跨版本搜「{query}」：命中 {total} 处历史版本")
        if not rows:
            it = QListWidgetItem("没有命中历史版本")
            it.setData(Qt.UserRole, None)
            self.ver_list.addItem(it)
            self._update_file_ops_state()
            return
        # 批量插入期间关掉重绘（同版本时间线）；finally 保证异常时也恢复。
        self.ver_list.setUpdatesEnabled(False)
        try:
            self._append_history_hits(rows)
        finally:
            self.ver_list.setUpdatesEnabled(True)
        self.ver_list.setCurrentRow(0)
        self._update_file_ops_state()

    def _append_history_hits(self, rows: list) -> None:
        for row in rows:
            ts = _fmt_ts(float(row.get("ts") or 0))
            name = row.get("name") or os.path.basename(str(row.get("doc_path") or "")) or str(row.get("doc_id") or "")
            health = str(row.get("health") or "ok")
            label = f"{name}　·　{ts}　·　第 {row.get('page_no', '')} 页"
            if health != "ok":
                label += "　⚠ 已隔离"
            it = QListWidgetItem(label)
            if health != "ok":
                it.setToolTip(str(row.get("health_error") or "完整性检查未通过"))
            it.setData(Qt.UserRole, {
                "version_id": row.get("version_id"),
                "doc_path": row.get("doc_path"),
                "health": health,
                "health_error": row.get("health_error") or "",
            })
            self.ver_list.addItem(it)
