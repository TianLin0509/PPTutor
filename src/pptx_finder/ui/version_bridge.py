"""跨线程版本事件桥：watcher 子线程留版 → Qt 队列信号 → UI 主线程槽。

VersionManager 不依赖 Qt（保持 versioning 子系统纯净）；它只回调 emit_snapshot，
本桥把回调转成 Qt 信号——signal 在主线程创建，子线程 emit 自动走 QueuedConnection，
线程安全地把事件投递到 UI 主线程，无需手写锁或轮询。
"""
from __future__ import annotations

from PySide6.QtCore import QObject, Signal


class VersionBridge(QObject):
    journal_gap = Signal(str, str)  # (卷根, 原因)：变更流水账断档，要补一次对账
    snapshotted = Signal(str, str)  # (path, version_id)
    content_changed = Signal(str)   # Word/PDF 保存，仅触发搜索索引
    runtime_error = Signal(str)     # optional service failure, queued to GUI
    feature_state = Signal(str, bool)  # backend rollback, queued to GUI
    inventory_dir_changed = Signal(str)  # 「索引所有文件」：有非内容文件变动的目录
    names_changed = Signal(object)  # 文件名热层：一批刚出现/改过的路径（list[str]）
    names_deleted = Signal(object)  # 文件名热层：一批确认被删的路径（list[str]）

    def emit_journal_gap(self, root: str, reason: str) -> None:
        self.journal_gap.emit(str(root), str(reason))

    def emit_snapshot(self, path: str, version_id: str) -> None:
        """供 VersionManager.on_snapshot 回调（可能在 watcher 子线程被调用）。"""
        self.snapshotted.emit(path, version_id)

    def emit_content_changed(self, path: str) -> None:
        """把 watcher 线程里的 Word/PDF 保存事件投递到 UI 主线程。"""
        self.content_changed.emit(path)

    def emit_runtime_error(self, message: str) -> None:
        self.runtime_error.emit(str(message))

    def emit_feature_state(self, key: str, enabled: bool) -> None:
        self.feature_state.emit(str(key), bool(enabled))

    def emit_names_changed(self, paths) -> None:
        self.names_changed.emit(list(paths))

    def emit_names_deleted(self, paths) -> None:
        self.names_deleted.emit(list(paths))

    def emit_inventory_dir_changed(self, directory: str) -> None:
        """watcher 线程里的「非内容扩展名文件有变动」→ 主线程的目录级盘点对账队列。"""
        self.inventory_dir_changed.emit(str(directory))
