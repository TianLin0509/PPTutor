"""保存失败不拖累搜索；退出要等文件操作收尾。"""
from types import SimpleNamespace
import threading

import pytest

from pptx_finder.ui.main_window import MainWindow


@pytest.fixture(autouse=True)
def isolated(monkeypatch, tmp_path):
    monkeypatch.setenv('PPTX_FINDER_DATA_DIR', str(tmp_path/'data'))


def test_capacity_failure_keeps_search_fresh_without_snapshot_retries():
    from pptx_finder.app import _FeatureRuntime
    from pptx_finder.versioning.vault import VaultCapacityError
    seen=[]
    calls=[]
    class Backend:
        def document_saved(self,path):
            calls.append(path)
            raise VaultCapacityError('容量已满')
    bridge=SimpleNamespace(emit_content_changed=seen.append)
    runtime=_FeatureRuntime(SimpleNamespace(),Backend(),bridge)
    runtime.version_enabled=True
    notices=[]
    runtime._report_runtime_error=notices.append
    runtime._on_ppt_saved('deck.pptx')
    runtime._on_ppt_saved('deck.pptx')
    assert calls==['deck.pptx','deck.pptx']
    assert seen==['deck.pptx','deck.pptx']
    assert notices==['容量已满']
    assert '容量' in runtime._version_error


def test_force_quit_defers_until_storage_transaction_finishes(qtbot,monkeypatch,tmp_path):
    from PySide6.QtWidgets import QApplication
    from pptx_finder import db
    from pptx_finder.ui.bg_task import BackgroundTask
    conn=db.connect(tmp_path/'index.db')
    window=MainWindow(conn=conn,do_index=False,roots=[])
    qtbot.addWidget(window)
    quit_called=[]
    monkeypatch.setattr(QApplication,'quit',lambda:quit_called.append(True))
    started,finish=threading.Event(),threading.Event()
    def transaction():
        started.set()
        assert finish.wait(5)
    task=BackgroundTask(transaction,'vault-capacity-update')
    window._bg_tasks.append(task)
    task.finished.connect(lambda:window._bg_tasks.remove(task))
    task.start()
    qtbot.waitUntil(started.is_set)
    try:
        window.force_quit()
        assert quit_called==[]
        assert not window._closing
        assert task.isRunning()
    finally:
        finish.set()
        qtbot.waitUntil(lambda:window._closing)
        qtbot.waitUntil(lambda:bool(quit_called))
        conn.close()


def test_tray_exit_action_uses_safe_quit_and_hides_tray_only_after_transaction(qtbot,monkeypatch,tmp_path):
    from PySide6.QtCore import QObject, Signal
    from PySide6.QtGui import QAction
    from PySide6.QtWidgets import QApplication
    from pptx_finder import db, app as app_mod
    from pptx_finder.ui.bg_task import BackgroundTask
    class App(QObject):
        aboutToQuit=Signal()
        def quit(self):
            quit_called.append(True)
            self.aboutToQuit.emit()
    app=App()
    conn=db.connect(tmp_path/'index.db')
    window=MainWindow(conn=conn,do_index=False,roots=[])
    qtbot.addWidget(window)
    quit_called=[]
    tray_hidden=[]
    tray=SimpleNamespace(hide=lambda:tray_hidden.append(True))
    action=QAction('退出',window)
    app_mod._connect_tray_quit(app,window,tray,action)
    monkeypatch.setattr(QApplication,'quit',app.quit)
    started,finish=threading.Event(),threading.Event()
    task=BackgroundTask(lambda:(started.set(),finish.wait(5)),'vault-capacity-update')
    window._bg_tasks.append(task)
    task.finished.connect(lambda:window._bg_tasks.remove(task))
    task.start()
    qtbot.waitUntil(started.is_set)
    try:
        action.trigger()
        assert quit_called==tray_hidden==[]
        assert not window._closing
    finally:
        finish.set()
        qtbot.waitUntil(lambda:window._closing)
        qtbot.waitUntil(lambda:bool(quit_called))
        conn.close()
    assert tray_hidden==[True]
