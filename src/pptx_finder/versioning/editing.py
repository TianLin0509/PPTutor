"""「这份稿子是不是用户正在改」——历史版本只为真正编辑过的稿子而留。

旧做法给硬盘上每一份出现过的 PPT 都整份留底。真实库里 3,658 份有留底的稿子，3,639 份
（99.5%）只有孤零零一版：它们是聊天软件收到的附件，从没被改过。20 GB、33 万个小文件
就这么攒出来，而真正需要历史版本的只有 19 份。

判据用 Office / WPS 自己的占用标记：打开 ``方案.pptx`` 时同目录会出现 ``~$方案.pptx``，
关闭时删除。看到它就先把打开前的样子复制一份备着：
  * 期间保存过 → 这份「打开时的样子」成为第一版，改坏了能回到动手之前；
  * 只看没改   → 关闭后直接丢掉，不留任何东西。
"""
from __future__ import annotations

import logging
import os
import threading
import time
from collections.abc import Callable
from dataclasses import dataclass, field
from pathlib import Path

from ..config import ext_path

log = logging.getLogger(__name__)

LOCK_PREFIX = "~$"
#: 占用标记消失后仍把这份稿子当「正在编辑」多久。保存事件有防抖和重试，「保存并关闭」
#: 时标记往往先没了；同时给 PowerPoint 自动保存的收尾写入留余量。
GRACE_SEC = 120.0
SWEEP_SEC = 300.0
#: 打开前的副本最多备多大的稿子；更大的只从第一次保存开始留。
MAX_BASELINE_BYTES = 300 * 1024 * 1024
_BASELINE_WAIT_SEC = 15.0
_MAX_TRACKED = 200


def lock_path(path: str) -> str:
    folder, name = os.path.split(os.path.abspath(path))
    return os.path.join(folder, LOCK_PREFIX + name)


def document_of_lock(path: str) -> str:
    """占用标记对应的稿子路径；不是 PPTX 的占用标记返回空串。"""
    folder, name = os.path.split(path)
    if not name.startswith(LOCK_PREFIX) or not name.lower().endswith(".pptx"):
        return ""
    return os.path.join(folder, name[len(LOCK_PREFIX):])


def is_open_for_editing(path: str) -> bool:
    try:
        return os.path.exists(ext_path(lock_path(path)))
    except OSError:
        return False


@dataclass
class Baseline:
    """打开时的样子：一份临时副本，加上它自己的修改时间。"""

    copy: str
    mtime: float
    size: int


@dataclass
class _Session:
    path: str
    seen_at: float
    lock_id: tuple = ()          # 占用标记的身份：关掉再打开会换一个新的
    released_at: float = 0.0
    baseline: Baseline | None = None
    ready: threading.Event = field(default_factory=threading.Event)   # 原样已经备好（或备不了）


def _lock_identity(path: str) -> tuple:
    try:
        info = os.stat(ext_path(lock_path(path)))
    except OSError:
        return ()
    return (info.st_ctime_ns, info.st_ino)


class EditSessions:
    """记住哪些稿子正开着，并保管「打开时的样子」。线程安全；不常驻线程。"""

    def __init__(self, workdir: Callable[[], Path], *, copier: Callable[[str, str], None],
                 clock: Callable[[], float] = time.monotonic) -> None:
        self._workdir = workdir
        self._copier = copier
        self._clock = clock
        self._lock = threading.Lock()
        self._sessions: dict[str, _Session] = {}
        self._timer: threading.Timer | None = None
        self._stopped = False

    @staticmethod
    def _key(path: str) -> str:
        return os.path.normcase(os.path.abspath(path))

    def opened(self, path: str, *, want_baseline: Callable[[], bool]) -> bool:
        """占用标记出现。返回 True 表示这是一次新的打开（而不是同一次打开的重复事件）。"""
        key = self._key(path)
        identity = _lock_identity(path)
        stale = None
        with self._lock:
            if self._stopped:
                return False
            session = self._sessions.get(key)
            if session is not None:
                session.released_at = 0.0
                if not identity or identity == session.lock_id:
                    return False
                stale = session.baseline   # 关掉又打开：上一次没保存过，那份原样作废
            elif len(self._sessions) >= _MAX_TRACKED:
                return False
            session = self._sessions[key] = _Session(os.path.abspath(path), self._clock(), identity)
            self._arm_locked()
        self.discard(stale)
        baseline = None
        try:
            baseline = self._copy_baseline(path) if want_baseline() else None
            if baseline is not None:
                with self._lock:
                    if session in self._sessions.values():
                        session.baseline = baseline
                        baseline = None
        finally:
            session.ready.set()
        if baseline is not None:
            self._discard(baseline)
        return True

    def is_editing(self, path: str) -> bool:
        key = self._key(path)
        with self._lock:
            if key in self._sessions:
                return True
        if not is_open_for_editing(path):
            return False
        # 程序启动前就开着、当时没登记上的（比如 WPS）：现在记下来，最后那次
        # 「保存并关闭」时占用标记先没了，也还认得它
        session = _Session(os.path.abspath(path), self._clock(), _lock_identity(path))
        session.ready.set()
        with self._lock:
            if not self._stopped and len(self._sessions) < _MAX_TRACKED:
                self._sessions.setdefault(key, session)
                self._arm_locked()
        return True

    def take_baseline(self, path: str) -> Baseline | None:
        """第一次保存时取走；调用方用完负责 discard。"""
        with self._lock:
            session = self._sessions.get(self._key(path))
        if session is None:
            return None
        session.ready.wait(_BASELINE_WAIT_SEC)   # 大稿子刚打开就保存：等原样备完
        with self._lock:
            baseline, session.baseline = session.baseline, None
            return baseline

    def moved(self, src: str, dest: str) -> None:
        """开着的稿子被改名 / 搬走：原样和「正在编辑」跟着走。"""
        with self._lock:
            session = self._sessions.pop(self._key(src), None)
            if session is None:
                return
            session.path = os.path.abspath(dest)
            replaced = self._sessions.get(self._key(dest))
            self._sessions[self._key(dest)] = session
            stale = replaced.baseline if replaced is not None else None
        self.discard(stale)

    def discard(self, baseline: Baseline | None) -> None:
        if baseline is not None:
            self._discard(baseline)

    def sweep(self) -> int:
        """收掉已经关闭的稿子，返回仍在跟踪的数量。"""
        now = self._clock()
        gone: list[Baseline] = []
        with self._lock:
            for key, session in list(self._sessions.items()):
                if is_open_for_editing(session.path):
                    session.released_at = 0.0
                    continue
                if not session.released_at:
                    session.released_at = now
                if now - session.released_at < GRACE_SEC:
                    continue
                del self._sessions[key]
                if session.baseline is not None:
                    gone.append(session.baseline)
            left = len(self._sessions)
        for baseline in gone:
            self._discard(baseline)
        return left

    def stop(self) -> None:
        with self._lock:
            self._stopped = True
            if self._timer is not None:
                self._timer.cancel()
                self._timer = None
            baselines = [s.baseline for s in self._sessions.values() if s.baseline is not None]
            self._sessions.clear()
        for baseline in baselines:
            self._discard(baseline)

    def resume(self) -> None:
        with self._lock:
            self._stopped = False

    # ---- 内部 ----
    def _arm_locked(self) -> None:
        if self._timer is not None or self._stopped:
            return
        timer = threading.Timer(SWEEP_SEC, self._on_timer)
        timer.daemon = True
        self._timer = timer
        timer.start()

    def _on_timer(self) -> None:
        # 只有稿子开着时才有这个定时器；全关了就不再续，闲置时零唤醒
        with self._lock:
            self._timer = None
        try:
            left = self.sweep()
        except Exception:  # noqa: BLE001 清理失败下次再来，不能影响留版
            log.debug("edit session sweep failed", exc_info=True)
            left = 1
        if left:
            with self._lock:
                self._arm_locked()

    def _copy_baseline(self, path: str) -> Baseline | None:
        # 刚打开的那一刻文件常被短暂占用，多试两次；备不到就只能从第一次保存开始留
        for pause in (0.4, 1.0, 0.0):
            baseline = self._try_copy_baseline(path)
            if baseline is not None or not pause:
                return baseline
            time.sleep(pause)
        return None

    def _try_copy_baseline(self, path: str) -> Baseline | None:
        try:
            before = os.stat(ext_path(path))
            if before.st_size <= 0 or before.st_size > MAX_BASELINE_BYTES:
                return None
            folder = self._workdir()
            folder.mkdir(parents=True, exist_ok=True)
            # 沿用留底暂存的前缀：异常退出留下的副本由启动清扫统一收走
            copy = str(folder / f".pptdoctor-snapshot-open-{time.time_ns():x}.pptx")
            self._copier(ext_path(path), ext_path(copy))
            after = os.stat(ext_path(path))
            if (before.st_size, before.st_mtime_ns) != (after.st_size, after.st_mtime_ns):
                self._remove(copy)
                return None
            return Baseline(copy, before.st_mtime, before.st_size)
        except OSError:
            log.debug("baseline copy skipped: %s", path, exc_info=True)
            return None

    def _discard(self, baseline: Baseline) -> None:
        self._remove(baseline.copy)

    @staticmethod
    def _remove(path: str) -> None:
        try:
            os.unlink(ext_path(path))
        except FileNotFoundError:
            pass
        except OSError:
            log.debug("baseline copy not removed yet: %s", path, exc_info=True)


# ---------- 保留哪些版本 ----------

DAY = 86400.0
#: (版本年龄上限, 每多长时间留一版)。越近越密，越久越疏；最新一版和第一版永远留。
KEEP_STEPS = ((3600.0, 0.0), (DAY, 600.0), (7 * DAY, 3600.0), (60 * DAY, DAY), (float("inf"), 7 * DAY))


def thin(versions: list[tuple[str, float]], *, now: float, limit: int = 0) -> set[str]:
    """给一份稿子选出该留的版本。``versions`` 为 (id, 时间) 新→旧。

    一小时内的每次保存都在；一天内每十分钟一版；一周内每小时一版；两个月内每天一版；更早
    每周一版。同一时段里留最后保存的那版。``limit`` 是总数上限（0 = 不限），超出时先舍离
    下一版最近的——开着自动保存的稿子一小时能存上百次，不能因此把上周的历史挤掉。
    """
    if not versions:
        return set()
    keep: list[str] = []
    last_slot: tuple[int, int] | None = None
    for index, (vid, ts) in enumerate(versions):
        age = max(0.0, now - ts)
        step_index = next(i for i, (edge, _step) in enumerate(KEEP_STEPS) if age < edge)
        step = KEEP_STEPS[step_index][1]
        slot = (step_index, int(ts // step)) if step else None
        if index == 0 or slot is None or slot != last_slot:
            keep.append(vid)
        last_slot = slot
    first = versions[-1][0]
    if first not in keep:
        keep.append(first)
    if limit > 0 and len(keep) > limit:
        when = dict(versions)
        while len(keep) > max(2, limit):
            closest = min(range(1, len(keep) - 1), key=lambda i: when[keep[i - 1]] - when[keep[i]])
            del keep[closest]
        if limit == 1:
            keep = keep[:1]
    return set(keep)
