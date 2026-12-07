"""实时单文件索引——后台串行线程。

根治 UI 冻结：watcher 捕获保存后，**绝不**在主线程 parse PPT / 写库（会抢后台
IndexWorker 的 SQLite 写锁，busy_timeout 最长 8s，主线程一卡就「未响应」）。
主线程只 `submit(path)` 入队即返回；本线程用自有连接串行 `index_single`，
完成后经 `indexed` 信号把刷新动作切回主线程。
"""
from __future__ import annotations

import logging
import os
import queue
import sqlite3
import threading

from PySide6.QtCore import QThread, Signal

from .. import db, indexer
from ..thread_diag import set_current_thread_name

log = logging.getLogger(__name__)

_STOP = object()  # 毒丸：唤醒阻塞中的 queue.get 并退出


def fold_capped_overflow_root(roots_map: dict[str, str], parent: str) -> None:
    """将超出父目录槽位的溢出路径按盘符前两级目录前缀折叠为公共祖先根（上限 64 项，O(1) 内存）。"""
    if not parent:
        return
    if parent == "*":
        roots_map["__saturated__"] = "*"
        return
    norm_parent = os.path.abspath(parent)
    drive, tail = os.path.splitdrive(norm_parent)
    parts = [p for p in tail.replace("/", "\\").split("\\") if p]
    if drive:
        bucket_parts = parts[:2]
        bkey = os.path.normcase(
            drive + ("\\" + "\\".join(bucket_parts) if bucket_parts else "\\")
        )
    else:
        bkey = "__rel__"
    existing = roots_map.get(bkey)
    if existing is not None:
        try:
            roots_map[bkey] = os.path.commonpath([existing, norm_parent])
        except ValueError:
            pass
        return
    if len(roots_map) < 64:
        roots_map[bkey] = norm_parent
        return
    # 超过 64 个不同前缀桶时：优先合并入同盘已有桶；若当前是全新盘符（尚无同盘桶），
    # 按鸽巢原理先将占比 >=2 桶的既有盘符合并腾出 1 个槽位，绝不丢弃新盘符目录。
    dprefix = os.path.normcase(drive) if drive else "__rel__"
    for k, val in list(roots_map.items()):
        if k == dprefix or k.startswith(dprefix + "\\"):
            try:
                roots_map[k] = os.path.commonpath([val, norm_parent])
                return
            except ValueError:
                continue
    by_drive: dict[str, list[str]] = {}
    for k in roots_map:
        if k == "__saturated__":
            continue
        kd = os.path.normcase(os.path.splitdrive(roots_map[k])[0]) or "__rel__"
        by_drive.setdefault(kd, []).append(k)
    victim_keys = max(by_drive.values(), key=len, default=[])
    if len(victim_keys) >= 2:
        k1, k2 = victim_keys[0], victim_keys[1]
        v1 = roots_map.pop(k1)
        v2 = roots_map.pop(k2)
        vd = os.path.normcase(os.path.splitdrive(v1)[0]) or "__rel__"
        try:
            merged_v = os.path.commonpath([v1, v2])
        except ValueError:
            merged_v = v1
        merged_key = vd + "\\" if vd != "__rel__" else "__rel__"
        if merged_key in roots_map:
            try:
                roots_map[merged_key] = os.path.commonpath([roots_map[merged_key], merged_v])
            except ValueError:
                pass
        else:
            roots_map[merged_key] = merged_v
        roots_map[bkey] = norm_parent
    else:
        # 极端情况：64 个完全不同 UNC 共享根各占 1 桶，标记饱和交由补扫收拢
        roots_map["__saturated__"] = "*"


class LiveIndexer(QThread):
    indexed = Signal(str)  # 某文件已并入索引（path），主线程据此刷新状态/结果
    _CONNECT_RETRY_SEC = 1.0

    def __init__(
        self,
        db_path: str,
        parent=None,
        *,
        allowed_exts_provider=None,
        compute_content_hash_provider=None,
        explicit_output_roots_provider=None,
        index_all_files_provider=None,
        max_pending: int = 4096,
        on_overflow=None,
        on_overflow_drained=None,
        max_overflow_dirs: int = 512,
    ) -> None:
        super().__init__(parent)
        self._db_path = db_path
        self._allowed_exts_provider = allowed_exts_provider
        self._compute_content_hash_provider = compute_content_hash_provider
        self._explicit_output_roots_provider = explicit_output_roots_provider
        self._index_all_files_provider = index_all_files_provider
        self._q: queue.Queue = queue.Queue()
        self._stop = threading.Event()
        self._queued: set[str] = set()
        self._in_flight: str | None = None
        self._lock = threading.Lock()
        # 积压上限：批量解压几十万文件、慢解析或库锁时，待解析路径不能在内存里无限堆。
        # 超出的不再入队，同一波积压只回调一次 on_overflow，并记下有界的父目录集合；
        # 消费线程把积压消化到一半以下时重置门闩并触发 on_overflow_drained，分波补齐。
        self._max_pending = max(1, int(max_pending))
        self._on_overflow = on_overflow
        self._on_overflow_drained = on_overflow_drained
        self._max_overflow_dirs = max(1, int(max_overflow_dirs))
        self._overflow_dirs: dict[str, str] = {}
        self._overflow_capped_roots: dict[str, str] = {}
        self._overflow_dirs_capped = False
        self._overflow_latched = False
        self._overflow_dropped = 0
        self._drain_armed = False
        self._busy_retries: dict[str, int] = {}

    def submit(self, path: str) -> None:
        """主线程调用：仅入队，立即返回（不阻塞 UI）。"""
        if self._stop.is_set():
            return
        fire = False
        accepted = False
        with self._lock:
            if path in self._queued:
                return
            if len(self._queued) + (1 if self._in_flight is not None else 0) >= self._max_pending:
                self._overflow_dropped += 1
                parent = os.path.dirname(path)
                if parent:
                    key = os.path.normcase(parent)
                    if key not in self._overflow_dirs:
                        if len(self._overflow_dirs) < self._max_overflow_dirs:
                            self._overflow_dirs[key] = parent
                        else:
                            self._overflow_dirs_capped = True
                            fold_capped_overflow_root(self._overflow_capped_roots, parent)
                if not self._overflow_latched:
                    self._overflow_latched = True
                    fire = True
            else:
                self._queued.add(path)
                accepted = True
        if fire:
            callback = self._on_overflow
            if callback is not None:
                try:
                    callback()   # 锁外回调；调用方负责切回主线程
                except Exception:  # noqa: BLE001 回调失败不影响入队路径
                    log.warning("live index overflow callback failed", exc_info=True)
            return
        if accepted:
            self._q.put(path)

    def pending_count(self) -> int:
        with self._lock:
            return len(self._queued) + (1 if self._in_flight is not None else 0)

    def take_overflow_dirs(self) -> tuple[tuple[str, ...], bool]:
        with self._lock:
            dirs = tuple(self._overflow_dirs.values())
            capped = self._overflow_dirs_capped
            self._overflow_dirs.clear()
            self._overflow_dirs_capped = False
            return dirs, capped

    def take_overflow_capped_roots(self) -> tuple[str, ...]:
        with self._lock:
            roots = tuple(self._overflow_capped_roots.values())
            self._overflow_capped_roots.clear()
            return roots

    def seed_overflow_dirs(self, dirs: tuple[str, ...] | list[str]) -> None:
        if not dirs or self._stop.is_set():
            return
        fire_now = False
        with self._lock:
            for parent in dirs:
                if not parent:
                    continue
                key = os.path.normcase(parent)
                if key not in self._overflow_dirs:
                    if len(self._overflow_dirs) < self._max_overflow_dirs:
                        self._overflow_dirs[key] = parent
                    else:
                        self._overflow_dirs_capped = True
                        fold_capped_overflow_root(self._overflow_capped_roots, parent)
            if not self._queued and self._in_flight is None and (
                self._overflow_dirs or self._overflow_dirs_capped or self._overflow_capped_roots
            ):
                fire_now = True
        if fire_now and self._on_overflow_drained is not None:
            try:
                self._on_overflow_drained()
            except Exception:  # noqa: BLE001
                log.warning("live index seed-overflow wakeup failed", exc_info=True)

    def arm_drain_callback(self) -> None:
        if self._stop.is_set():
            return
        fire_now = False
        with self._lock:
            if not self._queued and self._in_flight is None:
                self._drain_armed = False
                fire_now = True
            else:
                self._drain_armed = True
        if fire_now and self._on_overflow_drained is not None:
            try:
                self._on_overflow_drained()
            except Exception:  # noqa: BLE001
                log.warning("live index arm-drain wakeup failed", exc_info=True)

    def overflow_stats(self) -> dict:
        with self._lock:
            return {
                "pending": len(self._queued) + (1 if self._in_flight is not None else 0),
                "max_pending": self._max_pending,
                "latched": self._overflow_latched,
                "armed": self._drain_armed,
                "dropped": self._overflow_dropped,
                "overflow_dirs": len(self._overflow_dirs),
                "overflow_dirs_capped": self._overflow_dirs_capped,
            }

    def stop(self) -> None:
        self._stop.set()
        self._q.put(_STOP)

    def run(self) -> None:
        set_current_thread_name("PptDoctor-LiveIndexer")
        indexer.set_propagate_sqlite_busy(True)
        conn = None
        connect_attempts = 0
        while not self._stop.is_set():
            try:
                conn = db.connect(self._db_path)  # 自有连接，绝不与主线程共用
                if hasattr(conn, "execute"):
                    conn.execute("PRAGMA busy_timeout = 1500")
                break
            except Exception:  # noqa: BLE001 transient lock/path failure is recoverable
                connect_attempts += 1
                if connect_attempts == 1 or connect_attempts % 30 == 0:
                    log.warning(
                        "live index database connect failed; retrying (attempt %d)",
                        connect_attempts,
                        exc_info=True,
                    )
                if self._stop.wait(self._CONNECT_RETRY_SEC):
                    return
        if conn is None:
            return
        try:
            half_water = max(1, self._max_pending // 2)
            while not self._stop.is_set():
                item = self._q.get()
                if item is _STOP or self._stop.is_set():
                    break
                with self._lock:
                    self._queued.discard(item)
                    self._in_flight = item
                try:
                    kwargs = {}
                    if self._allowed_exts_provider is not None:
                        kwargs["supported_exts"] = tuple(self._allowed_exts_provider())
                    if self._compute_content_hash_provider is not None:
                        kwargs["compute_content_hash"] = bool(
                            self._compute_content_hash_provider()
                        )
                    if self._explicit_output_roots_provider is not None:
                        kwargs["explicit_output_roots"] = tuple(
                            self._explicit_output_roots_provider()
                        )
                    if self._index_all_files_provider is not None:
                        kwargs["index_all_files"] = bool(
                            self._index_all_files_provider()
                        )
                    if indexer.index_single(conn, item, **kwargs):
                        self.indexed.emit(item)
                    self._busy_retries.pop(item, None)
                except sqlite3.OperationalError as exc:
                    if ("locked" in str(exc).lower() or "busy" in str(exc).lower()) and not self._stop.is_set():
                        attempt = self._busy_retries.get(item, 0) + 1
                        if attempt <= 4:
                            self._busy_retries[item] = attempt
                            if self._stop.wait(min(0.8, 0.1 * (2 ** (attempt - 1)))):
                                with self._lock:
                                    self._in_flight = None
                                break
                            requeued = False
                            with self._lock:
                                self._in_flight = None
                                if item not in self._queued and len(self._queued) < self._max_pending + 16:
                                    self._queued.add(item)
                                    requeued = True
                            if requeued:
                                self._q.put(item)
                                continue
                        # 重试耗尽或队列拥塞：转入溢出目录与缺失核查，待锁释放后由对账兜底收拢
                        self._busy_retries.pop(item, None)
                        parent = os.path.dirname(item)
                        with self._lock:
                            if parent:
                                key = os.path.normcase(parent)
                                if key not in self._overflow_dirs:
                                    if len(self._overflow_dirs) < self._max_overflow_dirs:
                                        self._overflow_dirs[key] = parent
                                    else:
                                        self._overflow_dirs_capped = True
                                        fold_capped_overflow_root(self._overflow_capped_roots, parent)
                            self._drain_armed = True
                    else:
                        self._busy_retries.pop(item, None)
                        log.warning("live index failed %s", item, exc_info=True)
                except Exception:  # noqa: BLE001 单文件失败不杀线程
                    self._busy_retries.pop(item, None)
                    log.warning("live index failed %s", item, exc_info=True)
                fire_drained = False
                with self._lock:
                    self._in_flight = None
                    if self._overflow_latched and len(self._queued) <= half_water:
                        self._overflow_latched = False
                        self._drain_armed = False
                        fire_drained = True
                    elif self._drain_armed and len(self._queued) <= half_water:
                        self._drain_armed = False
                        fire_drained = True
                    elif not self._queued and (
                        self._overflow_dirs
                        or self._overflow_dirs_capped
                        or self._overflow_capped_roots
                        or self._drain_armed
                    ):
                        self._drain_armed = False
                        fire_drained = True
                if fire_drained and self._on_overflow_drained is not None:
                    try:
                        self._on_overflow_drained()
                    except Exception:  # noqa: BLE001
                        log.warning("live index overflow-drained callback failed", exc_info=True)
        finally:
            with self._lock:
                self._in_flight = None
            indexer.set_propagate_sqlite_busy(False)
            conn.close()
