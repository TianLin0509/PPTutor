"""Background search worker.

The SQLite/FTS query can be fast most of the time, but it is still unbounded
from the UI thread's perspective. This worker keeps only the latest pending
query and lets the main window ignore stale completions by request id.
"""
from __future__ import annotations

import inspect
import io
import logging
import mmap
import os
import threading
import time
from pathlib import Path

from PySide6.QtCore import QThread, Signal

from .. import db, hot_names, namestore, search as search_mod, search_spread

log = logging.getLogger(__name__)


def _accepts_kwarg(func, name: str) -> bool:
    """对方收不收这个关键字参数。

    这个文件已有一条明确约定：默认调用形状要与测试假函数和旧集成兼容，新参数
    只在确实收得下时才传。cancel 属于「让联想能被打断」的优化，传不进去顶多是
    不能提前取消，绝不该把整条搜索变成 TypeError（真发生过：8 个用例的假函数
    签名是 fake_search(conn, query, exts=None)，一传就全红）。
    """
    try:
        params = inspect.signature(func).parameters
    except (TypeError, ValueError):
        return False
    return name in params or any(
        p.kind is inspect.Parameter.VAR_KEYWORD for p in params.values())


class _MemoryNameStore(namestore.NameStore):
    """把一份完整的索引字节放进匿名内存映射里，当成普通 NameStore 用。

    格式、归一化、path_keys 去重全部复用 NameStore 本身的代码，所以与落盘热层
    逐条同口径；只是不碰磁盘、不碰任何指针文件。
    """

    def __init__(self, data: bytes) -> None:
        self._memory_data = data
        super().__init__(Path("<memory-hot>"))

    def _open(self) -> None:
        data = self._memory_data
        try:
            self._fh = None
            mm = mmap.mmap(-1, max(1, len(data)))
            mm.write(data)
            mm.seek(0)
            self._mm = mm
        except (OSError, ValueError) as exc:
            self.close()
            raise namestore.NameStoreError(f"内存热层建不起来: {exc}") from exc
        self._memory_data = b""          # 字节已拷进映射，原件不再留一份
        try:
            self._parse_header()
        except Exception:
            self.close()
            raise


def _hot_entries(paths, *, cancel=None) -> list[tuple[str, int, int, bool]] | None:
    """与 hot_names.refresh_hot_layer 同口径地取 (路径, 大小, 时间, 是否目录)。"""
    entries = []
    for i, path in enumerate(paths):
        if cancel is not None and i % 32 == 0 and cancel():
            return None
        try:
            entry = hot_names.stat_entry(path)
        except hot_names.StatUnavailable:
            entry = (path, 0, 0.0, False)
        if entry is not None:
            p, size, mtime, is_dir = entry
            entries.append((p, size, int(mtime), is_dir))
    return entries


def _serialize_builder(builder) -> bytes:
    """将纯内存 NameStoreBuilder 序列化为完整索引字节；结构不兼容时抛 AttributeError。"""
    return builder.to_bytes()


def build_memory_hot_store(paths, *, cancel=None):
    """把还没落盘的热层路径建成一份纯内存 NameStore（零临时文件，磁盘只读也可用）。"""
    entries = _hot_entries(paths, cancel=cancel)
    if not entries:
        return None
    builder = namestore.NameStoreBuilder(in_memory=True)
    try:
        for i, (p, size, mtime, is_dir) in enumerate(entries):
            if cancel is not None and i % 256 == 0 and cancel():
                return None
            if is_dir:
                builder.add_dir(p, mtime)
            else:
                builder.add(p, size, mtime)
        try:
            data = _serialize_builder(builder)
        except AttributeError:
            import tempfile
            with tempfile.TemporaryDirectory(prefix="pptd-memhot-") as tmp:
                dest = builder.write(Path(tmp) / "hot.idx")
                data = Path(dest).read_bytes()
        return _MemoryNameStore(data)
    finally:
        builder.close()


class SearchWorker(QThread):
    searched = Signal(int, str, object, float, object)
    _SLOW_DIAG_MS = 1000.0
    _DIAG_SAMPLE_LIMIT = 64
    _READ_BUSY_TIMEOUT_MS = 400
    _NAME_STORE_IDLE_SEC = 600.0

    def __init__(self, db_path: str | None = None, parent=None, conn=None) -> None:
        super().__init__(parent)
        self._db_path = db_path
        self._conn_injected = conn
        self._cv = threading.Condition()
        self._pending: tuple[
            int, str, str, tuple[str, ...] | None, bool, bool,
            tuple[str, ...] | None, bool, bool,
        ] | None = None
        self._stop = False
        self._active_conn = None
        self._cancel_active = False
        self._name_store_obj = None
        self._name_stamp = None
        self._last_names_use = 0.0
        self._names_invalidated = False
        # 内存热层：主线程交来的「已记账、还没落盘」的路径（不可变元组，整引用替换，
        # 搜索线程无锁读取）。托盘待机时热层落盘被放宽到几分钟一次，这一层保证
        # 唤起窗口后刚建的文件照样立刻搜得到，结果与落盘后逐条一致。
        self._hot_overlay_paths: tuple[str, ...] = ()
        self._mem_store = None
        self._mem_store_key: tuple[str, ...] | None = None
        # 托盘闲置瘦身：下一次空闲时关掉只读连接（页缓存随之归还），下次搜索再懒开
        self._release_conn_requested = False
        # 唤起预热：窗口从托盘回来时提前打开名称索引，免得首次搜全部文件时冷建
        self._warmup_names = False
        self._warmup_count = 0
        self._diag_lock = threading.Lock()
        self._diag = {
            "total": 0,
            "slow": 0,
            "interrupted": 0,
            "last_query_chars": 0,
            "last_elapsed_ms": 0.0,
            "last_error": None,
            "active_query_chars": 0,
            "active_started": 0.0,
            "pending_query_chars": 0,
            "samples": [],
        }

    def request(self, req_id: int, query: str, mode_key: str,
                exts: tuple[str, ...] | None = None,
                case_sensitive: bool = False,
                group_similar: bool = True,
                sort_keys: tuple[str, ...] | None = None,
                descending: bool = False,
                exact_match: bool = False) -> None:
        with self._cv:
            self._pending = (
                req_id,
                query,
                mode_key,
                exts,
                bool(case_sensitive),
                bool(group_similar),
                tuple(sort_keys) if sort_keys else None,
                bool(descending),
                bool(exact_match),
            )
            self._cancel_active = False
            with self._diag_lock:
                self._diag["pending_query_chars"] = len(query)
            self._interrupt_active_locked()
            self._cv.notify()

    def cancel(self) -> None:
        with self._cv:
            self._pending = None
            self._cancel_active = True
            with self._diag_lock:
                self._diag["pending_query_chars"] = 0
            self._interrupt_active_locked()
            self._cv.notify()

    def stop(self) -> None:
        with self._cv:
            self._stop = True
            with self._diag_lock:
                self._diag["pending_query_chars"] = 0
            self._interrupt_active_locked()
            self._cv.notify()

    def invalidate_name_store(self) -> None:
        """Retire mappings on their owning thread after any active query ends."""
        with self._cv:
            self._names_invalidated = True
            self._cv.notify()

    def set_hot_overlay(self, paths, *, invalidate_disk: bool = False) -> None:
        """主线程调用：原子换上一份「已记账未落盘」的热层快照，可同步标记磁盘层失效。"""
        with self._cv:
            self._hot_overlay_paths = tuple(paths or ())
            if invalidate_disk:
                self.invalidate_name_store()

    def hot_overlay_size(self) -> int:
        with self._cv:
            return len(self._hot_overlay_paths)

    def release_idle_resources(self) -> None:
        """托盘闲置瘦身：在搜索线程空闲时放掉名称索引映射与只读连接。"""
        with self._cv:
            self._warmup_names = False
            self._release_conn_requested = True
            self._cv.notify()

    def warmup_name_store(self) -> None:
        """非阻塞：通知搜索线程在空闲时预热名称索引（有查询在排队就跳过）。"""
        with self._cv:
            self._warmup_names = True
            self._cv.notify()

    def _warm_name_store(self) -> None:
        """在搜索线程里执行：打开名称索引，并为非 MAIN 的增量层协作式预建路径键表。"""
        try:
            if self._name_cancelled():
                return
            stores = list(self._name_store() or ())
            # 全量层（MAIN）上千万条，不预建键表；只预热排在它后面的增量层
            skip = 1 if (stores and namestore.current_data_path(namestore.MAIN) is not None) else 0
            for store in stores[skip:]:
                if self._name_cancelled():
                    return   # 用户已经开搜或正在退出：立刻让路
                warm = getattr(store, "warm_path_keys", None)
                if callable(warm):
                    if not warm(cancel=self._name_cancelled):
                        return
                else:
                    keys = getattr(store, "path_keys", None)
                    if callable(keys):
                        keys()
            if stores:
                self._warmup_count += 1
        except Exception:  # noqa: BLE001 预热是加速路径，失败等真实搜索时再开
            log.debug("name store warmup failed", exc_info=True)

    def _interrupt_active_locked(self) -> None:
        conn = self._active_conn
        if conn is None:
            return
        try:
            conn.interrupt()
        except Exception:  # noqa: BLE001 中断是加速路径，失败不应影响后续请求入队
            log.debug("failed to interrupt active search connection", exc_info=True)

    def _name_store(self):
        """按需打开平铺文件名索引，并在建库重写它之后自动换新。

        建库每轮写一个新名字的数据文件、再拨指针（Windows 不让替换正在被 mmap 的
        文件）。所以「该不该换新」看的是指针指向哪个文件——比 stat 内容更直接，
        也天然免疫「同名文件被就地改写」这种在 Windows 上根本不会发生的情况。
        """
        self._last_names_use = time.monotonic()
        stamp = tuple(namestore.current_data_path(k) for k in namestore.KINDS)
        if self._name_stamp == stamp:
            return self._name_store_obj
        # 新一批文件通常只改 HOT。复用未换代的映射和路径去重表，仍按 MAIN、OVERLAY、HOT 排序。
        self._retire_old_layers(stamp)
        existing = {store.path: store for store in self._name_store_obj or ()}
        stores = []
        for path in stamp:
            if path is None:
                continue
            try:
                stores.append(existing[path] if path in existing else namestore.NameStore(path))
            except namestore.NameStoreError as exc:
                log.info("name layer unavailable: %s", exc)
        self._name_store_obj = stores or None
        # 打开期间指针可能刚切换，不能把短暂失败缓存成永久缺层。
        self._name_stamp = stamp if len(stores) == sum(p is not None for p in stamp) else None
        return self._name_store_obj

    def _retire_old_layers(self, stamp) -> None:
        """只在搜索线程使用。即使没有新查询，也及时释放已被替换的文件。"""
        retained = []
        for store in self._name_store_obj or ():
            if store.path in stamp:
                retained.append(store)
            else:
                store.close()
        self._name_store_obj = retained or None
        self._name_stamp = None

    def _close_name_store(self) -> None:
        for store in (self._name_store_obj or ()):
            try:
                store.close()
            except Exception:  # noqa: BLE001
                pass
        self._name_store_obj = None
        self._name_stamp = None
        self._close_mem_store()

    def _close_mem_store(self) -> None:
        mem = self._mem_store
        self._mem_store = None
        self._mem_store_key = None
        if mem is not None:
            try:
                mem.close()
            except Exception:  # noqa: BLE001
                pass

    def _memory_hot_store(self, paths: tuple[str, ...] | None = None):
        """按当前快照取内存热层；快照没变就复用上次建好的。"""
        if paths is None:
            with self._cv:
                paths = self._hot_overlay_paths
        if not paths:
            if self._mem_store is not None:
                self._close_mem_store()
            return None
        if self._mem_store_key is paths:
            return self._mem_store
        self._close_mem_store()
        try:
            self._mem_store = build_memory_hot_store(paths, cancel=self._name_cancelled)
        except Exception:  # noqa: BLE001 内存热层是加速路径，坏了退回落盘层，不让搜索失败
            log.warning("memory hot layer build failed", exc_info=True)
            self._mem_store = None
        if self._mem_store is not None:
            self._mem_store_key = paths
        return self._mem_store

    def _name_cancelled(self) -> bool:
        with self._cv:
            return bool(self._stop or self._cancel_active or self._pending is not None)

    def _search_names(self, query: str, exts, case_sensitive: bool,
                      sort_keys=None, descending: bool = False,
                      exact_match: bool = False) -> list:
        with self._cv:
            self._names_invalidated = False
            hot_paths = self._hot_overlay_paths
        stores = list(self._name_store() or ())
        mem = self._memory_hot_store(hot_paths)
        if self._name_cancelled():
            return []
        if mem is not None:
            # 放在最后：同一路径以它为准（它记的是最新状态），与落盘热层的优先级一致
            stores.append(mem)
        if not stores:
            return []
        kwargs = {"exact_match": True} if exact_match else {}
        return search_mod.search_names(
            stores, query, exts=exts, case_sensitive=case_sensitive,
            sort_keys=sort_keys, descending=descending,
            cancel=self._name_cancelled, **kwargs,
        )

    @staticmethod
    def _apply_mode(results: list, mode_key: str) -> list:
        if mode_key in ("filename", "any_filename"):
            return [r for r in results if r.name_hit]
        if mode_key == "content":
            # 靠文件名 / 文件夹名凑齐的不算「内容命中」
            return [r for r in results if r.hits and not r.match_kind.startswith("cross_")
                    and getattr(r, "_text_only", True)]
        return results

    def diagnostics(self) -> dict:
        with self._diag_lock:
            d = dict(self._diag)
            samples = list(d.pop("samples", []))
        if d.get("active_started"):
            d["active_elapsed_ms"] = max(0.0, (time.perf_counter() - float(d["active_started"])) * 1000)
        else:
            d["active_elapsed_ms"] = 0.0
        d["sample_count"] = len(samples)
        if samples:
            ordered = sorted(samples)
            idx = max(0, min(len(ordered) - 1, int(len(ordered) * 0.95 + 0.999999) - 1))
            d["p95_elapsed_ms"] = ordered[idx]
            d["max_elapsed_ms"] = max(samples)
        else:
            d["p95_elapsed_ms"] = 0.0
            d["max_elapsed_ms"] = 0.0
        return d

    def diagnostic_lines(self) -> list[str]:
        d = self.diagnostics()
        lines = [
            f"search: total={d['total']} slow={d['slow']} interrupted={d['interrupted']}",
        ]
        if d.get("active_query_chars"):
            lines.append(
                f"search_active: {d['active_elapsed_ms']:.0f} ms · query_chars={d['active_query_chars']}")
        if d.get("pending_query_chars"):
            lines.append(f"search_pending: query_chars={d['pending_query_chars']}")
        if d["sample_count"]:
            lines.append(
                f"search_latency: samples={d['sample_count']} p95={d['p95_elapsed_ms']:.0f} ms max={d['max_elapsed_ms']:.0f} ms")
        if d["last_query_chars"]:
            tail = f" error={d['last_error']}" if d["last_error"] else ""
            lines.append(
                f"search_last: {d['last_elapsed_ms']:.0f} ms · query_chars={d['last_query_chars']}{tail}")
        return lines

    def _record_diagnostics(self, query: str, elapsed_ms: float, error: object) -> None:
        err_text = str(error or "")
        if query and err_text:
            err_text = err_text.replace(query, "[query]")
        interrupted = "interrupted" in err_text.lower()
        with self._diag_lock:
            self._diag["total"] += 1
            if elapsed_ms >= self._SLOW_DIAG_MS:
                self._diag["slow"] += 1
            if interrupted:
                self._diag["interrupted"] += 1
            self._diag["last_query_chars"] = len(query)
            self._diag["last_elapsed_ms"] = elapsed_ms
            self._diag["last_error"] = err_text or None
            self._diag["samples"].append(float(elapsed_ms))
            if len(self._diag["samples"]) > self._DIAG_SAMPLE_LIMIT:
                self._diag["samples"] = self._diag["samples"][-self._DIAG_SAMPLE_LIMIT:]

    def run(self) -> None:
        from ..thread_diag import set_current_thread_name
        set_current_thread_name("PptDoctor-SearchWorker")
        own_conn = None
        conn = self._conn_injected
        warm_now = False
        retire_now = False
        try:
            while True:
                if retire_now:
                    retire_now = False
                    if self._name_store_obj:
                        self._retire_old_layers(tuple(
                            namestore.current_data_path(k) for k in namestore.KINDS))
                    self._close_mem_store()
                if warm_now:
                    warm_now = False
                    self._warm_name_store()   # 不持锁：主线程的 request() 不会被挡
                with self._cv:
                    while self._pending is None and not self._stop:
                        if self._release_conn_requested:
                            # 托盘闲置瘦身：只读连接连同页缓存一起还掉，下次搜索再懒开
                            self._release_conn_requested = False
                            self._close_name_store()
                            namestore.release_directory_lookup()
                            search_spread.release_cache()
                            if own_conn is not None:
                                own_conn.close()
                                if conn is own_conn:
                                    conn = None
                                own_conn = None
                        # 文件持续变化也不应延长用户最后一次文件名查询的闲置期限。
                        timeout = None
                        if self._name_store_obj or self._mem_store:
                            timeout = self._NAME_STORE_IDLE_SEC - (time.monotonic() - self._last_names_use)
                            if timeout <= 0:
                                self._close_name_store()
                                timeout = None
                        if self._names_invalidated:
                            self._names_invalidated = False
                            retire_now = True
                            break
                        if self._warmup_names:
                            self._warmup_names = False
                            warm_now = True
                            break
                        if not self._cv.wait(timeout):
                            self._close_name_store()
                    if self._stop:
                        return
                    if retire_now:
                        continue
                    if warm_now:
                        if self._pending is None:
                            continue     # 出锁后到循环顶部预热
                        warm_now = False  # 查询已到：真实搜索会自己打开索引
                    (req_id, query, mode_key, exts, case_sensitive, group_similar,
                     sort_keys, descending, exact_match) = self._pending
                    self._pending = None
                    self._cancel_active = False
                    self._active_conn = conn  # 在同一把锁内提前置位，消除「取消落在赋值之前」的窗口
                    with self._diag_lock:
                        self._diag["pending_query_chars"] = 0
                        self._diag["active_query_chars"] = len(query)
                        self._diag["active_started"] = time.perf_counter()
                started = time.perf_counter()
                error = None
                results = []
                try:
                    if mode_key == "any_filename":
                        # 「全部文件」范围走平铺文件名索引，整段绕开 SQLite——那 180 万个
                        # 文件的名字根本不在库里了，连读连接都不必开（顺带不与建库抢锁）。
                        results = self._search_names(
                            query, exts, case_sensitive, sort_keys, descending,
                            exact_match)
                    else:
                        if conn is None:
                            if not self._db_path:
                                raise RuntimeError("missing db path")
                            # Connect lazily for the request. A transient startup
                            # lock/path failure must be reported to the UI, not kill
                            # this QThread and leave every later query on “searching”.
                            # Interactive search is read-only and must fail fast
                            # behind a rare schema/VACUUM lock. The normal writer
                            # connection waits up to eight seconds and also issues
                            # journal-mode PRAGMAs, which used to leave the UI on
                            # “searching” for ~7.4 seconds in the reproduced case.
                            own_conn = db.connect_readonly(
                                self._db_path,
                                busy_timeout_ms=self._READ_BUSY_TIMEOUT_MS,
                            )
                            conn = own_conn
                            with self._cv:
                                if self._stop or self._cancel_active or self._pending is not None:
                                    raise RuntimeError("interrupted")
                                self._active_conn = conn
                        search_kwargs = {"exts": exts}
                        # Keep the default call shape backward-compatible with test/fake
                        # search functions and older integrations; only opt in explicitly.
                        if case_sensitive:
                            search_kwargs["case_sensitive"] = True
                        if not group_similar:
                            search_kwargs["group_similar"] = False
                        if sort_keys:
                            search_kwargs["sort_keys"] = sort_keys
                        if descending:
                            search_kwargs["descending"] = True
                        if exact_match:
                            search_kwargs["exact_match"] = True
                        # 联想打分是纯 Python 循环，conn.interrupt() 管不到它。
                        # 不给取消钩子的话，用户连打字时每个中间态都要跑满。
                        if _accepts_kwarg(search_mod.search, "cancel"):
                            search_kwargs["cancel"] = self._name_cancelled
                        results = self._apply_mode(
                            search_mod.search(conn, query, **search_kwargs),
                            mode_key,
                        )
                except Exception as exc:  # noqa: BLE001
                    error = f"{type(exc).__name__}: {exc}"
                    if "interrupted" in str(exc).lower():
                        log.debug(
                            "search interrupted: req_id=%s query_chars=%s",
                            req_id, len(query))
                    else:
                        log.warning(
                            "search failed: req_id=%s query_chars=%s error_type=%s",
                            req_id, len(query), type(exc).__name__, exc_info=True)
                finally:
                    with self._cv:
                        if self._active_conn is conn:
                            self._active_conn = None
                        suppress_stale_interrupted = (
                            error is not None
                            and "interrupted" in str(error).lower()
                            and (self._pending is not None or self._stop or self._cancel_active)
                        )
                        suppress_stale_success = self._pending is not None
                        suppress_cancelled = self._cancel_active or self._stop
                        if suppress_cancelled:
                            self._cancel_active = False
                    with self._diag_lock:
                        self._diag["active_query_chars"] = 0
                        self._diag["active_started"] = 0.0
                elapsed_ms = (time.perf_counter() - started) * 1000
                self._record_diagnostics(query, elapsed_ms, error)
                if suppress_cancelled or suppress_stale_interrupted or suppress_stale_success:
                    continue
                self.searched.emit(req_id, query, results, elapsed_ms, error)
        finally:
            self._close_name_store()   # 释放 mmap，否则索引文件在 Windows 上删不掉
            if own_conn is not None:
                own_conn.close()
