"""Version-management orchestration for PPT Doctor."""
from __future__ import annotations

import datetime
import json
import logging
import os
import re
import shutil
import sqlite3
import stat
import tempfile
import threading
import time
from contextlib import contextmanager
from pathlib import Path

from .. import actions, renderer, db as search_db
from ..config import (
    data_dir,
    ext_path,
    PPTX_EXT,
    get_version_keep_per_doc,
    get_version_vault_dir,
    get_vault_max_mb,
    set_version_vault_dir,
    set_vault_max_mb,
)
from ..path_policy import IndexPathPolicy, explicit_project_output_roots, is_project_output_path
from ..scanner import fixed_drives as default_roots
from . import capacity, store, vault
from .editing import EditSessions, is_open_for_editing, thin

SESSION_GAP_SEC = 30 * 60
KEEP_PER_DOC = 100
#: 整份保存的稿子（加密稿）每份最多留几版
WHOLE_FILE_KEEP = 10
BASELINE_NOTE = "打开时的样子"
PREVIEW_EDGE = 1600
PREVIEW_IDLE_SEC = 90.0
#: 记下「从哪一刻起只给编辑过的稿子留版」。更早的单版本稿子是旧版整盘留底攒下的
_EDITED_ONLY_SINCE = "edited_only_since"
_MIN_FREE_DISK_BYTES = 1024**3
_RECLAIM_MIN_INTERVAL_SEC = 6 * 3600.0
#: 清理时每批最多占锁多久、批间歇多久：用户存盘最多等一批
_SWEEP_STEP_SEC = 0.15
_SWEEP_PAUSE_SEC = 0.05
_MAINTENANCE_START_DELAY_SEC = 600.0
_DEFAULT_VAULT_HEAVY_MAINTENANCE_INTERVAL_SEC = 7 * 24 * 60 * 60
_DEFAULT_GHOST_GRACE_SEC = 30 * 24 * 60 * 60
_DEFAULT_QUARANTINE_KEEP_PER_DOC = 10
_FALSE_ENV = {"0", "false", "no", "off"}


def _restore_vault_directory(backup: Path, source: Path) -> None:
    """Allow brief Windows locks after rename without replacing another vault."""
    delays = (0.05, 0.1, 0.2, 0.4, 0.8)
    for attempt in range(len(delays) + 1):
        if source.exists():
            raise FileExistsError(f"Rollback destination already exists: {source}")
        try:
            os.replace(backup, source)
            return
        except OSError as exc:
            if (
                os.name != "nt"
                or getattr(exc, "winerror", None) not in {5, 32, 33}
                or attempt == len(delays)
            ):
                raise
            time.sleep(delays[attempt])


def _now() -> float:
    return datetime.datetime.now().timestamp()


def _sid(ts: float) -> str:
    return "s" + datetime.datetime.fromtimestamp(ts).strftime("%Y%m%d-%H%M")


def _is_pptx(path: str) -> bool:
    return os.path.splitext(path)[1].lower() == PPTX_EXT


def _env_float(name: str, default: float) -> float:
    try:
        return float(os.environ.get(name, default))
    except (TypeError, ValueError):
        return default


def _env_int(name: str, default: int) -> int:
    try:
        return int(os.environ.get(name, default))
    except (TypeError, ValueError):
        return default


def first_changed_page(changed) -> int:
    """「改了第 3、5 页」→ 3；说不清改在哪一页就从第 1 页看起。"""
    match = re.search(r"第\s*(\d+)", str(changed or ""))
    return int(match.group(1)) if match else 1


class VersionManager:
    def __init__(
        self,
        conn=None,
        on_snapshot=None,
        on_content_saved=None,
        *,
        index_roots: list[str] | tuple[str, ...] | None = None,
    ):
        self._db_path = vault.db_path() if conn is None else None
        self._conn = conn or store.connect(self._db_path)
        store.init_db(self._conn)
        if conn is None:
            self._read_conn = store.connect(self._db_path)
            self._read_conn.isolation_level = None
        else:
            self._read_conn = conn
        self._lock = threading.RLock()
        # Detail queries own read-only connections and need no snapshot lock.
        # Only a vault relocation must wait until these handles are released.
        self._detail_condition = threading.Condition()
        self._detail_readers = 0
        self._detail_relocating = False
        # Covers the complete stable-copy -> metadata/artifact commit window.
        # A vault location move must not relocate ``_tmp`` between those two
        # phases or one ordinary PowerPoint save can be lost mid-migration.
        self._vault_location_lock = threading.RLock()
        self._watcher = None
        self._index_roots = tuple(index_roots or ())
        self._explicit_output_roots = explicit_project_output_roots(self._index_roots)
        self._on_snapshot = on_snapshot
        self._on_content_saved = on_content_saved
        self._snapshot_failures = 0
        self._snapshot_last_error = ""
        self._keep_per_doc = max(
            0,
            _env_int(
                "PPTUTOR_VERSION_KEEP_PER_DOC",
                get_version_keep_per_doc(KEEP_PER_DOC),
            ),
        )
        self._vault_maintenance_thread: threading.Thread | None = None
        # Serialize filesystem-moving maintenance with fsck. This lock is
        # deliberately separate from ``_lock`` so long read-only deep audits
        # never block ordinary snapshot commits.
        self._vault_maintenance_lock = threading.RLock()
        self._vault_maintenance_enabled = (
            self._db_path is not None
            and os.environ.get("PPTUTOR_VAULT_MAINTENANCE", "1").strip().lower()
            not in _FALSE_ENV
        )
        self._vault_quick_audit_interval_sec = max(
            0.0, _env_float("PPTUTOR_VAULT_QUICK_AUDIT_SEC", 24 * 3600.0))
        self._vault_heavy_maintenance_interval_sec = max(
            0.0,
            _env_float(
                "PPTUTOR_VAULT_HEAVY_MAINTENANCE_SEC",
                _DEFAULT_VAULT_HEAVY_MAINTENANCE_INTERVAL_SEC,
            ),
        )
        self._vault_maintenance_result: dict = {}
        self._vault_maintenance_error = ""
        # 幽灵收割宽限期：所有路径首次确认缺失满该时长才自动收割
        self._ghost_grace_sec = max(
            0.0,
            _env_float("PPTUTOR_GHOST_GRACE_SEC", _DEFAULT_GHOST_GRACE_SEC),
        )
        # 隔离（quarantined）版本每 doc 封顶：豁免不能无界堆积
        self._quarantine_keep_per_doc = max(
            0,
            _env_int("PPTUTOR_VERSION_QUARANTINE_KEEP", _DEFAULT_QUARANTINE_KEEP_PER_DOC),
        )
        self._vault_maintenance_stop = threading.Event()
        self._vault_maintenance_wake = threading.Event()
        self._sessions = EditSessions(
            lambda: vault.vault_dir() / "_tmp", copier=vault._copy_source_shared)
        self._restore_last_error = ""
        self._replaced_version_id = ""
        self._preview_lock = threading.Lock()
        self._preview_deck: tuple[str, str] = ("", "")
        self._preview_idle: threading.Timer | None = None
        self._preview_session = False        # 为历史预览用过 PowerPoint，还没还回去
        self._preview_closing = False
        self._live_hash_cache: tuple[tuple, str] = ((), "")
        self._storage_estimate: int | None = None
        self._storage_cache_root = ""
        self._storage_last_error = ""
        self._storage_checked_at = 0.0
        self._reclaim_due = 0.0

    # ---------- Snapshot identity ----------
    def snapshot_now(
        self,
        path: str,
        notify: bool = True,
        *,
        preserve_version_ids: set[str] | None = None,
        explicit_output_roots: tuple[str, ...] | list[str] | None = None,
    ) -> str | None:
        if not _is_pptx(path):
            return None
        path = os.path.abspath(path)
        allowed_outputs = (
            self._explicit_output_roots
            if explicit_output_roots is None else tuple(explicit_output_roots)
        )
        if is_project_output_path(path, explicit_output_roots=allowed_outputs):
            return None
        if not os.path.exists(path):
            return None
        try:
            with self._vault_location_lock:
                self._check_disk_space(os.path.getsize(ext_path(path)))
                with vault.stable_snapshot_source(path) as snapshot_source:
                    content_hash = vault.file_hash(snapshot_source)
                    with self._lock, vault._VAULT_MIGRATION_LOCK:
                        vid = self._commit_snapshot(
                            path, snapshot_source, content_hash, preserve_version_ids)
            self._snapshot_last_error = ""
        except vault.SnapshotSourceError as exc:
            self._snapshot_failures += 1
            self._snapshot_last_error = f"{type(exc).__name__}: {exc}"
            raise
        if vid and notify and self._on_snapshot is not None:
            try:
                self._on_snapshot(path, vid)
            except Exception:  # noqa: BLE001
                logging.getLogger(__name__).warning("on_snapshot callback raised", exc_info=True)
        return vid

    def _commit_snapshot(self, path: str, source: str, content_hash: str,
                         preserve_version_ids=None, *, ts: float | None = None,
                         note: str = "") -> str | None:
        """调用方持有位置锁与 DB 锁；source 是不会再变的稳定副本。"""
        doc_id, base_version, content_hash = self._snapshot_identity(path, content_hash=content_hash)
        with vault.track_object_growth() as growth:
            try:
                vid = vault.snapshot(
                    self._conn, path, self._session_id_for_doc(doc_id), doc_id=doc_id,
                    base_version=base_version, content_hash=content_hash,
                    source_path=source, ts=ts, note=note,
                )
            except BaseException:
                self._storage_estimate = None   # 失败的写入可能留下孤儿对象，估计作废
                raise
        if vid:
            added = None if growth['unknown'] else growth['bytes']
            if added is not None:
                for artifact in (vault._manifest_path(doc_id, vid), vault.version_file(doc_id, vid)):
                    if artifact.is_file():
                        added += artifact.stat().st_size
            self._note_storage_growth(added)
            self._enforce_quota(doc_id, preserve_version_ids=preserve_version_ids)
        return vid

    # ---------- Only decks the user really edits ----------
    def document_opened(self, path: str) -> None:
        """Office / WPS 的占用标记出现：备好打开前的样子，顺带补上程序没开着时的改动。"""
        path = os.path.abspath(path)
        if not _is_pptx(path) or not os.path.exists(ext_path(path)):
            return
        latest = self._latest_for_path(path)
        if not self._sessions.opened(path, want_baseline=lambda: latest is None):
            return
        if latest is None:
            return
        # 比内容而不是比时间：同步盘换进来的稿子，修改时间可能更早
        if vault.file_hash(path) != str(latest["content_hash"] or ""):
            self.snapshot_now(path)

    def _adopt_open_documents(self) -> None:
        """程序比 PowerPoint 晚启动：把已经开着的稿子登记上，第一次保存就有「打开时的样子」。"""
        for path in actions.open_document_paths():
            if self._watcher_policy_allows(path) and is_open_for_editing(path):
                try:
                    self.document_opened(path)
                except Exception:  # noqa: BLE001 一份备不了不影响其它
                    logging.getLogger(__name__).info("open document not adopted", exc_info=True)

    def _watcher_policy_allows(self, path: str) -> bool:
        policy = IndexPathPolicy(self._index_roots or default_roots(), exclude_roots=(data_dir(),))
        return _is_pptx(path) and not policy.skip(path)

    def document_saved(self, path: str) -> str | None:
        """保存事件的唯一入口：收到、下载、同步来的稿子一律不留。"""
        path = os.path.abspath(path)
        if not _is_pptx(path):
            return None
        if not self._sessions.is_editing(path):
            return None
        baseline = self._sessions.take_baseline(path)
        try:
            if baseline is not None:
                self._record_baseline(path, baseline)
        finally:
            self._sessions.discard(baseline)
        return self.snapshot_now(path)

    def _latest_for_path(self, path: str):
        with self._lock:
            doc = store.get_doc_by_path(self._conn, path)
            return self._effective_latest_version_on_conn(self._conn, doc["doc_id"]) if doc else None

    def _record_baseline(self, path: str, baseline) -> None:
        """把打开时的样子记成第一版。失败只少这一版，绝不挡住后面真正的保存。"""
        try:
            with self._vault_location_lock:
                self._check_disk_space(baseline.size)
                content_hash = vault.file_hash(baseline.copy)
                try:
                    if content_hash == vault.file_hash(path):
                        return   # 只是点了保存、内容没变：正常流程会留这一版
                except OSError:
                    pass         # 刚存完还被占着：比不了就照留，最多多一版一样的
                with self._lock, vault._VAULT_MIGRATION_LOCK:
                    if self._latest_for_path(path) is None:
                        self._commit_snapshot(
                            path, baseline.copy, content_hash,
                            ts=min(baseline.mtime, _now() - 1.0), note=BASELINE_NOTE)
        except (OSError, vault.SnapshotSourceError):
            logging.getLogger(__name__).info("baseline version skipped", exc_info=True)

    # ---------- Capacity: soft limit, reclaimed in the background ----------
    # 上限是「超了就在后台腾地方」，不是「超了就拒收」。旧实现到线后每次保存都先把整个版本库
    # 重新数一遍、再拒收新版本，后台补查又每 5 分钟重试一轮：真实机器上 33 万个小文件被反复
    # 盘点，一个核烧了 5 天，而从那以后一版都没留下。保存路径上现在只查一次磁盘剩余空间。
    def _measure_storage(self):
        with vault._VAULT_MIGRATION_LOCK:
            result = capacity.usage()
            self._storage_estimate = int(result['saved_bytes'])
            self._storage_cache_root = result['directory']
            return result

    def _measure_unlocked(self) -> dict:
        """后台用：几十万个小文件要数好几秒，不占着锁数，免得存盘排队。"""
        result = capacity.usage()
        with self._lock:
            self._storage_estimate = int(result['saved_bytes'])
            self._storage_cache_root = result['directory']
        return result

    def _capacity_error(self, message: str):
        self._storage_last_error = message
        return vault.VaultCapacityError(message)

    def _check_disk_space(self, need_bytes: int) -> None:
        free = capacity.disk_free()
        if free is not None and free < _MIN_FREE_DISK_BYTES + max(0, need_bytes):
            raise self._capacity_error(
                f"磁盘只剩 {free / 1024**3:.1f} GB，这次改动没有留下历史版本；"
                "清理磁盘后会自动恢复，已有版本不受影响。")

    def _note_storage_growth(self, added: int | None) -> None:
        """记一笔增量；估计到线就请后台腾地方，不在保存路径上盘点。"""
        self._storage_last_error = ''
        if added is None or self._storage_estimate is None:
            self._storage_estimate = None
        else:
            self._storage_estimate += added
        limit = int(get_vault_max_mb()) * 1024**2
        if limit and (self._storage_estimate is None or self._storage_estimate >= limit):
            self._vault_maintenance_wake.set()

    def _reclaim_if_over_limit(self) -> dict | None:
        """维护线程专用：确认真的超限才动手，且两次之间至少隔一段时间。"""
        limit = int(get_vault_max_mb()) * 1024**2
        if not limit:
            return None
        now = time.monotonic()
        if self._storage_checked_at and now - self._storage_checked_at < _RECLAIM_MIN_INTERVAL_SEC:
            self._reclaim_due = self._storage_checked_at + _RECLAIM_MIN_INTERVAL_SEC   # 到点再看一次
            return None
        self._reclaim_due = 0.0
        self._storage_checked_at = now
        state = self._measure_unlocked()
        if state['saved_bytes'] < limit:
            return None
        return self.apply_storage_limit(state)

    def storage_status(self) -> dict:
        # UI always invokes this in a background task. Location serialization
        # keeps the scan coherent without blocking ordinary read connections.
        with self._vault_location_lock, self._lock:
            state = self._measure_storage()
            limit = int(get_vault_max_mb()) * 1024**2
            state.update(max_bytes=limit, over_limit=bool(limit and state['saved_bytes'] >= limit),
                         last_error=self._storage_last_error)
            return state

    def _apply_storage_limit_locked(self, preserve_version_ids=None, measured=None):
        with vault._VAULT_MIGRATION_LOCK:
            return self._apply_storage_limit_serialized(preserve_version_ids, measured)

    def _apply_storage_limit_serialized(self, preserve_version_ids=None, measured=None):
        # Reclaim empty DB pages and checkpoint WAL before treating DB bytes
        # as fixed overhead. Otherwise a large but mostly empty DB would make
        # us delete healthy history that already fits after safe hygiene.
        # 只有已经到线时才先做（FTS optimize + 条件 VACUUM + checkpoint）：原来每次启动、
        # 每次改设置都无条件先跑一遍、收尾再跑一遍，库没超限时两遍都是白做
        # （2026-12-09 Antigravity 审计 Top3）。
        # 刚数过、之后也没新增的就直接用：真实库有几十万个小文件，多数一遍就是几十秒读盘
        grown = (self._storage_estimate - measured['saved_bytes']
                 if measured is not None and self._storage_estimate is not None else -1)
        if grown >= 0:               # 数完之后又存过几版：把增量加上就行
            state = measured | {key: measured[key] + grown for key in ('saved_bytes', 'budget_relevant_bytes')}
        else:
            state = self._measure_storage()
        limit = int(get_vault_max_mb()) * 1024**2
        hygiene_before = {}
        if limit and state['saved_bytes'] >= limit:
            hygiene_before = vault.maintain_db(self._conn)
            state = self._measure_storage()
        relevant = state['budget_relevant_bytes']
        # DB/WAL and retained migration material now consume capacity too.
        fixed = max(0, state['saved_bytes'] - relevant)
        budget = max(1, limit-fixed) if limit else 0
        if limit and state['saved_bytes'] >= limit and hygiene_before.get('error'):
            result = {'evicted_versions': 0, 'converged': False, 'aborted': True, 'gc': None,
                      'reason': 'database_maintenance_failed'}
        else:
            result = vault.enforce_size_budget(self._conn, max_bytes=budget,
                                              measured_bytes=relevant,
                                              preserve_version_ids=preserve_version_ids)
        evicted_or_collected = result.get('gc') is not None or bool(result.get('evicted_versions'))
        # 收尾卫生只在真删了版本/回收了对象时才有东西可收
        hygiene = vault.maintain_db(self._conn) if evicted_or_collected else {}
        if evicted_or_collected:
            # GC can partly succeed even when it reports an error. Re-read the
            # physical result before reporting capacity.
            state = self._measure_storage()
        over = bool(limit and state['saved_bytes'] >= limit)
        self._storage_last_error = ''
        gc = result.get('gc') or result.get('preflight') or {}
        if over and (hygiene_before.get('error') or result.get('aborted')
                     or gc.get('aborted') or gc.get('errors')):
            self._storage_last_error = ('版本库空间回收没有完成：'
                                        + str(hygiene_before.get('error') or '有文件被占用或损坏'))
        state.update(max_bytes=limit, over_limit=over, last_error=self._storage_last_error,
                     evicted_versions=result['evicted_versions'], budget=result,
                     db_hygiene=hygiene, db_hygiene_before=hygiene_before)
        return state

    def apply_storage_limit(self, measured: dict | None = None) -> dict:
        """Apply a changed limit now, independently of weekly maintenance."""
        # 和手动清理、每周维护、切换存放位置排队：分析在锁外，同时跑会拿着甲库的名单去动乙库
        with self._vault_maintenance_lock:
            measured = self._drop_duplicates_over_limit(measured)
            with self._vault_location_lock, self._lock:
                return self._apply_storage_limit_locked(measured=measured)

    def set_storage_limit(self, max_mb: int) -> dict:
        """Serialize config changes with captures; settings call this off UI."""
        if int(max_mb) < 0:
            raise ValueError('容量上限不能为负数')
        with self._vault_location_lock, self._lock:
            set_vault_max_mb(int(max_mb))
        return self.apply_storage_limit()

    def move_path(self, src_path: str, dest_path: str) -> bool:
        """Bind a filesystem move/rename to the existing doc id when possible."""
        if not _is_pptx(dest_path):
            return False
        src_path = os.path.abspath(src_path)
        dest_path = os.path.abspath(dest_path)
        if is_project_output_path(
            dest_path,
            explicit_output_roots=self._explicit_output_roots,
        ):
            return False
        if os.path.exists(src_path):
            return False
        self._sessions.moved(src_path, dest_path)
        with self._lock:
            doc = store.get_doc_by_path(self._conn, src_path)
            if not doc:
                return False
            store.upsert_doc(self._conn, doc["doc_id"], dest_path, _now())
            self._conn.commit()
            return True

    def _snapshot_identity(self, path: str, content_hash: str | None = None):
        doc = store.get_doc_by_path(self._conn, path)
        if doc:
            doc_id = doc["doc_id"]
            return (
                doc_id,
                self._effective_latest_version_on_conn(self._conn, doc_id),
                content_hash,
            )

        content_hash = content_hash or vault.file_hash(path)
        candidates = self._find_versions_by_content_hash(content_hash)
        now = _now()

        for version in candidates:
            source_doc = store.get_doc(self._conn, version["doc_id"])
            if source_doc and source_doc["path"] and not os.path.exists(source_doc["path"]):
                store.upsert_doc(self._conn, version["doc_id"], path, now)
                return (
                    version["doc_id"],
                    self._effective_latest_version_on_conn(self._conn, version["doc_id"]),
                    content_hash,
                )

        for version in candidates:
            source_doc = store.get_doc(self._conn, version["doc_id"])
            if not source_doc:
                continue
            child_doc_id = vault.doc_id_for(path)
            store.upsert_doc(self._conn, child_doc_id, path, now)
            if not store.get_branch(self._conn, child_doc_id):
                store.record_branch(
                    self._conn,
                    child_doc_id,
                    version["doc_id"],
                    version["version_id"],
                    now,
                    "copy/hash_match",
                )
            return (
                child_doc_id,
                self._effective_latest_version_on_conn(self._conn, child_doc_id),
                content_hash,
            )

        doc_id = vault.doc_id_for(path)
        return doc_id, store.latest_version(self._conn, doc_id), content_hash

    def _find_versions_by_content_hash(self, content_hash: str):
        candidates = list(store.find_versions_by_content_hash(self._conn, content_hash))
        if candidates or not str(content_hash or "").startswith("pkg:"):
            return candidates
        # 数据库里已记了规范内容哈希（pkg:）的版本，上面那条按哈希的查询已经比对过（不同就
        # 不可能匹配）；只有没记哈希或还是旧格式哈希的老版本才需要读 manifest 现算。原来每份
        # 新文档都要把全库几千个 manifest 读一遍（2026-12-09 真库 2175 个，约 1.1 s）。
        rows = self._conn.execute(
            "SELECT * FROM versions WHERE content_hash IS NULL OR content_hash='' "
            "OR content_hash NOT LIKE 'pkg:%' ORDER BY ts DESC"
        ).fetchall()
        matched = []
        for row in rows:
            if "health" in row.keys() and str(row["health"] or "ok") != "ok":
                continue
            try:
                if vault.manifest_content_hash(row["doc_id"], row["version_id"]) == content_hash:
                    matched.append(row)
            except Exception:  # noqa: BLE001
                continue
        return matched

    def _doc_id_for_path_on_conn(self, conn, path: str) -> str:
        doc = store.get_doc_by_path(conn, path)
        return doc["doc_id"] if doc else vault.doc_id_for(path)

    def _session_id_for_doc(self, doc_id: str) -> str:
        latest = store.latest_version(self._conn, doc_id)
        now = _now()
        if latest is not None and (now - latest["ts"]) < SESSION_GAP_SEC:
            return latest["session_id"] or _sid(latest["ts"])
        return _sid(now)

    @staticmethod
    def _effective_versions_on_conn(conn, doc_id: str):
        rows = list(store.list_versions(conn, doc_id))
        branch = store.get_branch(conn, doc_id)
        if branch:
            rows.extend(
                store.list_versions_through(
                    conn,
                    branch["parent_doc_id"],
                    branch["branched_from_version_id"],
                )
            )
            rows.sort(key=lambda r: (float(r["ts"] or 0), str(r["version_id"])), reverse=True)
        return rows

    @staticmethod
    def _effective_latest_version_on_conn(conn, doc_id: str):
        latest = store.latest_version(conn, doc_id)
        if latest is not None:
            return latest
        branch = store.get_branch(conn, doc_id)
        if branch:
            return store.get_version(conn, branch["branched_from_version_id"])
        return None

    # ---------- Queries ----------
    @contextmanager
    def _detail_connection(self):
        if self._db_path is None:
            # Injected/in-memory connections cannot be independently reopened.
            with self._lock:
                yield self._conn
            return
        with self._detail_condition:
            while self._detail_relocating:
                self._detail_condition.wait()
            path = self._db_path
            self._detail_readers += 1
        conn = None
        try:
            conn = search_db.connect_readonly(path)
            conn.isolation_level = None
            yield conn
        finally:
            try:
                if conn is not None:
                    conn.close()
            finally:
                with self._detail_condition:
                    self._detail_readers -= 1
                    if not self._detail_readers:
                        self._detail_condition.notify_all()

    @contextmanager
    def _detail_relocation(self):
        with self._detail_condition:
            self._detail_relocating = True
            while self._detail_readers:
                self._detail_condition.wait()
        try:
            yield
        finally:
            with self._detail_condition:
                self._detail_relocating = False
                self._detail_condition.notify_all()

    @staticmethod
    def _open_vault_connections(db_file: Path):
        """Open and validate the writer/UI-reader pair for one vault."""
        writer = store.connect(db_file)
        reader = None
        try:
            store.init_db(writer)
            reader = store.connect(db_file)
            reader.isolation_level = None
            # Force a real read before an old vault can be released.  Opening a
            # SQLite handle alone does not prove that its schema is usable.
            store.summary_stats(reader)
            return writer, reader
        except Exception:
            VersionManager._close_vault_connections(writer, reader)
            raise

    @staticmethod
    def _close_vault_connections(writer, reader) -> None:
        seen: set[int] = set()
        for conn in (reader, writer):
            if conn is None or id(conn) in seen:
                continue
            seen.add(id(conn))
            try:
                conn.close()
            except Exception:  # noqa: BLE001
                logging.getLogger(__name__).warning(
                    "failed to close vault connection during relocation",
                    exc_info=True,
                )

    @staticmethod
    def _vault_setting_for_destination(destination: Path, config_value: str | None) -> str:
        # Empty is the intentional config spelling for data_dir()/vault.  Any
        # user-entered non-empty/relative spelling is persisted as the resolved
        # absolute path so a future launcher cwd cannot silently redirect it.
        if config_value is not None and not str(config_value).strip():
            return ""
        return str(destination)

    def switch_vault_dir(
        self,
        destination: str | Path,
        *,
        config_value: str | None = None,
    ) -> dict:
        """Immediately switch to another vault without moving the old one.

        Both connection pairs are live-tested before the persisted setting and
        active manager are switched.  This avoids the old settings-dialog bug
        where metadata continued going to the old DB while snapshot artifacts
        followed the newly saved config directory.
        """
        if self._db_path is None:
            raise RuntimeError("注入数据库连接的测试管理器不支持切换版本库")
        destination = Path(os.path.abspath(str(destination)))
        source = Path(self._db_path).parent
        same = os.path.normcase(str(source)) == os.path.normcase(str(destination))
        desired_setting = self._vault_setting_for_destination(destination, config_value)
        if same:
            set_version_vault_dir(desired_setting)
            return {"files": 0, "bytes": 0, "source_backup": "", "switched": True}
        if vault._paths_overlap(source, destination):
            raise ValueError("当前版本库与新位置不能互相嵌套")

        destination.mkdir(parents=True, exist_ok=True)
        entries = list(destination.iterdir())
        if entries and not (destination / "versions.db").is_file():
            raise ValueError("目标目录非空且不是可识别的 PPT Doctor 版本库")

        with self._vault_maintenance_lock:
            with self._vault_location_lock:
                with self._lock, self._detail_relocation():
                    new_db = destination / "versions.db"
                    new_writer, new_reader = self._open_vault_connections(new_db)
                    try:
                        set_version_vault_dir(desired_setting)
                    except Exception:
                        self._close_vault_connections(new_writer, new_reader)
                        raise
                    old_writer, old_reader = self._conn, self._read_conn
                    self._conn, self._read_conn = new_writer, new_reader
                    self._db_path = new_db
                    self._close_vault_connections(old_writer, old_reader)
        return {"files": 0, "bytes": 0, "source_backup": "", "switched": True}

    def migrate_vault_dir(
        self,
        destination: str | Path,
        progress_cb=None,
        *,
        config_value: str | None = None,
    ) -> dict:
        """Move the live vault, verify it, reconnect, then release rollback data."""
        if self._db_path is None:
            raise RuntimeError("注入数据库连接的测试管理器不支持迁移版本库")
        destination = Path(os.path.abspath(str(destination)))
        source_db = Path(self._db_path)
        source = source_db.parent
        desired_setting = self._vault_setting_for_destination(destination, config_value)
        old_setting = get_version_vault_dir()

        with self._vault_maintenance_lock:
            with self._vault_location_lock:
                with self._lock, self._detail_relocation():
                    connections_closed = False

                    def _close_before_source_move() -> None:
                        nonlocal connections_closed
                        self._close_vault_connections(self._conn, self._read_conn)
                        connections_closed = True

                    try:
                        result = vault.migrate_vault_dir(
                            source,
                            destination,
                            progress_cb,
                            keep_source_backup=True,
                            before_source_move=_close_before_source_move,
                        )
                    except Exception:
                        if connections_closed:
                            self._conn, self._read_conn = self._open_vault_connections(source_db)
                        raise

                    backup_raw = str(result.get("source_backup") or "")
                    if not backup_raw:
                        # keep_source_backup=True is a hard hand-off contract:
                        # reconnect/config validation must finish before the
                        # only rollback copy can be released.
                        raise RuntimeError("迁移未返回源版本库回滚副本，拒绝切换")
                    backup = Path(backup_raw)
                    new_writer = new_reader = None
                    try:
                        new_db = destination / "versions.db"
                        new_writer, new_reader = self._open_vault_connections(new_db)
                        set_version_vault_dir(desired_setting)
                    except Exception as exc:
                        self._close_vault_connections(new_writer, new_reader)
                        rollback_errors: list[str] = []
                        try:
                            set_version_vault_dir(old_setting)
                        except Exception as config_exc:  # noqa: BLE001
                            rollback_errors.append(f"设置回滚失败：{config_exc}")
                        source_restored = False
                        try:
                            _restore_vault_directory(backup, source)
                            source_restored = True
                        except OSError as move_exc:
                            rollback_errors.append(f"源目录回滚失败：{move_exc}")
                        if source_restored:
                            try:
                                self._conn, self._read_conn = self._open_vault_connections(
                                    source_db
                                )
                                shutil.rmtree(destination, ignore_errors=True)
                            except Exception as reopen_exc:  # noqa: BLE001
                                rollback_errors.append(f"旧版本库重连失败：{reopen_exc}")
                        else:
                            rollback_errors.append(
                                f"旧版本库未恢复；备份保留于 {backup}；已校验副本保留于 {destination}"
                            )
                        detail = "；".join(rollback_errors)
                        raise RuntimeError(
                            f"新版本库重连失败，已尝试回滚：{exc}"
                            + (f"（{detail}）" if detail else "")
                        ) from exc

                    self._conn, self._read_conn = new_writer, new_reader
                    self._db_path = destination / "versions.db"
                    retained = str(backup)
                    try:
                        shutil.rmtree(backup)
                        retained = ""
                    except OSError:
                        logging.getLogger(__name__).warning(
                            "vault migration succeeded; rollback backup retained: %s",
                            backup,
                        )
                    result["source_backup"] = retained
                    return result

    def list_docs(self):
        with self._lock:
            return store.list_docs(self._read_conn)

    def summary_stats(self) -> dict[str, int]:
        """Thread-safe KPI snapshot for dashboards and status surfaces."""
        with self._detail_connection() as conn:
            return store.summary_stats(conn)

    def recent_history(self, limit: int = 200) -> list[dict]:
        """改过的稿子，最近的在前。从没改过、只有孤零零一版的旧留底不列。"""
        with self._detail_connection() as conn:
            since = self._edited_only_since(conn)
            rows = [dict(row) for row in store.recent_history(conn, since, max(1, int(limit)))]
            for row in rows:
                if row.pop("branched"):   # 从别的稿子另存来的，时间线会接上原稿那一段
                    row["versions"] = len(self._effective_versions_on_conn(conn, row["doc_id"]))
            return rows

    def history(self, path: str) -> dict:
        """一份稿子的时间线：各版本，以及哪一版就是磁盘上现在的样子。"""
        versions = self.list_versions_details(path)
        latest = next((v for v in versions if v["health"] == "ok"), None)
        result = {"versions": versions, "exists": True, "current_id": ""}
        try:
            info = os.stat(ext_path(path))
        except OSError:
            result["exists"] = False
            return result
        if latest and info.st_size == latest["size"]:
            if self._live_hash(path, info) == latest["content_hash"]:
                result["current_id"] = latest["version_id"]
        return result

    def _live_hash(self, path: str, info) -> str:
        """磁盘上那份的内容指纹；没变过就不重读，正被占用时返回空串。"""
        key = (os.path.normcase(os.path.abspath(path)), info.st_size, info.st_mtime_ns)
        if self._live_hash_cache[0] != key:
            try:
                self._live_hash_cache = (key, vault.file_hash(path))
            except OSError:
                return ""
        return self._live_hash_cache[1]

    @staticmethod
    def _edited_only_since(conn) -> float:
        try:
            return float(store.get_meta(conn, _EDITED_ONLY_SINCE, "") or 0) or float("inf")
        except ValueError:
            return float("inf")

    def cleanup_preview(self) -> dict:
        """旧版整盘留底里，从没改过的稿子有多少、占多少（按原文件大小估）。只读。"""
        with self._detail_connection() as conn:
            rows = vault.unedited_versions(conn, before=self._edited_only_since(conn))
        result = {"docs": 0, "bytes": 0, "missing_docs": 0, "missing_bytes": 0}
        for row in rows:
            prefix = "missing_" if row["missing"] else ""
            result[prefix + "docs"] += 1
            result[prefix + "bytes"] += row["size"]
        return result

    def cleanup_unedited(self, *, include_missing: bool = False) -> dict:
        """用户点了才跑：清掉从没改过的旧留底。原件不在了的默认保留。"""
        with self._vault_maintenance_lock:
            rows = self._verified_unedited(include_missing=include_missing)
            with self._vault_location_lock, self._lock:
                before = self._measure_storage()["saved_bytes"]
            result = self._drop_unedited(rows)
            with self._vault_location_lock, self._lock:
                if result["docs"]:
                    result["db"] = vault.maintain_db(self._conn)
                result["freed_bytes"] = max(0, before - self._measure_storage()["saved_bytes"])
                return result

    def _drop_unedited(self, rows: list[dict]) -> dict:
        """分析在锁外做，删记录占锁一小会儿，删文件分小批——用户存盘随时插得进来。"""
        result = {"docs": 0, "aborted": False}
        sweep, found = self._plan_sweep({row["version_id"] for row in rows})
        if found["aborted"]:
            return result | {"aborted": True}
        with self._vault_location_lock, self._lock:
            if vault.vault_dir() != sweep.root:
                return result | {"aborted": True}
            result["docs"] = vault.drop_unedited_docs(self._conn, rows, sweep)
            self._storage_estimate = None
        if not result["docs"]:
            return result                  # 一份都没删成，名单里的东西也就不该动
        self._run_sweep(sweep)
        return result

    def _plan_sweep(self, without: set[str] = frozenset()):
        """锁外找出没人用的文件，返回（待删名单，分析结果）。

        分析途中正好有稿子满额腾掉一个旧版，它的清单就读不到了，看着像库坏了：
        换个时刻重看一遍，还是对不上才算真的坏。
        """
        for _attempt in range(2):
            with self._detail_connection() as conn:
                conn.execute("BEGIN")          # 版本清单和零件清单看的是同一时刻的库
                try:
                    sweep = vault.GarbageSweep(conn)
                    found = vault.collect_garbage(conn, dry_run=False, sweep=sweep, without=without)
                finally:
                    conn.rollback()
            if not found["aborted"]:
                break
        return sweep, found

    def _run_sweep(self, sweep) -> bool:
        """返回名单是否全处理完；退出程序或情况不对时会提前停。"""
        done = False
        while not done and not self._vault_maintenance_stop.wait(_SWEEP_PAUSE_SEC):
            with self._vault_location_lock, self._lock, vault._VAULT_MIGRATION_LOCK:
                done = sweep.step(self._conn, _SWEEP_STEP_SEC)
        return not (sweep.items or sweep.doc_dirs)

    def _sweep_garbage(self, doc_dirs: list[str]) -> dict:
        """回收没人用的文件：分析不占锁，删分小批。"""
        sweep, result = self._plan_sweep()
        if not result["aborted"]:
            sweep.doc_dirs.extend(doc_dirs)
            if not self._run_sweep(sweep):
                result["aborted"] = True       # 没做完就不算这周做过，下次启动接着做
            result["objects_removed"], result["errors"] = sweep.removed, sweep.errors
        return result

    def _verified_unedited(self, *, include_missing: bool = False, enough_bytes: int = 0) -> list[dict]:
        """逐份比过内容、确实和原件一样的旧留底。要读原文件，绝不持锁；读一会儿歇一会儿。"""
        with self._detail_connection() as conn:
            rows = vault.unedited_versions(conn, before=self._edited_only_since(conn))
        verified, claimed = [], 0
        for row in rows:
            if row["missing"]:
                if include_missing:
                    verified.append(row)
                continue
            began = time.monotonic()
            try:
                same = vault.same_content(row)
            except OSError:
                same = False
            if same:
                verified.append(row)
                claimed += row["size"]
                if enough_bytes and claimed >= enough_bytes:
                    break
            if enough_bytes and self._vault_maintenance_stop.wait(min(0.5, time.monotonic() - began)):
                break
        return verified

    def _drop_duplicates_over_limit(self, measured: dict | None = None) -> dict | None:
        """超出上限时先腾「和原件一模一样」的旧留底，真正的历史最后才动。

        返回仍然有效的盘点结果，省得后面再数一遍；动过东西就返回 None。
        """
        limit = int(get_vault_max_mb()) * 1024**2
        if not limit:
            return measured
        if measured is None:
            measured = self._measure_unlocked()
        over = measured["saved_bytes"] - limit
        if over < 0:
            return measured
        rows = self._verified_unedited(enough_bytes=max(1, over + limit // 20))
        if rows:
            self._drop_unedited(rows)
            return None
        return measured

    def list_docs_details(self) -> list[dict]:
        with self._detail_connection() as conn:
            return list(store.list_docs(conn))

    def get_doc(self, doc_id: str):
        with self._lock:
            return store.get_doc(self._read_conn, doc_id)

    def get_version(self, version_id: str):
        with self._lock:
            return store.get_version(self._read_conn, version_id)

    def list_versions(self, path: str):
        with self._lock:
            doc_id = self._doc_id_for_path_on_conn(self._read_conn, path)
            return self._effective_versions_on_conn(self._read_conn, doc_id)

    def list_versions_details(self, path: str, limit: int | None = None) -> list[dict]:
        with self._detail_connection() as conn:
            # The path and its version list must observe the same WAL snapshot.
            # Injected connections may already belong to a caller's transaction.
            own_transaction = not conn.in_transaction
            if own_transaction:
                conn.execute('BEGIN')
            try:
                doc_id = self._doc_id_for_path_on_conn(conn, path)
                result = self._list_versions_by_doc_details_on_conn(conn, doc_id, limit)
            except BaseException:
                if own_transaction:
                    conn.rollback()
                raise
            else:
                if own_transaction:
                    conn.commit()
                return result

    def list_versions_by_doc(self, doc_id: str):
        with self._lock:
            return self._effective_versions_on_conn(self._read_conn, doc_id)

    def list_versions_by_doc_details(self, doc_id: str, limit: int | None = None) -> list[dict]:
        with self._detail_connection() as conn:
            return self._list_versions_by_doc_details_on_conn(conn, doc_id, limit)

    @classmethod
    def _list_versions_by_doc_details_on_conn(cls, conn, doc_id: str, limit: int | None) -> list[dict]:
        rows = cls._effective_versions_on_conn(conn, doc_id)
        if limit is not None:
            rows = rows[:max(0, int(limit))]
        return [
            {
                "version_id": r["version_id"],
                "doc_id": r["doc_id"],
                "ts": r["ts"],
                "page_count": r["page_count"],
                "size": int(r["size"] or 0),
                "content_hash": str(r["content_hash"] or ""),
                "changed": r["changed"],
                "first_page": first_changed_page(r["changed"]),
                "thumb_path": r["thumb_path"],
                "session_id": (r["session_id"] if "session_id" in r.keys() else ""),
                "health": (r["health"] if "health" in r.keys() else "ok"),
                "health_error": (
                    r["health_error"] if "health_error" in r.keys() else ""
                ),
                "inherited": r["doc_id"] != doc_id,
            }
            for r in rows
        ]

    def version_preview(self, version_id: str, page_no: int = 1, long_edge: int = PREVIEW_EDGE) -> str | None:
        """某个历史版本第 page_no 页的图片路径；同一版连着翻页只还原一次文件。"""
        page = max(1, int(page_no))
        key = f"version-{version_id}"
        cached = renderer.find_cached_render("", page, cache_key=key, min_long_edge=long_edge)
        if cached:
            return str(cached)
        with self._preview_lock:
            deck = self._preview_deck_for(version_id)
            if not deck:
                return None
            # 用户点着看的：PowerPoint 开着就借用它（和搜索页预览一样），刚失败过也立即重试
            self._preview_session = True
            try:
                png = renderer.render_page(
                    deck, page, cache_key=key, long_edge=long_edge, hi_priority=True,
                    allow_borrowed_session=True, retry=True)
            finally:
                self._arm_preview_idle()
        return str(png) if png and os.path.exists(png) else None

    def _preview_deck_for(self, version_id: str) -> str | None:
        held_id, held = self._preview_deck
        if held_id == version_id and os.path.exists(held):
            return held
        self._drop_preview_deck()
        with self._vault_location_lock:
            with self._lock:
                version = store.get_version(self._conn, version_id)
            if not version:
                return None
            # 预览重组暂存随版本库 _tmp（启动清扫覆盖），不落裸 %TEMP%。
            tmp_root = vault.vault_dir() / "_tmp"
            tmp_root.mkdir(parents=True, exist_ok=True)
            fd, tmp = tempfile.mkstemp(
                prefix=".pptdoctor-preview-", suffix=".pptx", dir=str(tmp_root))
            os.close(fd)
            if not vault.rebuild_to(
                version["doc_id"], version_id, tmp,
                expected_content_hash=str(version["content_hash"] or ""),
                temporary=True,
            ):
                vault._unlink_snapshot_tmp(tmp)
                return None
        self._preview_deck = (version_id, tmp)
        return tmp

    def _arm_preview_idle(self) -> None:
        """停在历史页不动时也要放手，不能一直挂着一个看不见的 PowerPoint。"""
        if self._preview_idle is not None:
            self._preview_idle.cancel()
        timer = threading.Timer(PREVIEW_IDLE_SEC, self.release_previews)
        timer.daemon = True
        self._preview_idle = timer
        timer.start()

    def _drop_preview_deck(self) -> None:
        _held_id, held = self._preview_deck
        self._preview_deck = ("", "")
        if held:
            try:
                renderer.close_current_presentation()
            except Exception:  # noqa: BLE001 关不掉就留给启动清扫
                logging.getLogger(__name__).debug("preview deck close failed", exc_info=True)
            vault._unlink_snapshot_tmp(held)

    def release_previews(self) -> None:
        """历史页关掉后调用：不留临时文件，也不占着 PowerPoint。"""
        with self._preview_lock:
            if self._preview_idle is not None:
                self._preview_idle.cancel()
                self._preview_idle = None
            self._drop_preview_deck()
            if self._preview_session:
                self._preview_session = not renderer.release_session()
                if self._preview_session and not self._preview_closing:
                    self._arm_preview_idle()     # PowerPoint 正忙没放成：过一会儿再放

    # ---------- Restore / export ----------
    def last_restore_error(self) -> str:
        """上一次恢复/导出失败的原因（vault.REBUILD_ERR_*），成功时为空串。

        UI 拿它把「恢复失败」换成可执行的下一步——最常见的失败是用户正开着
        PowerPoint 编辑这份稿，此时目标文件被独占，而原文件其实毫发无损。
        """
        return self._restore_last_error

    def switch_to(self, path: str, version_id: str, *, save_open: bool = False,
                  allow_unbacked: bool = False) -> dict:
        """「恢复成这一版」的完整动作：开着就先关、现在的样子先留一版、换好、再打开到原来那页。

        ``reason``：unsaved = 开着且有没保存的改动（什么都没动，问过用户再带 save_open 来）；
        unbacked = 现在这份已损坏、留不了底（同样什么都没动）；其余为 REBUILD_ERR_*。
        """
        path = os.path.abspath(path)
        opened = actions.release_document(path, save=save_open)
        if opened["state"] == "unsaved":
            return {"ok": False, "reason": "unsaved", "undo": "", "reopened": False}
        if opened["state"] == "busy":
            return {"ok": False, "reason": vault.REBUILD_ERR_LOCKED, "undo": "", "reopened": False}
        try:
            ok = self.restore_to(path, version_id, allow_unbacked=allow_unbacked)
        except Exception:  # noqa: BLE001 稿子已经替用户关了，出什么错都得给他开回去
            logging.getLogger(__name__).warning("switch version failed", exc_info=True)
            ok, self._restore_last_error = False, self._restore_last_error or vault.REBUILD_ERR_MISSING
        reopened = opened["state"] == "closed"
        if reopened:
            # 跳页要等 PowerPoint 起来，不拖住「已换好」的反馈；换失败也照样把原来的开回去
            threading.Thread(target=actions.open_at_page, args=(path, opened["page"]),
                             name="PptDoctor-ReopenDocument", daemon=True).start()
        return {"ok": ok, "reason": self._restore_last_error,
                "undo": self._replaced_version_id if ok else "", "reopened": reopened}

    def open_copy(self, path: str, version_id: str) -> str:
        """另开一份看：只读副本放在自己的数据目录，不碰原文件，也不进搜索和历史。"""
        version = self.get_version(version_id)
        if not version:
            self._restore_last_error = vault.REBUILD_ERR_MISSING
            return ""
        folder = data_dir() / "history_view"
        folder.mkdir(parents=True, exist_ok=True)
        self._sweep_opened_copies(folder)
        stem = os.path.splitext(os.path.basename(path))[0][:80]
        when = datetime.datetime.fromtimestamp(float(version["ts"] or 0)).strftime("%m-%d %H.%M")
        dest = folder / f"{stem}（{when} 的版本 {version_id[-6:]}）.pptx"
        if not dest.exists() and not self.export(path, version_id, str(dest)):
            return ""
        os.chmod(dest, stat.S_IREAD)
        return str(dest)

    @staticmethod
    def _sweep_opened_copies(folder: Path) -> None:
        for entry in folder.glob("*.pptx"):
            try:
                if time.time() - entry.stat().st_ctime < 86400:
                    continue
                os.chmod(entry, stat.S_IWRITE)
                try:
                    entry.unlink()
                except OSError:              # 还开着：保持只读，下次再收
                    os.chmod(entry, stat.S_IREAD)
            except OSError:
                continue

    def restore_to(self, path: str, version_id: str, dest: str | None = None, *,
                   allow_unbacked: bool = True) -> bool:
        self._restore_last_error = ""
        self._replaced_version_id = ""
        with self._vault_location_lock:
            return self._restore_to_current_vault(path, version_id, dest, allow_unbacked)

    def _restore_to_current_vault(
        self,
        path: str,
        version_id: str,
        dest: str | None,
        allow_unbacked: bool,
    ) -> bool:
        with self._lock:
            version = store.get_version(self._conn, version_id)
            if not version:
                self._restore_last_error = vault.REBUILD_ERR_MISSING
                return False
            if "health" in version.keys() and str(version["health"] or "ok") != "ok":
                self._restore_last_error = vault.REBUILD_ERR_CORRUPT
                return False
            owner_doc_id = str(version["doc_id"])
            expected_hash = str(version["content_hash"] or "")
        target = dest or path
        same_target = os.path.normcase(os.path.abspath(target)) == os.path.normcase(
            os.path.abspath(path)
        )
        if same_target and os.path.exists(path):
            if actions.document_in_use(path):
                self._restore_last_error = vault.REBUILD_ERR_LOCKED
                return False
        if same_target and os.path.exists(path):
            # Do not hold _lock while entering snapshot_now: snapshot's global
            # order is location-lock -> DB-lock so live vault migration cannot
            # deadlock against restore's pre-overwrite safety copy.
            try:
                self.snapshot_now(
                    path,
                    notify=False,
                    preserve_version_ids={version_id},
                )
            except vault.InvalidSnapshotError:
                if not allow_unbacked:
                    self._restore_last_error = "unbacked"
                    return False
                # The main reason to restore can be that the current PPTX is
                # already structurally broken.  Requiring that broken file to
                # become a healthy recovery point makes recovery impossible.
                logging.getLogger(__name__).warning(
                    "current file is invalid; restoring healthy version without pre-snapshot: %s",
                    path,
                )
            except vault.VaultCapacityError as exc:
                self._restore_last_error = (str(exc) + ' 无法为当前文件留底，因此未覆盖当前文件；'
                                            '可以先导出此历史版本。')
                return False
            replaced = self._latest_for_path(path)
            self._replaced_version_id = str(replaced["version_id"]) if replaced else ""
        ok = vault.rebuild_to(
            owner_doc_id,
            version_id,
            target,
            on_error=self._note_restore_error,
            expected_content_hash=expected_hash,
            before_replace=lambda: not actions.document_in_use(target),
        )
        if ok and same_target:
            self._record_restored(path, float(version["ts"] or 0), {version_id, self._replaced_version_id})
        return ok

    def _record_restored(self, path: str, ts: float, keep: set[str]) -> None:
        """换回来的样子也记一版：时间线最上面永远是「现在」。内容早就在库里，几乎不占地方。"""
        when = datetime.datetime.fromtimestamp(ts)
        note = f"换回 {when.month} 月 {when.day} 日 {when:%H:%M} 的版本"
        try:
            content_hash = vault.file_hash(path)
            with self._lock, vault._VAULT_MIGRATION_LOCK:
                self._commit_snapshot(path, path, content_hash, keep, note=note)
                doc = store.get_doc_by_path(self._conn, path)
                if doc:
                    store.set_status(self._conn, doc["doc_id"], "active")
        except (OSError, vault.SnapshotSourceError, sqlite3.Error):
            # 文件已经换好，这里失败只是时间线少一条
            logging.getLogger(__name__).warning("restored version not recorded", exc_info=True)

    def _note_restore_error(self, reason: str) -> None:
        self._restore_last_error = str(reason or "")
        if reason in (vault.REBUILD_ERR_CORRUPT, vault.REBUILD_ERR_MISSING):
            # 恢复时才发现坏件/缺件：下次启动不按「今天已体检」跳过，立刻复检并隔离
            try:
                with self._lock:
                    store.set_meta(self._conn, "vault_quick_audit_last_success", "0")
                    self._conn.commit()
            except Exception:  # noqa: BLE001 记账失败不影响把恢复错误报给用户
                logging.getLogger(__name__).debug("reset quick-audit throttle failed", exc_info=True)

    def export(self, path: str, version_id: str, dest: str) -> bool:
        self._restore_last_error = ""
        with self._vault_location_lock:
            return self._export_from_current_vault(path, version_id, dest)

    def _export_from_current_vault(self, path: str, version_id: str, dest: str) -> bool:
        with self._lock:
            version = store.get_version(self._conn, version_id)
            if not version:
                self._restore_last_error = vault.REBUILD_ERR_MISSING
                return False
            if "health" in version.keys() and str(version["health"] or "ok") != "ok":
                self._restore_last_error = vault.REBUILD_ERR_CORRUPT
                return False
            owner_doc_id = version["doc_id"]
            expected_hash = str(version["content_hash"] or "")
        return vault.rebuild_to(
            owner_doc_id,
            version_id,
            dest,
            on_error=self._note_restore_error,
            expected_content_hash=expected_hash,
            before_replace=lambda: (
                not os.path.exists(dest)
                or not actions.document_in_use(dest)
            ),
        )

    # ---------- Deleted-file recovery ----------
    def scan_deleted(self) -> int:
        """双向对账：active→deleted 标记缺失；deleted→active 复活未观测到的恢复。

        反向 pass 的必要性：恢复若发生在应用关闭期间（或目录不在对账候选），
        deleted_at 宽限锚点不会被 upsert/set_status('active') 清零；不复活的话
        再次删除会继承旧锚点，幽灵收割的 30 天宽限被直接跳过（宁可保守也不许
        误删）。任一登记路径（含历史 alias）仍存在即视为恢复，复活顺带清零锚点。
        返回状态发生翻转的文档数（两个方向合计）。
        """
        with self._lock:
            n = 0
            for doc in store.list_docs(self._conn):
                if doc["status"] == "active":
                    if not os.path.exists(doc["path"]):
                        store.set_status(self._conn, doc["doc_id"], "deleted")
                        n += 1
                elif doc["status"] == "deleted":
                    candidates = [doc["path"], *store.list_doc_paths(self._conn, doc["doc_id"])]
                    if any(os.path.exists(p) for p in candidates):
                        store.set_status(self._conn, doc["doc_id"], "active")
                        n += 1
            return n

    def mark_deleted(self, path: str) -> bool:
        """Mark a watched PPTX as deleted immediately after its delete event."""
        with self._lock:
            doc = store.get_doc_by_path(self._conn, os.path.abspath(path))
            if not doc:
                return False
            store.set_status(self._conn, doc["doc_id"], "deleted")
            return True

    def recover(self, doc_id: str, dest: str | None = None) -> bool:
        self._restore_last_error = ""
        with self._lock:
            doc = store.get_doc(self._conn, doc_id)
            latest = next(
                (
                    version
                    for version in self._effective_versions_on_conn(self._conn, doc_id)
                    if "health" not in version.keys()
                    or str(version["health"] or "ok") == "ok"
                ),
                None,
            )
            if not doc or not latest:
                self._restore_last_error = vault.REBUILD_ERR_MISSING
                return False
            ok = vault.rebuild_to(
                latest["doc_id"],
                latest["version_id"],
                dest or doc["path"],
                on_error=self._note_restore_error,
                expected_content_hash=str(latest["content_hash"] or ""),
                before_replace=lambda: (
                    not os.path.exists(dest or str(doc["path"]))
                    or not actions.document_in_use(dest or str(doc["path"]))
                ),
            )
            same_target = dest is None or os.path.normcase(os.path.abspath(dest)) == os.path.normcase(
                os.path.abspath(str(doc["path"]))
            )
            if ok and same_target:
                store.set_status(self._conn, doc_id, "active")
            return ok

    # ---------- Quota ----------
    def set_retention_limit(self, limit: int) -> None:
        with self._lock:
            self._keep_per_doc = max(0, int(limit))

    def _enforce_quota(
        self,
        doc_id: str,
        *,
        preserve_version_ids: set[str] | None = None,
    ) -> None:
        vers = store.list_versions(self._conn, doc_id)
        branch_bases = {
            str(row["branched_from_version_id"])
            for row in self._conn.execute(
                "SELECT branched_from_version_id FROM doc_branches"
            ).fetchall()
            if row["branched_from_version_id"]
        }
        if self._purge_quarantined_overflow(doc_id, vers, branch_bases):
            vers = store.list_versions(self._conn, doc_id)
        quarantined = {
            str(version["version_id"])
            for version in vers
            if "health" in version.keys()
            and str(version["health"] or "ok") != "ok"
        }
        keep_limit = self._keep_per_doc
        if keep_limit <= 0 or len(vers) <= 1:
            return   # 0 = 用户明确选了「全部保留」
        if self._stores_whole_file(vers[0]):
            keep_limit = min(keep_limit, WHOLE_FILE_KEEP)
        healthy_versions = [
            version
            for version in vers
            if str(version["version_id"]) not in quarantined
        ]
        explicit_preserves = {str(version_id) for version_id in (preserve_version_ids or ())}
        # 分支基是别的稿子的恢复根，隔离版本可能修得回来，调用方点名的正要拿来恢复：都不参与稀疏
        exempt_ids = set(branch_bases) | quarantined | explicit_preserves
        keep_ids = exempt_ids | thin(
            [(str(v["version_id"]), float(v["ts"] or 0)) for v in healthy_versions
             if str(v["version_id"]) not in exempt_ids],
            now=_now(), limit=keep_limit)

        evictions: list[tuple[str, str]] = []
        for v in vers:
            # A copied document may inherit history through this exact parent
            # version. It is a live recovery root, not quota garbage.
            if str(v["version_id"]) in keep_ids:
                continue
            thumb_path = str(v["thumb_path"] or "")
            store.delete_version(self._conn, v["version_id"])
            evictions.append((str(v["version_id"]), thumb_path))
        if not evictions:
            return
        # Metadata-first deletion is crash-safe: after this commit an abrupt
        # exit can leave only unreachable artifacts, never a live row pointing
        # at a manifest that was already removed.
        self._conn.commit()
        self._storage_estimate = None
        for version_id, thumb_path in evictions:
            vault.delete_version_artifacts(doc_id, version_id)
            if thumb_path:
                try:
                    Path(thumb_path).unlink(missing_ok=True)
                except OSError:
                    pass

    @staticmethod
    def _stores_whole_file(version) -> bool:
        """加密稿每次保存全部字节都变，版本之间共享不了任何内容，得少留几版。"""
        return not int(version["page_count"] or 0) and str(version["content_hash"] or "").startswith("file:")

    def _purge_quarantined_overflow(self, doc_id: str, vers, branch_bases: set[str]) -> int:
        """隔离版本每 doc 封顶：只留最新若干个，超出的 purge（分支基继续豁免）。

        豁免是为了「可能可修复」，但无界豁免会让坏恢复点随时间无限堆积。
        vers 为 store.list_versions 结果（ts DESC，前 N 个即最新）。返回清除数。
        """
        limit = self._quarantine_keep_per_doc
        if limit <= 0:
            return 0
        quarantined_versions = [
            version
            for version in vers
            if "health" in version.keys()
            and str(version["health"] or "ok") != "ok"
            and str(version["version_id"]) not in branch_bases
        ]
        overflow = quarantined_versions[limit:]
        evictions: list[tuple[str, str]] = []
        for v in overflow:
            thumb_path = str(v["thumb_path"] or "")
            store.delete_version(self._conn, v["version_id"])
            evictions.append((str(v["version_id"]), thumb_path))
        if evictions:
            self._conn.commit()
            self._storage_estimate = None
        for version_id, thumb_path in evictions:
            vault.delete_version_artifacts(doc_id, version_id)
            if thumb_path:
                try:
                    Path(thumb_path).unlink(missing_ok=True)
                except OSError:
                    pass
        return len(overflow)

    # ---------- Watcher lifecycle ----------
    def start(self, *, watch: bool = True) -> None:
        # 启动时不盘点、不扫描：旧实现每次开机先逐份探测几千条路径，再把整个版本库数一遍
        self._sessions.resume()
        self._preview_closing = False
        with self._lock:
            if not store.get_meta(self._conn, _EDITED_ONLY_SINCE, ""):
                store.set_meta(self._conn, _EDITED_ONLY_SINCE, str(_now()))
                self._conn.commit()
        threading.Thread(target=self._adopt_open_documents, name="PptDoctor-AdoptOpen", daemon=True).start()
        if watch:
            self._start_watcher()
        self._start_vault_maintenance()

    def _start_vault_maintenance(self) -> None:
        if not self._vault_maintenance_enabled:
            return
        thread = self._vault_maintenance_thread
        if thread is not None and thread.is_alive():
            return
        stop_event = threading.Event()
        self._vault_maintenance_stop = stop_event
        self._vault_maintenance_wake = threading.Event()
        self._vault_maintenance_thread = threading.Thread(
            target=self._vault_maintenance_loop,
            args=(stop_event,),
            name="PptDoctor-VaultMaint",
            daemon=True,
        )
        self._vault_maintenance_thread.start()

    def _vault_maintenance_loop(self, stop_event=None) -> None:
        from ..thread_diag import set_current_thread_name
        set_current_thread_name("PptDoctor-VaultMaint")
        # 托盘常驻数周重维护也得能跑到：启动即跑一次，之后按重维护节流间隔
        # 周期触发；间隔内的重活仍由 _run_vault_maintenance_serialized 的账本节流。
        event = stop_event or self._vault_maintenance_stop
        wake = self._vault_maintenance_wake
        interval = self._vault_heavy_maintenance_interval_sec
        # 开机后让出头几分钟；之后按周维护，中途只有估计到线才会被叫醒一次
        if event.wait(_MAINTENANCE_START_DELAY_SEC):
            return
        self.run_vault_maintenance()
        due = time.monotonic() + interval
        while interval > 0:
            next_look = min(due, self._reclaim_due or due)
            woke = wake.wait(max(0.0, next_look - time.monotonic()))
            woke = woke or bool(self._reclaim_due and time.monotonic() >= self._reclaim_due)
            if event.is_set():
                return
            if woke:
                wake.clear()
                try:
                    self._reclaim_if_over_limit()
                except Exception:  # noqa: BLE001 腾不出地方不影响继续留版，下次再试
                    logging.getLogger(__name__).warning("vault reclaim failed", exc_info=True)
            if time.monotonic() >= due:
                self.run_vault_maintenance()
                due = time.monotonic() + interval

    def _stop_vault_maintenance(self) -> None:
        event = self._vault_maintenance_stop
        event.set()
        self._vault_maintenance_wake.set()   # 正在等下一次维护的线程立刻醒来退出
        thread = self._vault_maintenance_thread
        self._vault_maintenance_thread = None
        if thread is not None and thread.is_alive():
            thread.join(timeout=2)

    def run_vault_maintenance(self) -> dict:
        with self._vault_maintenance_lock:
            return self._run_vault_maintenance_serialized()

    def _run_vault_maintenance_serialized(self) -> dict:
        """Run cheap integrity checks every start and throttle heavy GC weekly."""
        try:
            with self._lock:
                last_success_raw = store.get_meta(
                    self._conn,
                    "vault_heavy_maintenance_last_success",
                    "0",
                )
            try:
                last_success = float(last_success_raw or 0)
            except (TypeError, ValueError):
                last_success = 0.0
            now = _now()
            heavy_due = (
                self._vault_heavy_maintenance_interval_sec <= 0
                or now - last_success >= self._vault_heavy_maintenance_interval_sec
            )
            migration = (
                vault.migrate_legacy_objects()
                if heavy_due
                else {
                    "skipped": True,
                    "reason": "interval",
                    "last_success": last_success,
                }
            )
            with self._lock:
                hash_backfill = vault.backfill_content_hashes(self._conn)

            # The integrity walk is read-only and can take noticeable time on
            # large vaults. Run it on a separate snapshot connection so normal
            # save events are never blocked behind diagnostics.
            # 快速体检要把每个版本的 manifest 读一遍、full 版逐个解析哈希（真库每次约 1.5 s
            # CPU 加一轮读盘）。原来每次启动都做；改为每天最多一次，重维护到期时照做。
            # 新版本在留底时已自检过，库的健康状态不会因为没体检而变差。
            with self._lock:
                last_audit_raw = store.get_meta(self._conn, "vault_quick_audit_last_success", "0")
            try:
                last_audit = float(last_audit_raw or 0)
            except (TypeError, ValueError):
                last_audit = 0.0
            with self._lock:
                # 库里还有被隔离的版本就每次都体检（不节流），直到它们恢复健康
                unhealthy = int(self._conn.execute(
                    "SELECT COUNT(*) FROM versions WHERE COALESCE(health,'ok')<>'ok'"
                ).fetchone()[0])
                saved_audit_raw = store.get_meta(self._conn, "vault_quick_audit_last_result", "")
            try:
                saved_audit = json.loads(saved_audit_raw) if saved_audit_raw else None
            except ValueError:
                saved_audit = None
            audit_due = (
                heavy_due
                or unhealthy > 0
                or not isinstance(saved_audit, dict)
                or self._vault_quick_audit_interval_sec <= 0
                or now - last_audit >= self._vault_quick_audit_interval_sec
            )
            if audit_due:
                audit = self.audit_repository(deep=False)
                if audit.get("ok"):
                    # 只有体检通过才开始节流；查出问题下次启动继续复检
                    summary = {k: v for k, v in audit.items()
                               if isinstance(v, (bool, int, float, str))}
                    with self._lock:
                        store.set_meta(self._conn, "vault_quick_audit_last_success", str(now))
                        store.set_meta(self._conn, "vault_quick_audit_last_result",
                                       json.dumps(summary, ensure_ascii=False))
                        self._conn.commit()
            else:
                # 沿用上次（已持久化的）通过结论：诊断行照常显示 ok 与版本数，只标注本次跳过
                audit = dict(saved_audit)
                audit.update(skipped=True, reason="interval", last_success=last_audit)

            # 锁外先把两件慢的只读活干完（原本它们都在锁内，生产库上合计约 10 秒，
            # 期间 watcher 的留底快照全部排队）：
            #   1) 幽灵探测要对上千条登记路径做 os.path.exists；而且此前 mark 与
            #      reap 各自跑了一遍，等于白探两次。这里只探一次，分给两边用。
            #   2) 版本库体积是整目录遍历（真实 3.4GB 库约 2 秒）。
            # 探测结果可能在进锁前变旧：reap 在真正删除前会逐个复核路径是否复活。
            ghost_probe = None
            if heavy_due:
                probe_conn = None
                try:
                    probe_conn = store.connect(self._db_path)
                    ghost_probe = vault.list_ghost_docs(probe_conn)
                except Exception:  # noqa: BLE001 探测失败就退回锁内自己探
                    ghost_probe = None
                finally:
                    if probe_conn is not None:
                        probe_conn.close()

            if heavy_due:
                self._drop_duplicates_over_limit()
                stale_dirs: list[str] = []
                with self._lock:
                    # 幽灵收割带宽限期：先补记本轮新观察到的缺失，再收割已到期的。
                    ghosts_marked = vault.mark_ghost_docs_seen(
                        self._conn, ghosts=ghost_probe
                    )
                    ghosts = vault.reap_ghost_docs(
                        self._conn,
                        dry_run=False,
                        min_missing_sec=self._ghost_grace_sec,
                        # 复用同一份探测：其中 missing_since 是「本轮 mark 之前」的
                        # 值，本轮刚补记的文档在这里仍是 0 → 被宽限过滤挡下，
                        # 与旧实现（mark 之后再探一次）的结论一致，且更保守。
                        ghosts=ghost_probe,
                        doc_dirs=stale_dirs,
                    )
                garbage = self._sweep_garbage(stale_dirs)
                measured = self._measure_unlocked()
            with self._lock:
                if heavy_due:
                    # Budget includes the DB and preserved migration material;
                    # weekly maintenance and immediate settings use one policy.
                    budget = self._apply_storage_limit_locked(measured=measured)['budget']
                    # 删行之后回收库文件本身：FTS 合并 + 条件 VACUUM + WAL 截断。
                    db_hygiene = vault.maintain_db(self._conn)
                    self._storage_estimate = None
                else:
                    ghosts_marked = 0
                    ghosts = {
                        "skipped": True,
                        "reason": "interval",
                        "last_success": last_success,
                    }
                    budget = dict(ghosts)
                    garbage = dict(ghosts)
                    db_hygiene = dict(ghosts)

                def _step_clean(step: dict) -> bool:
                    return (
                        not bool(step.get("aborted", False))
                        and int(step.get("errors", 0) or 0) == 0
                    )

                heavy_ok = (
                    heavy_due
                    and _step_clean(migration)
                    and _step_clean(hash_backfill)
                    and _step_clean(garbage)
                    and _step_clean(ghosts.get("gc") or {})
                    and _step_clean(budget.get("gc") or {})
                    and not str(db_hygiene.get("error") or "")
                )
                if heavy_ok:
                    store.set_meta(
                        self._conn,
                        "vault_heavy_maintenance_last_success",
                        str(now),
                    )
                    self._conn.commit()
            result = {
                "migration": migration,
                "hash_backfill": hash_backfill,
                "audit": audit,
                "ghosts_marked": ghosts_marked,
                "ghosts": ghosts,
                "budget": budget,
                "garbage": garbage,
                "db_hygiene": db_hygiene,
                "heavy_due": heavy_due,
            }
            self._vault_maintenance_result = result
            self._vault_maintenance_error = ""
            return result
        except Exception as exc:  # noqa: BLE001
            self._vault_maintenance_error = f"{type(exc).__name__}: {exc}"
            logging.getLogger(__name__).warning("vault maintenance failed", exc_info=True)
            return {"migration": {}, "garbage": {"aborted": True}}

    def _audit_repository_locked(self, *, deep: bool) -> dict:
        result = vault.audit_repository(self._conn, deep=deep)
        self._persist_audit_health_locked(result)
        return result

    def _persist_audit_health_locked(self, result: dict) -> None:
        if result.get("deep", False):
            self._conn.execute(
                "UPDATE versions SET health='ok', health_error='' WHERE health<>'ok'"
            )
        else:
            # A quick manifest check cannot disprove byte corruption found by
            # a prior deep hash pass. Preserve those quarantines until another
            # deep pass verifies the object pool.
            self._conn.execute(
                """UPDATE versions SET health='ok', health_error=''
                   WHERE health<>'ok' AND health_error NOT LIKE 'deep:%'"""
            )
        for version_id, error in (result.get("invalid_versions") or {}).items():
            store.set_version_health(
                self._conn,
                str(version_id),
                "invalid",
                str(error),
            )
        self._conn.commit()
        quarantined = int(self._conn.execute(
            "SELECT COUNT(*) FROM versions WHERE health<>'ok'"
        ).fetchone()[0])
        result["quarantined_versions"] = quarantined
        result["ok"] = bool(result.get("ok", False)) and quarantined == 0

    def audit_repository(self, *, deep: bool = False) -> dict:
        with self._vault_maintenance_lock:
            return self._audit_repository_serialized(deep=deep)

    def _audit_repository_serialized(self, *, deep: bool = False) -> dict:
        """Run a user-requested quick or deep vault integrity check."""
        if self._db_path is None:
            with self._lock:
                result = self._audit_repository_locked(deep=deep)
        else:
            conn = store.connect(self._db_path)
            try:
                conn.isolation_level = None
                result = vault.audit_repository(conn, deep=deep)
            finally:
                conn.close()
            with self._lock:
                self._persist_audit_health_locked(result)
        with self._lock:
            current = dict(self._vault_maintenance_result)
            current["audit"] = result
            self._vault_maintenance_result = current
        return result

    def _start_watcher(self) -> None:
        self._stop_watcher()
        from .watcher import VaultWatcher, default_watch_paths
        self._watcher = VaultWatcher(
            list(self._index_roots) or default_watch_paths(),
            self.document_saved,
            self.move_path,
            self._on_content_saved,
            self.mark_deleted,
            on_opened=self.document_opened,
        )
        self._watcher.start()

    def _stop_watcher(self) -> None:
        if self._watcher is not None:
            self._watcher.stop()
            self._watcher = None

    def stop(self) -> None:
        self._preview_closing = True
        self._sessions.stop()
        self._stop_watcher()
        self._stop_vault_maintenance()
        if self._preview_deck[1] or self._preview_session:
            self.release_previews()

    def diagnostic_lines(self) -> list[str]:
        maintenance_alive = (
            self._vault_maintenance_thread is not None
            and self._vault_maintenance_thread.is_alive()
        )
        migration = self._vault_maintenance_result.get("migration") or {}
        hash_backfill = self._vault_maintenance_result.get("hash_backfill") or {}
        audit = self._vault_maintenance_result.get("audit") or {}
        garbage = self._vault_maintenance_result.get("garbage") or {}
        return [
            "version_snapshots: "
            f"failures={self._snapshot_failures} "
            f"last_error={self._snapshot_last_error or '-'}",
            f"version_retention: keep_per_doc={self._keep_per_doc or 'unlimited'}",
            "vault_fsck: "
            f"ok={bool(audit.get('ok', False))} "
            f"deep={bool(audit.get('deep', False))} "
            f"versions={int(audit.get('versions_checked', 0) or 0)} "
            f"invalid={int(audit.get('quarantined_versions', audit.get('invalid_count', 0)) or 0)} "
            f"missing={int(audit.get('missing_objects', 0) or 0)} "
            f"hash_errors={int(audit.get('hash_errors', 0) or 0)}",
            "vault_hashes: "
            f"updated={int(hash_backfill.get('updated', 0) or 0)} "
            f"errors={int(hash_backfill.get('errors', 0) or 0)}",
            "vault_maintenance: "
            f"enabled={self._vault_maintenance_enabled} alive={maintenance_alive} "
            f"heavy_due={bool(self._vault_maintenance_result.get('heavy_due', False))} "
            f"migrated={int(migration.get('migrated', 0) or 0)} "
            f"duplicates={int(migration.get('duplicates', 0) or 0)} "
            f"migration_errors={int(migration.get('errors', 0) or 0)} "
            f"gc_aborted={bool(garbage.get('aborted', False))} "
            f"gc_skipped={bool(garbage.get('skipped', False))} "
            f"gc_objects={int(garbage.get('objects_removed', 0) or 0)} "
            f"gc_temp_objects={int(garbage.get('temp_objects_removed', 0) or 0)} "
            f"ghosts_marked={int(self._vault_maintenance_result.get('ghosts_marked', 0) or 0)} "
            f"ghosts_reaped={int((self._vault_maintenance_result.get('ghosts') or {}).get('ghost_docs', 0) or 0)} "
            f"budget_evicted={int((self._vault_maintenance_result.get('budget') or {}).get('evicted_versions', 0) or 0)} "
            f"db_vacuumed={bool((self._vault_maintenance_result.get('db_hygiene') or {}).get('vacuumed', False))} "
            f"error={self._vault_maintenance_error or '-'}",
        ]
