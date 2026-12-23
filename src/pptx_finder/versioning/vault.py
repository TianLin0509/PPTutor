"""版本库：快照 / 列版本 / 重组恢复 / 导出。

按页（part）去重存储：pptx 是 zip，逐 part 内容寻址存进全局对象池，跨文档重复也只存一份；
每版只记一份 manifest（name→hash 列表）。改几个字只新增变化的 part，大幅省空间。
重组后做保真自检；万一失败，该版回退为完整拷贝（mode=full），保证一定能恢复。
"""
from __future__ import annotations

import datetime
import gzip
import threading
from collections import OrderedDict
from contextlib import contextmanager
from contextvars import ContextVar
import json
import logging
import os
import re
import shutil
import sqlite3
import stat
import tempfile
import time
import zipfile
import zlib
from pathlib import Path

import xxhash

from ..config import data_dir, ext_path
from ..parser import parse_pptx
from ..text_tokenize import tokenize
from . import store

log = logging.getLogger(__name__)

_OBJECT_HASH_RE = re.compile(r"^[0-9a-f]{16}$")
_GLOBAL_OBJECTS_DIRNAME = "_objects"
# 「这个对象路径已按内容哈希验过」的缓存：省掉重复读盘重算哈希。
# 必须有上限——它是模块级全局，托盘常驻数周只增不减；一次深度体检 / GC 会把
# 对象池里每一个对象都塞进来，生产库实测对象池 48,775 个文件，等于白扛几 MB
# 常驻内存且永不释放。用 OrderedDict 当 LRU：超上限就淘汰最久未用的，
# 淘汰只损失一次重新哈希，不影响正确性。
_VERIFIED_OBJECT_CAP = 4096
_VERIFIED_OBJECT_PATHS: OrderedDict[str, tuple | None] = OrderedDict()
_VERIFIED_LOCK = threading.Lock()
_VAULT_MIGRATION_LOCK = threading.RLock()
_OBJECT_GROWTH = ContextVar('vault_object_growth', default=None)
_STABLE_COPY_RETRY_DELAYS_SEC = (0.15, 0.4, 0.9)
_STREAM_CHUNK_BYTES = 1 << 20

# 对象池压缩存储（2026-08-28 加）。设计约束：只加不改。
#   · 对象文件名永远是「未压缩内容」的 xxh64 —— manifest、去重、GC 引用集、
#     深度体检的口径一个字都没变，压缩件只是多了个 .z 后缀的存放形态。
#   · 存量对象一个不动：读取按 <hash> → <hash>.z → 旧的每文档池顺序解析，
#     已经存在的原始件永远命中第一条，既不重写也不迁移。
#   · 只压 .xml / .rels 这类文本 part。真机抽样 600 个：11.6 MB → 1.3 MB（11%），
#     而媒体 part 本身已是 PNG/JPEG，压了也只是白烧 CPU。
#   · 上限 8 MB：超过就放弃压缩，不为一个 300 MB 媒体 part 在内存里攒压缩缓冲。
#   · 压完必须解压回来逐字节比对才允许落盘；对不上就退回存原始件。
#   · 小 part 走内存路径，只落一次盘。先写原始件再写压缩件的话，一份稿子几百个
#     xml/rels 等于把留底写盘次数翻倍——真稿实测会让 12 份稿从 12.6 s 涨到 16.4 s。
_OBJECT_Z_SUFFIX = ".z"
_COMPRESS_PART_SUFFIXES = (".xml", ".rels")
_COMPRESS_MAX_BYTES = 8 << 20
_COMPRESS_MIN_GAIN = 0.75
_COMPRESS_LEVEL = 6


def _object_signature(key: str) -> tuple | None:
    try:
        st = os.stat(key)
    except OSError:
        return None
    return (int(st.st_size), int(st.st_mtime_ns), int(getattr(st, "st_ino", 0) or 0))


def _verified_mark(key: str) -> None:
    """记下「这个对象文件此刻的内容已核对过」，连同它的大小/修改时间/文件编号。

    2026-12-09 评审：原来只记路径，对象被杀软、同步软件原地改写或截断后，进程内
    仍会一直当它是好的。带上文件签名后，只要文件被动过就会重新算哈希。
    """
    signature = _object_signature(key)
    with _VERIFIED_LOCK:
        _VERIFIED_OBJECT_PATHS.pop(key, None)
        _VERIFIED_OBJECT_PATHS[key] = signature
        while len(_VERIFIED_OBJECT_PATHS) > _VERIFIED_OBJECT_CAP:
            _VERIFIED_OBJECT_PATHS.popitem(last=False)


def _verified_hit(key: str) -> bool:
    with _VERIFIED_LOCK:
        if key not in _VERIFIED_OBJECT_PATHS:
            return False
        recorded = _VERIFIED_OBJECT_PATHS[key]
    if recorded is None or _object_signature(key) != recorded:
        _verified_forget(key)
        return False
    with _VERIFIED_LOCK:
        if key in _VERIFIED_OBJECT_PATHS:
            _VERIFIED_OBJECT_PATHS.move_to_end(key)
    return True


def _verified_forget(key: str) -> None:
    with _VERIFIED_LOCK:
        _VERIFIED_OBJECT_PATHS.pop(key, None)


class SnapshotSourceError(OSError):
    """The source could not be captured as one coherent point-in-time file."""


class SnapshotSourceChangedError(SnapshotSourceError):
    """The source changed while it was being copied."""


class VaultCapacityError(SnapshotSourceError):
    """Capacity rejected this save; existing recovery points are untouched."""


@contextmanager
def track_object_growth():
    """Count only newly installed physical bytes, retaining all hash semantics."""
    result = {'bytes': 0, 'unknown': False}
    token = _OBJECT_GROWTH.set(result)
    try:
        yield result
    finally:
        _OBJECT_GROWTH.reset(token)


def _object_size_before_install(path):
    result = _OBJECT_GROWTH.get()
    if result is None:
        return None
    try:
        return path.stat().st_size
    except FileNotFoundError:
        return 0
    except OSError:
        result['unknown'] = True
        return 0


def _note_object_install(previous_size, size):
    if previous_size is not None:
        _OBJECT_GROWTH.get()['bytes'] += max(0, size - previous_size)


class InvalidSnapshotError(SnapshotSourceError):
    """The stable source is not a parseable PPTX recovery point."""


#: vault_dir() 的结果缓存：(数据目录, 版本库位置修订号, ui.json 大小与修改时间) -> 路径。
#: 存一个对象要问好几次「版本库在哪」，原来每次都读 ui.json 并 mkdir 两层（2026-12-09
#: 实测一次启动维护问了 4356 次、约 1 s）。设置一改（文件变了或修订号变了）立即失效。
_VAULT_DIR_CACHE: tuple[tuple, Path] | None = None


def _vault_dir_key() -> tuple:
    from ..config import data_dir_path, ui_settings_generation, version_vault_revision

    base = data_dir_path()
    try:
        st = os.stat(base / "ui.json")
        ui = (int(st.st_size), int(st.st_mtime_ns), int(getattr(st, "st_ino", 0) or 0))
    except OSError:
        ui = None
    return (str(base), version_vault_revision(), ui_settings_generation(), ui)


def vault_dir() -> Path:
    global _VAULT_DIR_CACHE
    from ..config import get_version_vault_dir

    key = _vault_dir_key()
    cached = _VAULT_DIR_CACHE
    if cached is not None and cached[0] == key and os.path.isdir(cached[1]):
        return cached[1]
    override = get_version_vault_dir()
    p = Path(override) if override else data_dir() / "vault"
    p.mkdir(parents=True, exist_ok=True)
    _VAULT_DIR_CACHE = (key, p)
    return p


def db_path() -> Path:
    return vault_dir() / "versions.db"


def doc_id_for(path: str) -> str:
    norm = os.path.normcase(os.path.abspath(path))
    return xxhash.xxh64(norm.encode("utf-8")).hexdigest()


def _doc_dir(doc_id: str) -> Path:
    d = vault_dir() / doc_id
    (d / "versions").mkdir(parents=True, exist_ok=True)
    (d / "objects").mkdir(parents=True, exist_ok=True)
    return d


def _objects_dir(doc_id: str) -> Path:
    """Legacy per-document object directory (kept for read compatibility)."""
    return _doc_dir(doc_id) / "objects"


def _global_objects_dir() -> Path:
    """Shared content-addressed pool used by all documents."""
    p = vault_dir() / _GLOBAL_OBJECTS_DIRNAME
    p.mkdir(parents=True, exist_ok=True)
    return p


def _hash_path(path: Path) -> str:
    h = xxhash.xxh64()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def _is_packed(path: Path) -> bool:
    return path.name.endswith(_OBJECT_Z_SUFFIX)


def _object_hash_of(path: Path) -> str:
    """对象文件名 → 内容哈希；不是对象（.object-* 暂存、杂项）返回空串。"""
    name = path.name
    if name.endswith(_OBJECT_Z_SUFFIX):
        name = name[: -len(_OBJECT_Z_SUFFIX)]
    return name if _OBJECT_HASH_RE.fullmatch(name) else ""


@contextmanager
def _open_object(path: Path):
    """打开一个对象，压缩件透明解压——调用方拿到的永远是未压缩内容流。"""
    with path.open("rb") as raw:
        if _is_packed(path):
            with gzip.GzipFile(fileobj=raw, mode="rb") as stream:
                yield stream
        else:
            yield raw


def _hash_object_file(path: Path) -> str:
    """对象的内容哈希：压缩件先解压再算，与「文件名 = 未压缩内容哈希」口径一致。"""
    if not _is_packed(path):
        return _hash_path(path)
    h = xxhash.xxh64()
    with _open_object(path) as stream:
        for chunk in iter(lambda: stream.read(_STREAM_CHUNK_BYTES), b""):
            h.update(chunk)
    return h.hexdigest()


_LOCK_RETRY_DELAYS_SEC = (0.05, 0.15, 0.3)
#: 内容为空的零件（xxh64 of b""）：合法对象就是 0 字节
_EMPTY_OBJECT_HASH = "ef46db3751d8e999"
#: 最小 gzip 流（10 字节头 + 8 字节尾）；比这还短的压缩件必然是坏的
_MIN_PACKED_BYTES = 18


def _replace_with_retry(src: str, dest) -> None:
    """os.replace；杀软/索引器刚好短暂锁住目标时退避重试，几百毫秒内仍不行才报错。"""
    for delay in (*_LOCK_RETRY_DELAYS_SEC, None):
        try:
            os.replace(src, dest)
            return
        except PermissionError:
            if delay is None:
                raise
            time.sleep(delay)


def _unlink_with_retry(path) -> None:
    """删除一个库内文件：只读位（旧版 full 兜底件会带上）先清掉，短暂占用退避重试。"""
    for delay in (*_LOCK_RETRY_DELAYS_SEC, None):
        try:
            os.unlink(path)
            return
        except FileNotFoundError:
            return
        except PermissionError:
            try:
                os.chmod(path, stat.S_IWRITE | stat.S_IREAD)
            except OSError:
                pass
            if delay is None:
                raise
            time.sleep(delay)


def _scan_global_objects() -> tuple[dict[str, Path], dict[str, list[Path]]]:
    """列对象池：(恢复时实际读取的那一份, 每个哈希的全部形态)。

    活跃件与 _object_path 同一优先级（原始件优先于 .z）。原来用 iterdir 建字典，
    同一哈希两种形态并存时谁后列出谁赢——深度体检可能去验没人读的那份，GC 只删一份。
    """
    active: dict[str, Path] = {}
    forms: dict[str, list[Path]] = {}
    objects = _global_objects_dir()
    # scandir 列目录时就知道是不是文件；几十万个对象逐个再 stat 一遍要多花好几倍时间
    with os.scandir(objects) as entries:
        names = [entry.name for entry in entries if entry.is_file()]
    for name in names:
        path = objects / name
        object_hash = _object_hash_of(path)
        if not object_hash:
            continue
        forms.setdefault(object_hash, []).append(path)
        if not _is_packed(path) or object_hash not in active:
            active[object_hash] = path
    return active, forms


def _object_size_plausible(path: Path, object_hash: str) -> bool:
    """不读内容、只看大小就能判死的坏对象（被截成 0 字节等）。"""
    try:
        size = path.stat().st_size
    except OSError:
        return False
    if _is_packed(path):
        return size >= _MIN_PACKED_BYTES
    return size > 0 or object_hash == _EMPTY_OBJECT_HASH


def _object_path(doc_id: str, object_hash: str) -> Path:
    """Resolve new global objects first, then the legacy per-document pool.

    原始件优先于压缩件：升级前存下的对象一律走第一条分支，行为与旧版逐字节相同。
    """
    objects = _global_objects_dir()
    shared = objects / object_hash
    if shared.exists():
        return shared
    packed = objects / (object_hash + _OBJECT_Z_SUFFIX)
    if packed.exists():
        return packed
    return vault_dir() / doc_id / "objects" / object_hash


def _object_is_valid(path: Path, object_hash: str) -> bool:
    key = str(path)
    if not path.exists():
        _verified_forget(key)
        return False
    if _verified_hit(key):
        return True
    try:
        if _hash_object_file(path) != object_hash:
            return False
    except (gzip.BadGzipFile, EOFError, zlib.error):
        # 压缩件被截断或损坏＝这个对象不可用。其余 OSError 照旧向上抛：
        # 「文件被占用」和「内容坏了」是两回事，不能混成同一个结论。
        return False
    _verified_mark(key)
    return True


def _compressible_part(part_name: str) -> bool:
    return part_name.casefold().endswith(_COMPRESS_PART_SUFFIXES)


class _HeadThenStream:
    """把已经读进内存的开头接回原流：给「先探一段再决定怎么存」用。"""

    def __init__(self, head: bytes, rest) -> None:
        self._head = head
        self._rest = rest

    def read(self, n: int = -1) -> bytes:
        if self._head:
            if n is None or n < 0 or n >= len(self._head):
                out, self._head = self._head, b""
                return out
            out, self._head = self._head[:n], self._head[n:]
            return out
        return self._rest.read(n)


def _existing_object(objects: Path, object_hash: str) -> bool:
    """池里已经有这个内容了吗？两种形态都认。

    升级前存下的原始件必须原地复用，绝不能被重写成压缩件——
    「存量零件一个不动」这条承诺就落在这里。
    """
    batch = _PARALLEL_INSTALLS.get()
    if batch is not None and (object_hash in batch.pending
                              or object_hash + _OBJECT_Z_SUFFIX in batch.pending):
        return True   # 本次留底里刚写过、正在刷盘的同一内容（同一稿子里重复的零件）
    # 与 _object_path（恢复时实际读取的那一份）同一优先级：原始件只要存在就只认它——
    # 坏掉的原始件不能被一份好的压缩件「代为证明」，否则恢复时读到的仍是坏件。
    raw = objects / object_hash
    if raw.exists():
        return _object_is_valid(raw, object_hash)
    return _object_is_valid(objects / (object_hash + _OBJECT_Z_SUFFIX), object_hash)


def _pack(data: bytes) -> bytes | None:
    """试压一段文本 part；省得不够多就返回 None（按原始件存）。

    产出 gzip 流（zlib + 16 位 wbits），mtime 恒为 0，同样的输入永远得到同样的
    字节——对内容寻址的存储来说，可复现比省那十几字节的头部重要。
    """
    co = zlib.compressobj(_COMPRESS_LEVEL, zlib.DEFLATED, 16 + zlib.MAX_WBITS)
    blob = co.compress(data) + co.flush()
    if not data or len(blob) > len(data) * _COMPRESS_MIN_GAIN:
        return None
    return blob


class _ParallelInstalls:
    """一次留底里新写入的小对象：刷盘 + 原子改名并行做，退出前全部等齐。

    一份新稿常有上千个 xml 零件，原来逐个「写 → fsync → 改名」串行，真机上一次 fsync
    约 10 ms，1430 个零件的稿子首次留底光刷盘就 13 s（2026-12-09 实测）。刷盘本身会释放
    GIL，多个文件并行刷能让磁盘队列合并。保证不变：每个对象仍是「完整写入并刷盘后才改名
    成正式文件名」，本次留底的 manifest 要等这里全部完成（含失败即抛出）后才写。
    """

    _WORKERS = 8
    #: 在途（已交给线程、还没落盘）的对象上限：每个都在内存里拿着一份内容
    _MAX_IN_FLIGHT = 16

    def __init__(self) -> None:
        from concurrent.futures import ThreadPoolExecutor

        self._pool = ThreadPoolExecutor(max_workers=self._WORKERS,
                                        thread_name_prefix="PptDoctor-VaultFsync")
        self._slots = threading.BoundedSemaphore(self._MAX_IN_FLIGHT)
        self._jobs: list = []
        self.pending: set[str] = set()     # 已提交、尚未改名的正式文件名

    def submit(self, objects: Path, filename: str, data: bytes) -> None:
        dest = objects / filename
        previous_size = _object_size_before_install(dest)
        self.pending.add(filename)
        self._slots.acquire()
        try:
            future = self._pool.submit(self._install, objects, dest, data)
        except BaseException:
            self._slots.release()
            raise
        self._jobs.append((future, dest, previous_size, len(data)))

    def _install(self, objects: Path, dest: Path, data: bytes) -> None:
        try:
            _write_fsync_replace(objects, dest, data)
        finally:
            self._slots.release()

    def finish(self) -> None:
        error: BaseException | None = None
        jobs, self._jobs = self._jobs, []
        try:
            for future, dest, previous_size, size in jobs:
                try:
                    future.result()
                except BaseException as exc:  # noqa: BLE001 全部等完再抛第一个
                    error = error or exc
                    continue
                _note_object_install(previous_size, size)
                _verified_mark(str(dest))
        finally:
            self._pool.shutdown(wait=True)
            self.pending.clear()
        if error is not None:
            raise error


_PARALLEL_INSTALLS: ContextVar = ContextVar("vault_parallel_installs", default=None)


def _write_fsync_replace(objects: Path, dest: Path, data: bytes) -> None:
    """临时文件 → 写入 → fsync → 关闭 → 原子改名，全程同一个句柄。

    原来写完先关、再由刷盘线程 open("rb+") 重开：杀软在两次打开之间加的只读锁
    会让重开失败，整版退成 full 还留下 .object-* 暂存（Antigravity 12-09 复现）。
    """
    fd, tmp = tempfile.mkstemp(prefix=".object-", dir=objects)
    try:
        with os.fdopen(fd, "wb") as out:
            out.write(data)
            out.flush()
            os.fsync(out.fileno())
        _replace_with_retry(tmp, dest)
        tmp = ""
    finally:
        if tmp:
            try:
                _unlink_with_retry(tmp)
            except OSError:
                pass


@contextmanager
def _parallel_installs():
    batch = _ParallelInstalls()
    token = _PARALLEL_INSTALLS.set(batch)
    try:
        yield batch
        batch.finish()
    except BaseException:
        try:
            batch.finish()
        except BaseException:  # noqa: BLE001 原异常优先
            pass
        raise
    finally:
        _PARALLEL_INSTALLS.reset(token)


def _write_object_atomic(objects: Path, filename: str, data: bytes) -> None:
    """崩溃安全地落一个已内容寻址的小对象：临时文件 → fsync → 原子改名。"""
    batch = _PARALLEL_INSTALLS.get()
    if batch is not None:
        batch.submit(objects, filename, data)
        return
    dest = objects / filename
    previous_size = _object_size_before_install(dest)
    _write_fsync_replace(objects, dest, data)
    _note_object_install(previous_size, len(data))
    _verified_mark(str(dest))


def _install_small_object(objects: Path, data: bytes, *, packable: bool) -> str:
    """小 part 走内存路径：只写一次盘。

    文本 part 占了对象池里绝大多数的**个数**（一份稿子几百个 xml/rels，媒体只有几个）。
    如果先把原始件写盘、再写一份压缩件，等于把留底的写盘次数翻倍——真稿实测这会让
    12 份稿的首次留底从 12.6 s 涨到 16.4 s。所以压不压先在内存里定，定完只落一次盘。
    """
    object_hash = xxhash.xxh64(data).hexdigest()
    if _existing_object(objects, object_hash):
        return object_hash
    # 原始件存在但已损坏：直接用好内容覆盖它，不另写压缩件（否则坏原始件会一直挡在前面）
    blob = _pack(data) if packable and not (objects / object_hash).exists() else None
    if blob is not None:
        # 安全闸：解压回来必须与原文逐字节相同才允许存成压缩件。校验在内存里做，
        # 与原始件路径「边写边算哈希」是同一级别的保证，不额外读一次盘。
        try:
            if gzip.decompress(blob) != data:
                raise ValueError("packed bytes do not round-trip")
        except (gzip.BadGzipFile, EOFError, zlib.error, ValueError):
            log.warning("packed object failed round-trip check, storing raw instead",
                        exc_info=True)
            blob = None
    if blob is not None:
        _write_object_atomic(objects, object_hash + _OBJECT_Z_SUFFIX, blob)
    else:
        _write_object_atomic(objects, object_hash, data)
    return object_hash


def _install_object_stream(source, *, part_name: str = "") -> str:
    """Stream one ZIP part into the shared pool and return its content hash.

    Real decks often contain one 100-500 MB media part.  ``ZipFile.read`` plus
    ``Path.read_bytes`` used to materialize that whole part repeatedly during
    every save, creating large RSS spikes beside the user's PowerPoint process.
    The temporary object is content-addressed only after the streaming hash is
    known; installation remains crash-safe and idempotent.

    返回的哈希始终是未压缩内容的哈希，与是否落成压缩件无关。
    """
    objects = _global_objects_dir()
    if _compressible_part(part_name):
        # 多读一个字节就能分辨「正好等于上限」和「超过上限」
        head = source.read(_COMPRESS_MAX_BYTES + 1)
        if len(head) <= _COMPRESS_MAX_BYTES:
            return _install_small_object(objects, head, packable=True)
        # 罕见的巨型 xml：接回流式路径，绝不为它在内存里攒压缩缓冲
        source = _HeadThenStream(head, source)
    fd, tmp = tempfile.mkstemp(prefix=".object-", dir=objects)
    try:
        h = xxhash.xxh64()
        with os.fdopen(fd, "wb") as out:
            for chunk in iter(lambda: source.read(_STREAM_CHUNK_BYTES), b""):
                h.update(chunk)
                out.write(chunk)
            out.flush()
            os.fsync(out.fileno())
        object_hash = h.hexdigest()
        if _existing_object(objects, object_hash):
            return object_hash
        dest = objects / object_hash
        previous_size = _object_size_before_install(dest)
        size = os.stat(tmp).st_size
        os.replace(tmp, dest)
        _note_object_install(previous_size, size)
        _verified_mark(str(dest))
        return object_hash
    finally:
        try:
            os.unlink(tmp)
        except OSError:
            pass


def _install_object_file(src: Path, object_hash: str) -> tuple[Path, bool]:
    """Install a verified legacy object; return (destination, already_existed)."""
    dest = _global_objects_dir() / object_hash
    if _object_is_valid(dest, object_hash):
        return dest, True
    existed = dest.exists()
    try:
        os.link(src, dest)
        _verified_mark(str(dest))
        return dest, False
    except FileExistsError:
        if not _object_is_valid(dest, object_hash):
            _copy_object_file_verified(src, dest, object_hash)
        return dest, True
    except OSError:
        # Cross-volume vault moves cannot hard-link.  Never materialise a
        # 100-500 MB media object with ``read_bytes`` beside the user's live
        # PowerPoint process; stream, re-hash, fsync, then install atomically.
        _copy_object_file_verified(src, dest, object_hash)
        return dest, existed


def _copy_object_file_verified(src: Path, dest: Path, object_hash: str) -> None:
    """Crash-safe bounded-memory copy of one already-addressed object."""
    fd, tmp = tempfile.mkstemp(prefix=".object-", dir=dest.parent)
    try:
        digest = xxhash.xxh64()
        with src.open("rb") as source, os.fdopen(fd, "wb") as target:
            for chunk in iter(lambda: source.read(_STREAM_CHUNK_BYTES), b""):
                digest.update(chunk)
                target.write(chunk)
            target.flush()
            os.fsync(target.fileno())
        if digest.hexdigest() != object_hash:
            raise ValueError(f"legacy object changed during migration: {src}")
        os.replace(tmp, dest)
        _verified_mark(str(dest))
    finally:
        try:
            os.unlink(tmp)
        except OSError:
            pass


def _manifest_path(doc_id: str, version_id: str) -> Path:
    return _doc_dir(doc_id) / "versions" / f"{version_id}.json"


def version_file(doc_id: str, version_id: str) -> Path:
    """mode=full 回退时的完整 pptx 路径。"""
    return _doc_dir(doc_id) / "versions" / f"{version_id}.pptx"


def manifest_for(doc_id: str, version_id: str | None) -> dict:
    if not version_id:
        return {}
    mf = _manifest_path(doc_id, version_id)
    if not mf.exists():
        return {}
    try:
        return json.loads(mf.read_text(encoding="utf-8"))
    except Exception:  # noqa: BLE001
        return {}


def _part_bucket(name: str) -> str:
    n = name.lower()
    if n.startswith("ppt/slides/slide") and n.endswith(".xml"):
        return "slides"
    if n.startswith("ppt/notesslides/"):
        return "notes"
    if n.startswith("ppt/media/"):
        return "media"
    if n.startswith("ppt/charts/"):
        return "charts"
    if n.startswith("ppt/diagrams/"):
        return "diagrams"
    if n.startswith("ppt/theme/"):
        return "theme"
    if n.startswith("ppt/slidelayouts/") or n.startswith("ppt/slidemasters/"):
        return "layout"
    return "other"


def _raw_file_hash(path: str) -> str:
    h = xxhash.xxh64()
    with open(ext_path(path), "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def _package_content_hash_from_parts(parts: dict[str, str]) -> str:
    h = xxhash.xxh64()
    for name in sorted(parts):
        h.update(name.encode("utf-8"))
        h.update(b"\0")
        h.update(str(parts[name]).encode("ascii", errors="ignore"))
        h.update(b"\0")
    return f"pkg:{h.hexdigest()}"


def manifest_content_hash(doc_id: str, version_id: str | None) -> str:
    """Canonical content hash for a stored version manifest.

    The hash ignores ZIP metadata/compression and only depends on package part
    names plus part bytes, so rebuilding/exporting a version still matches the
    original logical PPTX content.
    """
    if not version_id:
        return ""
    mf = manifest_for(doc_id, version_id)
    parts = dict(mf.get("parts") or {})
    if parts:
        return _package_content_hash_from_parts(parts)
    # New full-fallback manifests carry the immutable hash captured from the
    # stable source.  Older manifests did not; callers that have the DB row pass
    # its hash explicitly to ``rebuild_to`` for the same protection.
    recorded = str(mf.get("content_hash") or "")
    if recorded.startswith(("pkg:", "file:")):
        return recorded
    full = version_file(doc_id, version_id)
    if full.exists():
        return file_hash(str(full))
    return ""


def _recovery_structure_available(doc_id: str, version_id: str | None) -> bool:
    """Cheap proof that one recovery point still has every required artifact.

    This intentionally does not re-hash object bytes; creation-time verification
    and deep fsck own that expensive job.  It closes the common self-healing
    hole where a manifest/object was deleted, but an unchanged live save was
    skipped solely because the DB content hash still matched.
    """
    if not version_id:
        return False
    manifest = manifest_for(doc_id, version_id)
    mode = manifest.get("mode")
    if mode == "full":
        full = version_file(doc_id, version_id)
        try:
            return full.is_file() and full.stat().st_size > 0
        except OSError:
            return False
    if mode != "dedup":
        return False
    names = manifest.get("names")
    parts = manifest.get("parts")
    if not isinstance(names, list) or not isinstance(parts, dict):
        return False
    if not all(isinstance(name, str) for name in names):
        return False
    if len(names) != len(set(names)) or set(names) != set(parts):
        return False
    for raw_hash in parts.values():
        object_hash = str(raw_hash)
        if not _OBJECT_HASH_RE.fullmatch(object_hash):
            return False
        path = _object_path(doc_id, object_hash)
        if not path.is_file() or not _object_size_plausible(path, object_hash):
            return False
    return True


#: 最近一次 file_hash 算出的各 part 哈希：(规范路径, 大小, 修改时间 ns) -> {part: hash}。
#: 留底时先对稳定副本算整包哈希、紧接着 _dedup_store 逐 part 入池——原来要把整个包
#: 再解压一遍重算同样的哈希。这里只记一份（就是刚算的那个临时副本），路径或大小/时间
#: 一变就作废，所以不会拿错文件的哈希。2026-12-09 实测 12 MB 稿编辑后留底省一整遍解压。
_LAST_PART_HASHES: tuple[tuple[str, int, int], dict[str, str]] | None = None
_LAST_PART_HASHES_LOCK = threading.Lock()
#: 当前线程正在用的稳定副本路径（规范化）。只有它的 part 哈希才会被记住和复用：
#: 稳定副本是 mkstemp 新建的唯一文件、之后不再被改写；直接拿用户原文件调用时一律不复用。
_STABLE_SOURCE: ContextVar = ContextVar("vault_stable_source", default=None)


def _part_hash_key(path: str) -> tuple[str, int, int] | None:
    try:
        st = os.stat(ext_path(path))
    except OSError:
        return None
    return (os.path.normcase(os.path.abspath(path)), int(st.st_size), int(st.st_mtime_ns))


def _remember_part_hashes(path: str, parts: dict[str, str]) -> None:
    global _LAST_PART_HASHES
    if _STABLE_SOURCE.get() != os.path.normcase(os.path.abspath(path)):
        return
    key = _part_hash_key(path)
    with _LAST_PART_HASHES_LOCK:
        _LAST_PART_HASHES = (key, dict(parts)) if key is not None else None


def _recall_part_hashes(path: str) -> dict[str, str] | None:
    if _STABLE_SOURCE.get() != os.path.normcase(os.path.abspath(path)):
        return None
    key = _part_hash_key(path)
    with _LAST_PART_HASHES_LOCK:
        cached = _LAST_PART_HASHES
    if key is None or cached is None or cached[0] != key:
        return None
    return dict(cached[1])


def file_hash(path: str) -> str:
    """Canonical PPTX content hash.

    ZIP containers can differ after export/rebuild even when every OpenXML part
    is identical. Hash the sorted package part map instead of raw bytes so copy
    branch detection survives harmless repackaging.
    """
    try:
        # 共享方式打开：读大稿子要几秒，这期间不能挡住 PowerPoint 存盘
        with _open_source_shared(ext_path(path)) as source, zipfile.ZipFile(source) as zf:
            parts: dict[str, str] = {}
            for info in zf.infolist():
                if info.is_dir():
                    continue
                part_hash = xxhash.xxh64()
                with zf.open(info) as f:
                    for chunk in iter(lambda: f.read(1 << 20), b""):
                        part_hash.update(chunk)
                parts[info.filename] = part_hash.hexdigest()
            _remember_part_hashes(path, parts)
            return _package_content_hash_from_parts(parts)
    except (OSError, zipfile.BadZipFile, zlib.error, EOFError, RuntimeError):
        return f"file:{_raw_file_hash(path)}"


def _file_hash(path: str) -> str:
    return file_hash(path)


def _new_vid() -> str:
    return datetime.datetime.now().strftime("%Y%m%d-%H%M%S-%f")


def _copy_source_shared(src: str, dst: str) -> None:
    """把用户文件拷成临时副本，拷的过程中不挡 PowerPoint 保存。

    shutil.copyfile 打开源文件时不带 FILE_SHARE_DELETE：大稿拷贝期间 PowerPoint
    「写临时文件 → 改名覆盖原文件」的安全保存会因为改名失败而报错。这里在 Windows
    上以「读/写/删除都共享」打开源文件；源文件被改名覆盖时句柄仍读旧内容，前后 stat
    不一致会被下面的稳定性检查发现并重拷。
    """
    if os.name != "nt":
        shutil.copyfile(src, dst)
        return
    with _open_source_shared(src) as fsrc, open(dst, "wb") as fdst:
        shutil.copyfileobj(fsrc, fdst, 1 << 20)


def _open_source_shared(src: str):
    """允许 PowerPoint 在读取期间通过改名完成保存。"""
    if os.name != "nt":
        return open(src, "rb")
    import ctypes
    import msvcrt
    from ctypes import wintypes

    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    create = kernel32.CreateFileW
    create.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, wintypes.LPVOID,
                       wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
    create.restype = wintypes.HANDLE
    handle = create(src, 0x80000000,                    # GENERIC_READ
                    0x1 | 0x2 | 0x4,                     # SHARE_READ | WRITE | DELETE
                    None, 3,                             # OPEN_EXISTING
                    0x80 | 0x08000000,                   # NORMAL | SEQUENTIAL_SCAN
                    None)
    if handle in (None, wintypes.HANDLE(-1).value):
        err = ctypes.get_last_error()
        raise OSError(0, ctypes.FormatError(err), src, err)
    try:
        fd = msvcrt.open_osfhandle(handle, os.O_RDONLY | getattr(os, "O_BINARY", 0))
    except OSError:
        kernel32.CloseHandle(wintypes.HANDLE(handle))
        raise
    return os.fdopen(fd, "rb")


@contextmanager
def stable_snapshot_source(path: str):
    """Yield one immutable temporary copy of ``path``.

    PowerPoint and sync clients can replace a package while a watcher callback
    is already running.  Hashing the live path and then opening it again can
    mix two saves.  We copy once, require source stat stability across that
    copy, and make every later snapshot stage read only the temporary file.
    """
    source = os.path.abspath(path)
    tmp_root = vault_dir() / "_tmp"
    tmp_root.mkdir(parents=True, exist_ok=True)
    last_error: Exception | None = None
    prepared = ""
    for attempt, delay in enumerate((0.0, *_STABLE_COPY_RETRY_DELAYS_SEC)):
        if delay:
            time.sleep(delay)
        fd, tmp = tempfile.mkstemp(prefix=".pptdoctor-snapshot-", suffix=".pptx", dir=str(tmp_root))
        os.close(fd)
        try:
            before = os.stat(ext_path(source))
            _copy_source_shared(ext_path(source), ext_path(tmp))
            # 不再 fsync 这份临时副本（2026-12-09）：它只在本次留底期间被读、用完即删，
            # 断电后也会被启动清扫删掉；强制刷盘只会让每次保存多一次整份物理写盘。
            # 需要持久化的（对象、manifest、full 兜底件）各自在落库时刷盘。
            after = os.stat(ext_path(source))
            copied_stat = os.stat(ext_path(tmp))
            stable = (
                before.st_size == after.st_size == copied_stat.st_size
                and before.st_mtime_ns == after.st_mtime_ns
            )
            if not stable:
                raise SnapshotSourceChangedError(source)
            prepared = tmp
            break
        except (OSError, SnapshotSourceChangedError) as exc:
            last_error = exc
            try:
                os.unlink(ext_path(tmp))
            except OSError:
                pass
            if attempt >= len(_STABLE_COPY_RETRY_DELAYS_SEC):
                break
    if not prepared:
        if isinstance(last_error, SnapshotSourceChangedError):
            raise last_error
        raise SnapshotSourceError(source) from last_error
    try:
        _stable_token = _STABLE_SOURCE.set(os.path.normcase(os.path.abspath(prepared)))
        try:
            yield prepared
        finally:
            _STABLE_SOURCE.reset(_stable_token)
    finally:
        _unlink_snapshot_tmp(prepared)


# 所有受管暂存前缀：留底副本 / 保真自检 / 版本预览 / 重组恢复（崩溃残留靠启动清扫回收）
_STALE_TMP_PREFIXES = (
    ".pptdoctor-snapshot-",
    ".pptdoctor-verify-",
    ".pptdoctor-preview-",
    ".pptdoctor-restore-",
)


def _unlink_snapshot_tmp(tmp: str) -> None:
    """删除留底暂存副本：杀软/索引器可能短暂锁定新写入的大文件，
    静默吞 OSError 会让 180MB 级暂存永久残留（实测同事 C 盘被此类文件堆爆）。"""
    for attempt in range(4):
        try:
            os.unlink(ext_path(tmp))
            return
        except OSError:
            if attempt == 3:
                log.warning("snapshot temp cleanup failed after retries: %s", tmp, exc_info=True)
            else:
                time.sleep(0.3 * (attempt + 1))


def sweep_stale_snapshot_temps(*, max_age_sec: float = 0.0, tempdir: str | None = None) -> int:
    """清扫残留的 .pptdoctor-* 暂存（%TEMP% 与版本库 _tmp），返回删除数。

    暂存文件只应存活于一次留底操作期间；进程被杀或删除失败都会永久残留，
    且此前没有任何清扫机制。启动时调用（max_age_sec=0）：此刻不可能有在途留底操作。
    """
    if tempdir is not None:
        roots = [Path(tempdir)]
    else:
        roots = [Path(tempfile.gettempdir())]
        try:
            roots.append(vault_dir() / "_tmp")  # 暂存已改为随版本库位置（可迁出 C 盘）
        except OSError:
            pass
    now = time.time()
    deleted = 0
    for root in roots:
        try:
            entries = list(root.iterdir())
        except OSError:
            continue
        for entry in entries:
            try:
                if not entry.name.startswith(_STALE_TMP_PREFIXES):
                    continue
                if max_age_sec > 0 and now - entry.stat().st_mtime < max_age_sec:
                    continue
                entry.unlink()
                deleted += 1
            except OSError:
                continue
    if deleted:
        log.info("swept %d stale snapshot temp files", deleted)
    return deleted


_PACKED_MEDIA = (".png", ".jpg", ".jpeg", ".gif", ".webp", ".wdp", ".mp4", ".m4v", ".mov", ".wmv", ".avi",
                 ".mp3", ".m4a", ".wma", ".xlsx", ".docx", ".pptx")


def _write_zip(
    dest: str, doc_id: str, names: list[str], parts: dict[str, str],
    *, compression: int = zipfile.ZIP_DEFLATED,
) -> None:
    """把对象池里的 part 重组成一个 pptx 包。

    compression 只影响产物体积与写入耗时，不影响「能否重组、能否解析」。
    恢复 / 导出走默认的 DEFLATE（产物要交回用户磁盘）；留底时的保真自检走
    ZIP_STORED——那个临时文件写完就删，为它把几十 MB 图片再压一遍纯属白烧 CPU。
    """
    with zipfile.ZipFile(dest, "w", compression) as z:
        now = time.localtime()[:6]
        for name in names:
            # 图片、视频自己就是压缩过的：再压一遍体积不变，250 MB 的稿子却要白等 10 秒
            entry = zipfile.ZipInfo(name, now)
            entry.compress_type = (
                zipfile.ZIP_STORED if name.lower().endswith(_PACKED_MEDIA) else compression)
            # Stream the object into the ZIP.  ``writestr(path.read_bytes())``
            # retained the largest media part in memory and could make a save of
            # a 300 MB deck contend with PowerPoint for hundreds of MB of RAM.
            with _open_object(_object_path(doc_id, parts[name])) as source:
                with z.open(entry, "w", force_zip64=True) as target:
                    shutil.copyfileobj(source, target, length=_STREAM_CHUNK_BYTES)


def _dedup_store(doc_id: str, path: str) -> tuple[list[str], dict[str, str]]:
    """解压 pptx，逐 part 内容寻址写入全局对象池。"""
    _doc_dir(doc_id)  # 保持每文档 manifest / full 目录结构与旧版本兼容
    names: list[str] = []
    parts: dict[str, str] = {}
    known = _recall_part_hashes(path) or {}
    objects = _global_objects_dir() if known else None
    with _parallel_installs(), zipfile.ZipFile(ext_path(path)) as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            name = info.filename
            h = known.get(name)
            if not (h and _OBJECT_HASH_RE.fullmatch(h) and _existing_object(objects, h)):
                # 新内容（或哈希未知）：照旧边流式写入边重算哈希，以写入时算出的为准
                with zf.open(info) as source:
                    h = _install_object_stream(source, part_name=name)
            names.append(name)
            parts[name] = h
    return names, parts


def migrate_legacy_objects() -> dict[str, int]:
    """Move per-document objects into the shared pool, safely and resumably.

    Each source is hash-verified before installation and removed only after the
    global copy verifies. Re-running after a crash is therefore idempotent.
    """
    result = {
        "scanned": 0,
        "migrated": 0,
        "duplicates": 0,
        "bytes_reclaimed": 0,
        "errors": 0,
    }
    root = vault_dir()
    for doc_dir in list(root.iterdir()):
        if not doc_dir.is_dir() or doc_dir.name == _GLOBAL_OBJECTS_DIRNAME:
            continue
        legacy = doc_dir / "objects"
        if not legacy.is_dir():
            continue
        for src in list(legacy.iterdir()):
            if not src.is_file() or not _OBJECT_HASH_RE.fullmatch(src.name):
                continue
            result["scanned"] += 1
            try:
                size = src.stat().st_size
                if _hash_path(src) != src.name:
                    result["errors"] += 1
                    continue
                dest, existed = _install_object_file(src, src.name)
                if not _object_is_valid(dest, src.name):
                    result["errors"] += 1
                    continue
                if existed:
                    result["duplicates"] += 1
                    result["bytes_reclaimed"] += size
                else:
                    result["migrated"] += 1
                src.unlink()
            except OSError:
                result["errors"] += 1
    return result


def backfill_content_hashes(conn) -> dict[str, int]:
    """Upgrade legacy raw ZIP hashes to canonical package hashes in place."""
    result = {"checked": 0, "updated": 0, "errors": 0}
    rows = conn.execute(
        "SELECT version_id, doc_id, content_hash FROM versions"
    ).fetchall()
    for row in rows:
        current = str(row["content_hash"] or "")
        if current.startswith(("pkg:", "file:")):
            continue
        result["checked"] += 1
        try:
            manifest = manifest_for(
                str(row["doc_id"]),
                str(row["version_id"]),
            )
            if current and manifest.get("mode") == "full":
                # Before canonical package hashes existed, full-fallback rows
                # stored the raw hash of the exact copied ZIP.  Unlike a dedup
                # rebuild, that full file has never been repacked, so the old
                # value remains a strong immutable checksum.  Validate it
                # *before* replacing it; otherwise a parseable corrupted file
                # would hash itself and be permanently blessed by backfill.
                full = version_file(
                    str(row["doc_id"]),
                    str(row["version_id"]),
                )
                if not full.is_file() or _raw_file_hash(str(full)) != current:
                    result["errors"] += 1
                    continue
            canonical = manifest_content_hash(
                str(row["doc_id"]),
                str(row["version_id"]),
            )
            if not canonical:
                result["errors"] += 1
                continue
            conn.execute(
                "UPDATE versions SET content_hash=? WHERE version_id=?",
                (canonical, row["version_id"]),
            )
            result["updated"] += 1
        except (OSError, ValueError, TypeError):
            result["errors"] += 1
    conn.commit()
    return result


def delete_version_artifacts(doc_id: str, version_id: str) -> None:
    """Remove non-shared files owned exclusively by a version DB row."""
    for path in (_manifest_path(doc_id, version_id), version_file(doc_id, version_id)):
        try:
            _unlink_with_retry(path)
        except OSError:
            pass


def _db_belongs_here(conn, home: Path | None = None) -> bool:
    """连着的数据库就是这个目录里的那一份。两边对不上时，活着的文件会全被看成没人用。"""
    file = next((str(row[2] or "") for row in conn.execute("PRAGMA database_list") if row[1] == "main"), "")
    if not file:
        return True                                   # 内存库，只有测试会用
    folder = os.path.dirname(os.path.realpath(file))
    return os.path.normcase(folder) == os.path.normcase(os.path.realpath(home or vault_dir()))


class GarbageSweep:
    """已经确认没人用的文件，分小批删。

    一次清理可能要删十几万个小文件，全程占着库锁的话，用户这几分钟里存盘都留不了版。
    所以找的时候占锁一次找完，删的时候每批只占一小会儿。两批之间可能有新版本写进来，
    它如果正好用到名单上的零件会直接复用、不再重写——每批开删前先把新版本用到的零件
    从名单里划掉。中途退出也没关系：剩下的仍是无主文件，下次回收会再找到。
    """

    def __init__(self, conn) -> None:
        self.root = vault_dir()
        self.known = {str(row[0]) for row in conn.execute("SELECT version_id FROM versions")}
        self.items: list[tuple[str, Path]] = []       # (计数项, 路径)，从尾部取
        self.doc_dirs: list[str] = []
        self.keep: set[str] = set()
        self.keep_files: set[Path] = set()
        self.errors = 0
        self.removed = 0

    def keep_version(self, doc_id: str, version_id: str) -> None:
        """这一版要留：它用到的零件和它自己的文件都不能动。"""
        versions = self.root / doc_id / "versions"
        self.keep_files.update((versions / f"{version_id}.json", versions / f"{version_id}.pptx"))
        self.keep |= _parts_of(self.root, doc_id, version_id)

    def step(self, conn, seconds: float) -> bool:
        """调用方持有库锁。返回 True 表示做完了（或情况不对，不该再删）。"""
        if vault_dir() != self.root or not _db_belongs_here(conn):
            return True                               # 库搬家了，名单作废
        for row in conn.execute("SELECT version_id, doc_id FROM versions").fetchall():
            version_id = str(row[0])
            if version_id in self.known:
                continue
            try:
                # 分析时它正写到一半的话，连它自己的清单都可能在名单上
                self.keep_version(str(row[1]), version_id)
            except (OSError, ValueError, TypeError, AttributeError):
                return True                           # 说不清新版本用了什么：宁可不删
            self.known.add(version_id)
        until = time.monotonic() + seconds
        while self.items or self.doc_dirs:
            if time.monotonic() >= until:
                return False
            if self.items:
                kind, path = self.items.pop()
                if path in self.keep_files or (
                        kind == "objects_removed" and _object_hash_of(path) in self.keep):
                    continue
                try:
                    _unlink_with_retry(path)
                    _verified_forget(str(path))
                    self.removed += 1
                except OSError:
                    self.errors += 1
                continue
            doc_id = self.doc_dirs.pop()
            if conn.execute("SELECT 1 FROM managed_docs WHERE doc_id=?", (doc_id,)).fetchone() is None:
                shutil.rmtree(self.root / doc_id, ignore_errors=True)
        return True


def collect_garbage(conn, *, dry_run: bool = True,
                    sweep: GarbageSweep | None = None,
                    without: set[str] = frozenset()) -> dict[str, int | bool]:
    """Delete only artifacts proven unreachable from every live DB version.

    Safety gate: one missing/invalid live manifest or referenced object aborts
    the entire mutation pass. An inconsistent vault is reported, never cleaned.

    给了 ``sweep`` 就只把该删的登记进去，由调用方分批删（见 GarbageSweep）；
    ``without`` 是即将删掉的版本，当它们已经不在。
    """
    result: dict[str, int | bool] = {
        "aborted": False,
        "errors": 0,
        "manifests_removed": 0,
        "full_files_removed": 0,
        "objects_removed": 0,
        "temp_objects_removed": 0,
        "bytes_reclaimed": 0,
    }
    home = vault_dir()
    if not _db_belongs_here(conn, home):
        log.error("vault database and directory do not match; nothing collected")
        return result | {"aborted": True, "errors": 1}
    # 崩溃残留的 .object-* 暂存永远不会被任何 manifest 引用：超过 1 小时直接清扫。
    # 独立于下面的结构安全门——恢复图不一致时中止 GC，但清残留总是安全的。
    now = time.time()
    for path in _global_objects_dir().iterdir():
        try:
            if not path.is_file() or not path.name.startswith(".object-"):
                continue
            if now - path.stat().st_mtime < 3600:
                continue  # 可能是在途写入（mkstemp 创建后随即 os.replace）
            size = path.stat().st_size
            if not dry_run:
                path.unlink()
            result["temp_objects_removed"] = int(result["temp_objects_removed"]) + 1
            result["bytes_reclaimed"] = int(result["bytes_reclaimed"]) + size
        except OSError:
            continue
    rows = conn.execute("SELECT version_id, doc_id FROM versions").fetchall()
    live_manifests = {
        (str(row["doc_id"]), str(row["version_id"])) for row in rows
    }
    live_manifests -= {(str(row["doc_id"]), str(row["version_id"])) for row in rows
                       if str(row["version_id"]) in without}
    referenced: set[str] = set()
    root = vault_dir()
    shared_by_hash, shared_forms = _scan_global_objects()

    missing_branch_bases = conn.execute(
        """SELECT COUNT(*)
           FROM doc_branches AS b
           LEFT JOIN versions AS v ON v.version_id=b.branched_from_version_id
           WHERE v.version_id IS NULL"""
    ).fetchone()[0]
    if missing_branch_bases:
        result["errors"] = int(result["errors"]) + int(missing_branch_bases)

    # First pass is read-only and validates the complete recovery graph.
    for row in rows:
        doc_id = str(row["doc_id"])
        version_id = str(row["version_id"])
        mf = vault_dir() / doc_id / "versions" / f"{version_id}.json"
        try:
            manifest = json.loads(mf.read_text(encoding="utf-8"))
            mode = manifest.get("mode")
            if mode == "dedup":
                parts = manifest.get("parts")
                names = manifest.get("names")
                if not isinstance(parts, dict) or not isinstance(names, list):
                    raise ValueError("dedup manifest has no parts map")
                if any(str(name) not in parts for name in names):
                    raise ValueError("manifest order references a missing part")
                for object_hash in parts.values():
                    object_hash = str(object_hash)
                    if not _OBJECT_HASH_RE.fullmatch(object_hash):
                        raise ValueError("invalid object hash")
                    if version_id not in without:
                        referenced.add(object_hash)
                    if (
                        object_hash not in shared_by_hash
                        and not (root / doc_id / "objects" / object_hash).is_file()
                    ):
                        raise FileNotFoundError(object_hash)
            elif mode == "full":
                full = vault_dir() / doc_id / "versions" / f"{version_id}.pptx"
                if not full.is_file():
                    raise FileNotFoundError(full)
            else:
                raise ValueError("invalid manifest mode")
        except (OSError, ValueError, TypeError, json.JSONDecodeError):
            result["errors"] = int(result["errors"]) + 1

    if result["errors"]:
        result["aborted"] = True
        return result

    orphan_manifests: list[Path] = []
    orphan_full: list[Path] = []
    legacy_objects: list[Path] = []
    for doc_dir in list(root.iterdir()):
        if not doc_dir.is_dir() or doc_dir.name == _GLOBAL_OBJECTS_DIRNAME:
            continue
        versions_dir = doc_dir / "versions"
        if versions_dir.is_dir():
            orphan_manifests.extend(
                p for p in versions_dir.glob("*.json")
                if (doc_dir.name, p.stem) not in live_manifests
            )
            orphan_full.extend(
                p for p in versions_dir.glob("*.pptx")
                if (doc_dir.name, p.stem) not in live_manifests
            )
        legacy = doc_dir / "objects"
        if legacy.is_dir():
            legacy_objects.extend(
                p for p in legacy.iterdir()
                if p.is_file() and p.name not in referenced
            )
    shared_objects = [
        path
        for object_hash, paths in shared_forms.items()
        if object_hash not in referenced
        for path in paths
    ]

    # 设置文件短暂读不出时，上面某一步可能扫到了默认位置的另一个库：那边的文件一个都不碰
    inside = str(home) + os.sep

    def remove(paths: list[Path], counter: str) -> None:
        paths = [path for path in paths if str(path).startswith(inside)]
        if sweep is not None and not dry_run:
            sweep.items.extend((counter, path) for path in paths)
            return
        for path in paths:
            try:
                size = path.stat().st_size
            except OSError:
                size = 0
            if not dry_run:
                try:
                    _unlink_with_retry(path)
                    _verified_forget(str(path))
                except OSError:
                    result["errors"] = int(result["errors"]) + 1
                    continue
            result[counter] = int(result[counter]) + 1
            result["bytes_reclaimed"] = int(result["bytes_reclaimed"]) + size

    remove(orphan_manifests, "manifests_removed")
    remove(orphan_full, "full_files_removed")
    remove(shared_objects + legacy_objects, "objects_removed")
    return result


def audit_repository(conn, *, deep: bool = False) -> dict:
    """Validate the recovery graph without mutating repository files.

    The quick pass validates every DB row, manifest and referenced artifact.
    The deep pass additionally re-hashes every shared object, providing a
    user-invokable equivalent of ``git fsck`` for the local PPT vault.
    """
    rows = conn.execute(
        "SELECT version_id, doc_id, content_hash FROM versions ORDER BY version_id"
    ).fetchall()
    root = vault_dir()
    shared, _forms = _scan_global_objects()
    object_paths = dict(shared)
    referenced: set[str] = set()
    object_versions: dict[str, set[str]] = {}
    invalid: dict[str, str] = {}
    missing_objects: set[str] = set()
    full_versions = 0

    for row in rows:
        version_id = str(row["version_id"])
        doc_id = str(row["doc_id"])
        mf = vault_dir() / doc_id / "versions" / f"{version_id}.json"
        try:
            manifest = json.loads(mf.read_text(encoding="utf-8"))
            mode = manifest.get("mode")
            if mode == "dedup":
                names = manifest.get("names")
                parts = manifest.get("parts")
                if not isinstance(names, list) or not isinstance(parts, dict):
                    raise ValueError("invalid dedup manifest")
                if not all(isinstance(name, str) for name in names):
                    raise ValueError("manifest contains a non-string part name")
                if len(names) != len(set(names)) or set(names) != set(parts):
                    raise ValueError("manifest names/parts do not match")
                for raw_hash in parts.values():
                    if not _OBJECT_HASH_RE.fullmatch(str(raw_hash)):
                        raise ValueError("invalid object hash")
                stored_hash = str(row["content_hash"] or "")
                manifest_hash = _package_content_hash_from_parts(parts)
                if stored_hash.startswith(("pkg:", "file:")) and stored_hash != manifest_hash:
                    raise ValueError("content hash mismatch between database and manifest")
                recorded_hash = str(manifest.get("content_hash") or "")
                if recorded_hash and recorded_hash != manifest_hash:
                    raise ValueError("content hash mismatch inside manifest")
                version_missing: list[str] = []
                for raw_hash in parts.values():
                    object_hash = str(raw_hash)
                    referenced.add(object_hash)
                    object_versions.setdefault(object_hash, set()).add(version_id)
                    if not deep and object_hash in shared and not _object_size_plausible(
                            shared[object_hash], object_hash):
                        # 被截成 0 字节等：快检就隔离，不必等深度体检（评审 P2）。
                        # 深度体检照旧逐个算哈希、按「哈希不符」归类，口径不变
                        missing_objects.add(object_hash)
                        version_missing.append(object_hash)
                    elif object_hash not in shared:
                        legacy = root / doc_id / "objects" / object_hash
                        if legacy.is_file():
                            object_paths.setdefault(object_hash, legacy)
                        else:
                            missing_objects.add(object_hash)
                            version_missing.append(object_hash)
                if version_missing:
                    raise FileNotFoundError(
                        f"{len(version_missing)} referenced objects are missing"
                    )
            elif mode == "full":
                full_versions += 1
                full = vault_dir() / doc_id / "versions" / f"{version_id}.pptx"
                if not full.is_file():
                    raise FileNotFoundError("missing full snapshot")
                deck = parse_pptx(str(full))
                if deck.status not in ("ok", "encrypted"):
                    raise ValueError(
                        f"full snapshot is not parseable: {deck.status} "
                        f"({getattr(deck, 'error', '') or 'invalid PPTX'})"
                    )
                stored_hash = str(row["content_hash"] or "")
                recorded_hash = str(manifest.get("content_hash") or "")
                if recorded_hash and stored_hash and recorded_hash != stored_hash:
                    raise ValueError("content hash mismatch inside manifest")
                full_hash = file_hash(str(full))
                expected_hash = recorded_hash or stored_hash
                if expected_hash.startswith(("pkg:", "file:")):
                    if expected_hash != full_hash:
                        raise ValueError("content hash mismatch between database and full snapshot")
                elif expected_hash and _raw_file_hash(str(full)) != expected_hash:
                    raise ValueError("legacy raw hash mismatch for full snapshot")
            else:
                raise ValueError("unknown manifest mode")
        except (OSError, ValueError, TypeError, json.JSONDecodeError) as exc:
            invalid[version_id] = f"{type(exc).__name__}: {exc}"

    hash_errors: list[str] = []
    read_errors: list[str] = []
    bytes_checked = 0
    if deep:
        for object_hash, path in object_paths.items():
            try:
                bytes_checked += path.stat().st_size
                if _hash_object_file(path) != object_hash:
                    hash_errors.append(object_hash)
                    _verified_forget(str(path))
            except (gzip.BadGzipFile, EOFError, zlib.error):
                # 压缩件解不开＝这个零件的内容坏了，不是「文件读不到」。归入哈希不符，
                # 用户看到的结论才是准的。必须排在 OSError 前面：BadGzipFile 是它的子类。
                hash_errors.append(object_hash)
                _verified_forget(str(path))
            except OSError:
                read_errors.append(object_hash)
                _verified_forget(str(path))

        # A corrupt shared object can invalidate many restore points.  Map the
        # pool-level failure back to every version that references it so the
        # UI can quarantine those exact recovery points until a later deep
        # check proves the bytes healthy again.
        for object_hash in hash_errors:
            for version_id in object_versions.get(object_hash, ()):
                invalid.setdefault(
                    version_id,
                    f"deep: object hash mismatch ({object_hash})",
                )
        for object_hash in read_errors:
            for version_id in object_versions.get(object_hash, ()):
                invalid.setdefault(
                    version_id,
                    f"deep: object read failed ({object_hash})",
                )

    unreferenced = set(shared) - referenced
    ok = not (
        invalid
        or missing_objects
        or hash_errors
        or read_errors
    )
    return {
        "ok": ok,
        "deep": bool(deep),
        "versions_checked": len(rows),
        "full_versions": full_versions,
        "invalid_versions": invalid,
        "invalid_count": len(invalid),
        "referenced_objects": len(referenced),
        "missing_objects": len(missing_objects),
        "shared_objects": len(shared),
        "unreferenced_objects": len(unreferenced),
        "objects_hashed": len(object_paths) if deep else 0,
        "bytes_hashed": bytes_checked,
        "hash_errors": len(hash_errors),
        "read_errors": len(read_errors),
    }


def _verify(doc_id: str, names: list[str], parts: dict[str, str],
            *, expected_hash: str | None = None) -> bool:
    """重组到临时文件并验证能正常解析（保真自检）。

    留底时传入 expected_hash（源文件整包哈希）：走 _verify_objects 轻量核对，结论等价、
    不再重组整包。不传时保持原来的重组自检（导出/体检等场景沿用）。

    用 ZIP_STORED 重组：这个临时包写完就删，唯一用途是证明「对象齐全、能重组回
    可解析的 OpenXML 包」——压缩方式不影响这个结论。而 file_hash 哈希的是
    「part 名 → part 内容哈希」的排序映射（刻意与 ZIP 重打包无关），所以哈希比对
    照样成立。50 MB 稿实测：这一步 1436 ms → 145 ms，整次留底 2.0 s → 0.7 s，
    直接决定用户按下 Ctrl+S 之后我们要抢走多少 CPU。
    """
    if expected_hash is not None:
        return _verify_objects(doc_id, names, parts, expected_hash)
    # 自检暂存改放版本库 _tmp（启动清扫覆盖，可随库迁出 C 盘），不再落裸 %TEMP%。
    tmp_root = vault_dir() / "_tmp"
    tmp_root.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(
        prefix=".pptdoctor-verify-", suffix=".pptx", dir=str(tmp_root)
    )
    os.close(fd)
    try:
        _write_zip(tmp, doc_id, names, parts, compression=zipfile.ZIP_STORED)
        return (
            parse_pptx(tmp).status == "ok"
            and file_hash(tmp) == _package_content_hash_from_parts(parts)
        )
    except Exception:  # noqa: BLE001
        return False
    finally:
        _unlink_snapshot_tmp(tmp)


def _verify_objects(doc_id: str, names: list[str], parts: dict[str, str],
                    expected_hash: str) -> bool:
    """留底保真自检（轻量版）：对象逐个在池里且内容哈希对得上 + 整包哈希等于源文件。

    与 _verify（重组临时包再解析）在下述前提下结论一致：对象按「未压缩内容的 xxh64」寻址，
    源文件已经解析成功；每个 part 的内容都与源文件逐 part 相同，重组出来的包与源文件
    只差 ZIP 封装（file_hash 本就不看封装），能否解析不会变。省掉的是把整份稿子再写
    一遍临时包、再解析、再哈希（12 MB 稿约 0.3 s 与 12 MB 写盘）。对象的有效性仍走
    _object_is_valid：本次刚写入的已在写入时校验；旧对象的校验缓存带文件签名，文件
    被改写/截断/替换都会重算哈希。边界：同大小、同修改时间的静默位翻转只有深度体检能发现
    （恢复时仍按哈希校验，不会恢复出错内容）。
    """
    try:
        if not names or len(names) != len(set(names)) or set(names) != set(parts):
            return False
        if _package_content_hash_from_parts(parts) != expected_hash:
            return False
        objects = _global_objects_dir()
        for name in names:
            object_hash = str(parts[name])
            if not _OBJECT_HASH_RE.fullmatch(object_hash):
                return False
            # 按 _object_path 解析出恢复时真正会读的那一份再核对
            if not _object_is_valid(_object_path(doc_id, object_hash), object_hash):
                return False
        return True
    except Exception:  # noqa: BLE001
        return False


def _change_summary(conn, latest_vid: str, new_pages: list, new_pc: int, old_pc: int) -> str:
    """对比上一版逐页文本，给一句大致改动简述（改了几页 + 页数增减）。"""
    try:
        # 走 store.version_pages：它用 rowid 侧表，不像原来那样按 UNINDEXED 列扫全表。
        # 这个函数**每次保存都会跑**，360k 行的库上原来单这一下就要 109 ms。
        old = {r["page_no"]: r["content"] for r in store.version_pages(conn, latest_vid)}
    except Exception:  # noqa: BLE001
        old = {}
    new = {pno: txt for pno, txt in new_pages}
    changed_pages = [p for p in sorted(set(old) & set(new)) if (old.get(p) or "") != (new.get(p) or "")]
    parts = []
    if changed_pages:
        # 直接说哪几页：比「改 3 页」有用，界面也靠它决定先给用户看哪一页
        listed = "、".join(str(p) for p in changed_pages[:3])
        parts.append(f"改了第 {listed} 页" if len(changed_pages) <= 3
                     else f"改了第 {listed} 等 {len(changed_pages)} 页")
    d = new_pc - old_pc
    if d > 0:
        parts.append(f"+{d} 页")
    elif d < 0:
        parts.append(f"{d} 页")
    return " · ".join(parts) if parts else "内容微调"


def snapshot(
    conn,
    path: str,
    session_id: str = "",
    doc_id: str | None = None,
    base_version=None,
    content_hash: str | None = None,
    source_path: str | None = None,
    ts: float | None = None,
    note: str = "",
) -> str | None:
    """Serialize vault mutation against a whole-repository location move.

    ``ts`` / ``note``：补记「打开时的样子」时用稿子自己的修改时间和说明。
    """
    with _VAULT_MIGRATION_LOCK:
        return _snapshot_locked(
            conn,
            path,
            session_id,
            doc_id=doc_id,
            base_version=base_version,
            content_hash=content_hash,
            source_path=source_path,
            ts=ts,
            note=note,
        )


def _snapshot_locked(
    conn,
    path: str,
    session_id: str = "",
    doc_id: str | None = None,
    base_version=None,
    content_hash: str | None = None,
    source_path: str | None = None,
    ts: float | None = None,
    note: str = "",
) -> str | None:
    """对 path 当前内容拍快照（按页去重）；内容相对最新版未变则跳过（返回 None）。"""
    path = os.path.abspath(path)
    if source_path is None:
        if not os.path.exists(path):
            return None
        with stable_snapshot_source(path) as stable:
            return snapshot(
                conn,
                path,
                session_id,
                doc_id=doc_id,
                base_version=base_version,
                content_hash=content_hash,
                source_path=stable,
                ts=ts,
                note=note,
            )

    source_path = os.path.abspath(source_path)
    if not os.path.exists(source_path):
        raise SnapshotSourceError(source_path)

    chash = content_hash or _file_hash(source_path)
    did = doc_id or doc_id_for(path)
    latest = base_version if base_version is not None else store.latest_version(conn, did)
    if (
        latest is not None
        and "health" in latest.keys()
        and str(latest["health"] or "ok") != "ok"
    ):
        # An identical live file is valuable repair material when the stored
        # recovery point was quarantined. Never let hash dedupe suppress the
        # creation of a fresh healthy baseline in that case.
        latest = None
    latest_doc_id = (latest["doc_id"] if latest is not None and "doc_id" in latest.keys() else did)
    if (
        latest is not None
        and _recovery_structure_available(latest_doc_id, latest["version_id"])
        and (
            latest["content_hash"] == chash
            or manifest_content_hash(latest_doc_id, latest["version_id"]) == chash
        )
    ):
        store.upsert_doc(conn, did, path, datetime.datetime.now().timestamp())
        conn.commit()
        return None

    # 内容没变时上面已经返回：解析只为真正要留的新版本付一次（2026-12-09 前每次保存都先
    # 整份解析，哪怕最后判定「没变」直接丢掉；复杂稿一次解析 0.2~0.5 s）。
    deck = parse_pptx(source_path)
    # 公司文档加密后的稿子拆不开、也读不出页数，但照样整份存得下、换得回来
    whole_file = deck.status == "encrypted"
    if deck.status != "ok" and not whole_file:
        error = getattr(deck, "error", "") or "invalid PPTX"
        raise InvalidSnapshotError(f"{path}: {deck.status} ({error})")

    vid = _new_vid()
    _doc_dir(did)
    mode = "full" if whole_file else "dedup"
    names: list[str] = []
    parts: dict[str, str] = {}
    if not whole_file:
        try:
            names, parts = _dedup_store(did, source_path)
            if not _verify(did, names, parts, expected_hash=chash):
                mode = "full"
        except Exception:  # noqa: BLE001 解压失败 → 完整拷贝兜底
            mode = "full"
    if mode == "full":
        full_path = ext_path(str(version_file(did, vid)))
        shutil.copyfile(ext_path(source_path), full_path)
        with open(full_path, "rb+") as full_file:
            os.fsync(full_file.fileno())   # 兜底件是唯一一份完整恢复点，落库前刷盘
        shutil.copystat(ext_path(source_path), full_path)
        # copystat 会把用户文件的只读位一起复制过来，以后清理/删版本就删不掉了
        os.chmod(full_path, stat.S_IWRITE | stat.S_IREAD)
        names, parts = [], {}

    manifest_path = _manifest_path(did, vid)
    fd, manifest_tmp = tempfile.mkstemp(
        prefix=".manifest-",
        suffix=".json",
        dir=manifest_path.parent,
    )
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as manifest_file:
            json.dump(
                {
                    "mode": mode,
                    "names": names,
                    "parts": parts,
                    # Full-fallback snapshots otherwise have no immutable
                    # expected hash outside versions.db.  Without this field a
                    # parseable, same-format corruption is compared with itself
                    # during restore and can be accepted silently.
                    "content_hash": chash,
                },
                manifest_file,
            )
            manifest_file.flush()
            os.fsync(manifest_file.fileno())
        os.replace(manifest_tmp, manifest_path)
    finally:
        try:
            os.unlink(manifest_tmp)
        except OSError:
            pass

    # 解析逐页文本（供跨版本搜 + 页数）
    pages = []
    pages = [(pg.page_no, tokenize(pg.raw_text)) for pg in deck.pages]
    now = datetime.datetime.now().timestamp()
    try:
        size = os.path.getsize(ext_path(source_path))
    except OSError:
        size = 0
    if note:
        changed = note
    elif latest is None:
        changed = ""
    elif whole_file:
        changed = "加密稿，整份保存"
    else:
        changed = _change_summary(
            conn, latest["version_id"], pages, deck.page_count, latest["page_count"] or 0)
    store.upsert_doc(conn, did, path, now)
    store.add_version(conn, vid, did, now if ts is None else float(ts), session_id,
                      deck.page_count, size, chash, changed=changed)
    store.index_pages(conn, did, vid, pages)
    store.set_latest(conn, did, vid)
    conn.commit()
    return vid


#: rebuild_to 的失败原因（供 UI 给出可执行的下一步，而不是干巴巴一句「恢复失败」）
REBUILD_ERR_LOCKED = "target_locked"      # 目标文件被占用（十有八九是 PowerPoint 正开着它）
REBUILD_ERR_MISSING = "recovery_missing"  # 恢复点的 manifest / 全量文件不见了
REBUILD_ERR_CORRUPT = "recovery_corrupt"  # 重组出来的包解析不过或内容哈希对不上
REBUILD_ERR_IO = "io_error"


def rebuild_to(
    doc_id: str,
    version_id: str,
    dest: str,
    *,
    on_error=None,
    expected_content_hash: str | None = None,
    before_replace=None,
    temporary: bool = False,
) -> bool:
    """Serialize restore/export reads against a whole-vault location move."""
    with _VAULT_MIGRATION_LOCK:
        return _rebuild_to_locked(
            doc_id,
            version_id,
            dest,
            on_error=on_error,
            expected_content_hash=expected_content_hash,
            before_replace=before_replace,
            temporary=temporary,
        )


def _rebuild_to_locked(
    doc_id: str,
    version_id: str,
    dest: str,
    *,
    on_error=None,
    expected_content_hash: str | None = None,
    before_replace=None,
    temporary: bool = False,
) -> bool:
    """把某版本原子重组/恢复到 dest。

    始终先在目标同目录生成并验证临时文件，最后用 ``os.replace`` 一次切换。
    任一对象缺失、manifest 损坏或校验失败时，现有目标文件保持逐字节不变。

    on_error(reason) 可选：拿到上面四个 REBUILD_ERR_* 之一。这里区分「文件被占用」
    是有意义的——用户一边开着 PowerPoint 一边点恢复是最常见的情形，只报「恢复失败」
    等于让人去猜。注意：占用发生在最后一步 os.replace，此时原文件仍然完好无损。
    """
    def _fail(reason: str) -> bool:
        if on_error is not None:
            try:
                on_error(reason)
            except Exception:  # noqa: BLE001 上报失败绝不能盖住恢复本身的结果
                pass
        return False

    dest = os.path.abspath(dest)
    os.makedirs(os.path.dirname(dest), exist_ok=True)
    mf = _manifest_path(doc_id, version_id)
    if not mf.exists():
        return _fail(REBUILD_ERR_MISSING)
    fd, tmp = tempfile.mkstemp(
        prefix=".pptdoctor-restore-",
        suffix=".pptx",
        dir=os.path.dirname(dest),
    )
    os.close(fd)
    try:
        m = json.loads(mf.read_text(encoding="utf-8"))
        mode = m.get("mode")
        if mode == "full":
            src = version_file(doc_id, version_id)
            if not src.exists():
                return _fail(REBUILD_ERR_MISSING)
            shutil.copy2(src, ext_path(tmp))
            # 加密稿解析不了，靠下面的整份哈希核对；其余照旧必须能解析
            if parse_pptx(tmp).status not in ("ok", "encrypted"):
                return _fail(REBUILD_ERR_CORRUPT)
        elif mode == "dedup":
            # 预览用的临时稿看完就删，一点都不用压
            _write_zip(ext_path(tmp), doc_id, m["names"], m["parts"],
                       compression=zipfile.ZIP_STORED if temporary else zipfile.ZIP_DEFLATED)
            if parse_pptx(tmp).status != "ok":
                return _fail(REBUILD_ERR_CORRUPT)
        else:
            return _fail(REBUILD_ERR_CORRUPT)

        supplied = str(expected_content_hash or "")
        legacy_full_raw = supplied if mode == "full" and supplied and not supplied.startswith(
            ("pkg:", "file:")
        ) else ""
        if supplied and not supplied.startswith(("pkg:", "file:")):
            # Pre-canonical-hash databases stored a raw ZIP digest.  A rebuilt
            # dedup container is byte-different by design, so that value cannot
            # validate a dedup restore.  A full fallback is an exact byte copy,
            # however, and its legacy digest remains authoritative.
            supplied = ""
        if legacy_full_raw and _raw_file_hash(tmp) != legacy_full_raw:
            return _fail(REBUILD_ERR_CORRUPT)
        expected = supplied or str(m.get("content_hash") or "") or manifest_content_hash(
            doc_id, version_id
        )
        if not expected or file_hash(tmp) != expected:
            return _fail(REBUILD_ERR_CORRUPT)
        if before_replace is not None:
            try:
                if not bool(before_replace()):
                    return _fail(REBUILD_ERR_LOCKED)
            except Exception:  # noqa: BLE001 uncertainty must not widen overwrite authority
                return _fail(REBUILD_ERR_LOCKED)
        try:
            _replace_with_retry(ext_path(tmp), ext_path(dest))
        except PermissionError:
            # Windows 上目标被别的进程以拒绝共享方式打开时就是这个错误。
            return _fail(REBUILD_ERR_LOCKED)
        return True
    except Exception:  # noqa: BLE001
        return _fail(REBUILD_ERR_IO)
    finally:
        try:
            os.unlink(ext_path(tmp))
        except OSError:
            pass


# ---- 幽灵文档收割与版本库迁移（2026-07-30） ----
def _norm_root(root: str) -> str:
    r = os.path.normcase(os.path.abspath(str(root)))
    return r if r.endswith(os.sep) else r + os.sep


def _fixed_drive_roots() -> list[str]:
    """本地固定磁盘根（normcase、带尾分隔符）。非 Windows 无盘符概念，返回空 = 不筛。"""
    if os.name != "nt":
        return []
    from ..scanner import fixed_drives

    try:
        return [_norm_root(r) for r in fixed_drives()]
    except Exception:  # noqa: BLE001 探测失败时不筛，等价于全部路径可判定
        return []


def _checkable_disappearance_paths(paths, fixed_roots: list[str]) -> list[str]:
    """可用来判定「消失」的路径子集：只有固定盘上的路径算数。

    移动硬盘/网络盘未挂载时 os.path.exists 同样是 False，但那不是消失；
    fixed_roots 为空（非 Windows 或探测失败）时不做盘筛选，全部路径可判定。
    """
    if not fixed_roots:
        return list(paths)
    out = []
    for p in paths:
        try:
            norm = os.path.normcase(os.path.abspath(p))
        except (OSError, ValueError):
            continue
        if any(norm.startswith(root) for root in fixed_roots):
            out.append(p)
    return out


def list_ghost_docs(
    conn,
    *,
    min_missing_sec: float = 0.0,
    fixed_roots: list[str] | None = None,
) -> list[dict]:
    """所有登记路径均已不存在的受管文档（幽灵文档）。

    存活判定覆盖 doc_paths 全部历史路径（含 alias）与 managed_docs.path 主路径：
    任一仍存在即算活文档。可判定性只基于「当前位置」——主路径 + doc_paths 中
    status='current' 的路径；历史 alias 可能是文件搬到网络盘之前的固定盘旧路径，
    拿它做可判定依据会把「当前在未挂载网络盘」的文档误判成可收割。
    移动硬盘/网络盘未挂载不算消失——当前位置全在可移动/网络盘上的文档无法判定，
    永不列入（也因此跳过了对离线 UNC 的秒级 exists 慢探测）。

    min_missing_sec > 0 时启用宽限期：仅当首次确认缺失（managed_docs.deleted_at，
    由对账/扫描/mark_ghost_docs_seen 写入）至今已满该时长才列入；deleted_at=0
    （从未被确认过缺失）在宽限模式下不列入——先补记，下轮维护再收。
    """
    roots = (
        [_norm_root(r) for r in fixed_roots]
        if fixed_roots is not None
        else _fixed_drive_roots()
    )
    now = time.time()
    ghosts: list[dict] = []
    rows = conn.execute(
        """SELECT d.doc_id AS doc_id, d.path AS path, d.deleted_at AS deleted_at,
                  (SELECT COUNT(*) FROM versions v WHERE v.doc_id=d.doc_id) AS n_versions
           FROM managed_docs d"""
    ).fetchall()
    paths_by_doc: dict[str, list[str]] = {}
    current_by_doc: dict[str, list[str]] = {}
    for pr in conn.execute("SELECT doc_id, path, status FROM doc_paths").fetchall():
        paths_by_doc.setdefault(str(pr["doc_id"]), []).append(str(pr["path"]))
        if str(pr["status"] or "") == "current":
            current_by_doc.setdefault(str(pr["doc_id"]), []).append(str(pr["path"]))
    for row in rows:
        doc_id = str(row["doc_id"])
        candidates = set(paths_by_doc.get(doc_id, [])) | {str(row["path"])}
        # 先固定盘过滤再 exists：无法判定的文档直接 skip，不付离线 UNC 的慢探测。
        checkable = _checkable_disappearance_paths(
            set(current_by_doc.get(doc_id, [])) | {str(row["path"])}, roots
        )
        if not checkable:
            continue
        if any(os.path.exists(p) for p in candidates):
            continue
        missing_since = float(row["deleted_at"] or 0)
        if min_missing_sec > 0 and (
            missing_since <= 0 or now - missing_since < min_missing_sec
        ):
            continue
        ghosts.append({
            "doc_id": doc_id,
            "path": str(row["path"]),
            "versions": int(row["n_versions"]),
            "missing_since": missing_since,
        })
    return _without_parents_in_use(conn, ghosts)


def _without_parents_in_use(conn, ghosts: list[dict]) -> list[dict]:
    """去掉还有副本靠着它的父稿：另存出来的稿子，早先的历史就存在父稿名下。"""
    parent_of = {str(row[0]): str(row[1]) for row in conn.execute(
        "SELECT doc_id, parent_doc_id FROM doc_branches").fetchall()}
    alive = {str(row[0]) for row in conn.execute("SELECT doc_id FROM managed_docs").fetchall()}
    alive -= {str(g["doc_id"]) for g in ghosts}
    needed: set[str] = set()
    for doc_id in alive:
        parent = parent_of.get(doc_id)
        while parent and parent not in needed:
            needed.add(parent)
            parent = parent_of.get(parent)
    return [g for g in ghosts if str(g["doc_id"]) not in needed]


def _doc_has_live_path(conn, doc_id: str, main_path: str) -> bool:
    """删除前的最后一道复核：该文档还有没有任何一条登记路径真实存在。"""
    candidates = {str(main_path)} | set(store.list_doc_paths(conn, doc_id))
    return any(os.path.exists(p) for p in candidates)


def mark_ghost_docs_seen(
    conn, *, fixed_roots: list[str] | None = None, ghosts=None
) -> int:
    """给当前观察到的幽灵候选补记 deleted_at=now（宽限期从首次确认缺失起算）。

    只补 deleted_at=0 的文档；已确认过缺失的保留原时刻。返回新标记数。
    ghosts 可传入已经探测好的 list_ghost_docs 结果——探测要对上千条路径做
    os.path.exists，重维护里本来是 mark/reap 各跑一遍；调用方在锁外探测一次
    再分给两边，能把持锁时间直接砍掉一半（见 manager 的重维护流程）。
    """
    marked = 0
    now = time.time()
    candidates = (
        list_ghost_docs(conn, fixed_roots=fixed_roots) if ghosts is None else ghosts
    )
    for g in candidates:
        if g["missing_since"] > 0:
            continue
        conn.execute(
            "UPDATE managed_docs SET deleted_at=? WHERE doc_id=? AND deleted_at=0",
            (now, g["doc_id"]),
        )
        marked += 1
    if marked:
        conn.commit()
    return marked


def reap_ghost_docs(
    conn,
    *,
    dry_run: bool = True,
    min_missing_sec: float = 0.0,
    fixed_roots: list[str] | None = None,
    ghosts=None,
    doc_dirs: list[str] | None = None,
) -> dict:
    """清理幽灵文档：删除其版本、磁盘目录与 DB 记录，再做对象级 GC（collect_garbage）。

    min_missing_sec/fixed_roots 透传 list_ghost_docs：自动维护传 30 天宽限；
    设置页手动清理由用户逐次确认，保持默认立即判定。

    ghosts 可传入已探测好的候选（省掉重复的上千次 os.path.exists，见
    mark_ghost_docs_seen 的说明）。此时仍会在真正删除前逐个复核「所有登记路径
    确实都不存在」——探测与删除之间文件可能被恢复，宁可白探一次也不能误删。

    给了 ``doc_dirs`` 就只删记录，目录登记进去，由调用方随后分批删（见 GarbageSweep）。
    """
    if ghosts is None:
        ghosts = list_ghost_docs(
            conn, min_missing_sec=min_missing_sec, fixed_roots=fixed_roots
        )
    else:
        now = time.time()
        ghosts = [
            g for g in ghosts
            if (
                min_missing_sec <= 0
                or (
                    float(g.get("missing_since") or 0) > 0
                    and now - float(g["missing_since"]) >= min_missing_sec
                )
            )
            and not _doc_has_live_path(conn, g["doc_id"], g["path"])
        ]
        ghosts = _without_parents_in_use(conn, ghosts)
    result = {
        "ghost_docs": len(ghosts),
        "ghost_versions": sum(g["versions"] for g in ghosts),
        "removed_dirs": 0,
        "gc": None,
        "dry_run": dry_run,
    }
    if dry_run or not ghosts:
        return result
    doomed = [(str(g["doc_id"]), vault_dir() / str(g["doc_id"])) for g in ghosts]
    for doc_id, _doc_dir in doomed:
        store.delete_doc(conn, doc_id)
    # Metadata is the recovery graph's source of truth. Commit it before
    # touching artifacts: a crash can then leave only harmless orphans for GC,
    # never live rows whose manifests have already disappeared.
    conn.commit()
    if doc_dirs is not None:
        doc_dirs.extend(doc_id for doc_id, _doc_dir in doomed)
        return result
    for _doc_id, d in doomed:
        if d.is_dir():
            shutil.rmtree(d, ignore_errors=True)
            result["removed_dirs"] += 1
    result["gc"] = collect_garbage(conn, dry_run=False)
    return result


# ---- 容量上限 / 库卫生 / 迁移备份清扫（版本库减负） ----
DEFAULT_VACUUM_MIN_FREE_BYTES = 64 * 1024 * 1024
DEFAULT_VACUUM_MIN_FREE_RATIO = 0.20
_SIZE_BUDGET_MAX_ROUNDS = 8
# 无进展即停：一轮（估计或实测）回收不足缺口 5%、或连最小字节数都收不回时，
# 继续驱逐只是拿健康历史换不到达标的纯损失（缺口被豁免地板占住）。
_SIZE_BUDGET_MIN_PROGRESS_RATIO = 0.05
_SIZE_BUDGET_MIN_PROGRESS_BYTES = 1
# 每个 active 文档在容量驱逐下的保底版本数（最新 N 个永不驱逐）。
# 生产库实测 3800 份文档里 3700 份只有 1 个版本——没有保底线时，一次超限驱逐
# 就等于按「最久没动」的顺序逐份抹掉整个文档的全部回滚历史。
_SIZE_BUDGET_KEEP_PER_ACTIVE_DOC = 1
_MIGRATION_BACKUP_MAX_AGE_SEC = 30 * 24 * 60 * 60


def _vault_dir_no_create() -> Path:
    """解析版本库目录但不创建（只读统计/清扫用，不给未开启版本管理的用户造目录）。"""
    from ..config import get_version_vault_dir

    override = get_version_vault_dir()
    return Path(override) if override else data_dir() / "vault"


def vault_size_bytes() -> int:
    """版本库目录当前总占用（字节）；目录不存在返回 0。

    用 os.scandir 递归而不是 Path.rglob：rglob 对每个条目还要再发 is_file() 与
    stat() 两次系统调用，而 scandir 在 Windows 上直接复用目录枚举里带回来的
    元数据。真实 3.4 GB 版本库实测 7.1 s → 1.4 s。这条路径在每周重维护里被
    enforce_size_budget 全程持锁反复调用，省下的就是 watcher 留底被阻塞的时间。
    """
    root = _vault_dir_no_create()
    if not root.is_dir():
        return 0
    total = 0
    stack = [str(root)]
    while stack:
        try:
            entries = list(os.scandir(stack.pop()))
        except OSError:
            continue
        for entry in entries:
            try:
                if entry.is_dir(follow_symlinks=False):
                    stack.append(entry.path)
                elif entry.is_file(follow_symlinks=False):
                    # DirEntry.stat() 在 Windows 上读的是目录项缓存，对「当前有打开
                    # 写句柄」的文件会给出过期大小——versions.db-wal 正是这种文件，
                    # 实测能少算 100 KB+。而 _budget_relevant_bytes 事后按真实
                    # stat 减掉这三个文件，少算就会减成负数、被 max(0,…) 夹成 0，
                    # 于是容量上限静默永不触发。库文件本来就只有三个，单独真 stat。
                    if entry.name.startswith("versions.db"):
                        total += os.stat(entry.path).st_size
                    else:
                        total += entry.stat().st_size
            except OSError:
                continue
    return total


def _branch_base_ids(conn) -> set[str]:
    """所有作为复制分支基线的 version_id（永不驱逐：它们是副本的恢复根）。"""
    return {
        str(row[0])
        for row in conn.execute(
            "SELECT branched_from_version_id FROM doc_branches"
        ).fetchall()
        if row[0]
    }


def vault_health_snapshot() -> dict:
    """版本库体检快照：总占用 + 失效留底（源文件已不存在）的份数与可回收估计。

    此前这些数字只藏在设置页的版本管理区，用户得先点「清理失效版本」才知道有多少。
    真实库实测 3999 份受管文档里 1924 份的源文件已经没了、占掉版本库大头——
    这正是「C 盘暴涨」反馈的直接来源，应该在库体检里主动摆出来。

    只读；版本库不存在或不可读时返回 available=False，调用方按「未知」处理。
    """
    result = {
        "available": False,
        "vault_bytes": 0,
        "docs": 0,
        "ghost_docs": 0,
        "ghost_versions": 0,
        "ghost_bytes_estimate": 0,
    }
    root = _vault_dir_no_create()
    db_file = root / "versions.db"
    if not db_file.is_file():
        return result
    result["vault_bytes"] = vault_size_bytes()
    conn = None
    try:
        conn = store.connect(db_file)
        store.init_db(conn)  # 老库补列（deleted_at 等），保证收割查询可用
        result["docs"] = int(
            conn.execute("SELECT COUNT(*) FROM managed_docs").fetchone()[0]
        )
        ghosts = list_ghost_docs(conn)
        result["ghost_docs"] = len(ghosts)
        result["ghost_versions"] = sum(int(g["versions"]) for g in ghosts)
        if ghosts:
            ids = [g["doc_id"] for g in ghosts]
            total = 0
            for i in range(0, len(ids), 500):
                chunk = ids[i:i + 500]
                marks = ",".join("?" * len(chunk))
                total += int(
                    conn.execute(
                        f"SELECT COALESCE(SUM(size),0) FROM versions WHERE doc_id IN ({marks})",
                        chunk,
                    ).fetchone()[0]
                )
            # size 是快照时的源文件大小；对象池去重让实际回收小于它，标注为「估计」
            result["ghost_bytes_estimate"] = total
        result["available"] = True
    except (OSError, sqlite3.Error):
        return result
    finally:
        if conn is not None:
            conn.close()
    return result


def budget_relevant_bytes() -> int:
    """容量上限计量口径的公开入口——供调用方在持锁之前先量好（见 enforce_size_budget）。"""
    return _budget_relevant_bytes()


def _budget_relevant_bytes() -> int:
    """容量上限计量口径：只约束可驱逐的恢复数据。

    版本删除本身会写 WAL——把库文件算进预算会让驱逐对着一个越删越大的目标空转；
    库文件体积由 maintain_db 的条件 VACUUM + WAL TRUNCATE 单独约束。``_tmp``
    是在途稳定副本，``backups`` 是迁移回滚材料；两者都不能触发健康历史驱逐。
    尤其大稿留底会先在锁外生成完整临时副本，重维护若恰好量到它，旧口径可能
    为一个几分钟后自行消失的 500 MB 暂存删掉真实版本。
    """
    total = vault_size_bytes()
    root = _vault_dir_no_create()
    for name in ("versions.db", "versions.db-wal", "versions.db-shm"):
        try:
            total -= (root / name).stat().st_size
        except OSError:
            pass
    for name in ("_tmp", "backups"):
        total -= _tree_size_bytes(root / name)
    return max(0, total)


def _tree_size_bytes(root: Path) -> int:
    """Return one subtree's file bytes without following directory links."""
    if not root.is_dir():
        return 0
    total = 0
    stack = [str(root)]
    while stack:
        try:
            entries = list(os.scandir(stack.pop()))
        except OSError:
            continue
        for entry in entries:
            try:
                if entry.is_dir(follow_symlinks=False):
                    stack.append(entry.path)
                elif entry.is_file(follow_symlinks=False):
                    total += os.stat(entry.path).st_size
            except OSError:
                continue
    return total


def unedited_versions(conn, *, before: float = float("inf")) -> list[dict]:
    """从没改过的旧留底（初筛）：整份稿子只有这一版，原件看着没变过，或原件已经不在了。

    旧版给硬盘上出现过的每份 PPT 都整份留底，这些稿子占了版本库的绝大部分，却没有任何
    「历史」可言。原件还在又没变 → 留底是纯粹的重复（大小和时间只是初筛，删之前必须用
    ``still_unedited`` 比过内容）；原件不在（``missing``）→ 留底是
    最后一份，只有用户明确要求才动。原件变过的不算：那一版真的能救急。
    """
    bases = _branch_base_ids(conn)
    result = []
    for row in conn.execute(
        """SELECT v.version_id, v.doc_id, v.ts, v.size, v.content_hash, d.path
           FROM versions AS v JOIN managed_docs AS d ON d.doc_id=v.doc_id
           WHERE COALESCE(v.health,'ok')='ok'
             AND NOT EXISTS(SELECT 1 FROM doc_branches AS b WHERE b.doc_id=v.doc_id)
           GROUP BY v.doc_id HAVING COUNT(*)=1 AND (
             SELECT COUNT(*) FROM versions AS a WHERE a.doc_id=v.doc_id)=1"""
    ).fetchall():
        if float(row["ts"] or 0) >= before or str(row["version_id"]) in bases:
            continue
        try:
            info = os.stat(ext_path(str(row["path"])))
        except FileNotFoundError:
            if not os.path.isdir(ext_path(os.path.splitdrive(str(row["path"]))[0] + os.sep)):
                continue   # 盘没挂上，说不清原件在不在
            missing, mtime_ns = True, 0
        except OSError:
            continue
        else:
            missing, mtime_ns = False, info.st_mtime_ns
            if info.st_size != int(row["size"] or 0) or info.st_mtime > float(row["ts"] or 0) + 2.0:
                continue
        result.append({"version_id": str(row["version_id"]), "doc_id": str(row["doc_id"]),
                       "size": int(row["size"] or 0), "missing": missing, "mtime_ns": mtime_ns,
                       "path": str(row["path"]), "content_hash": str(row["content_hash"] or "")})
    return result


def same_content(row: dict) -> bool:
    """原件此刻的内容与这份留底逐部件一致（整份读一遍，不持锁时调用）。"""
    return bool(row["content_hash"]) and file_hash(row["path"]) == row["content_hash"]


def _unchanged_since_probe(row: dict) -> bool:
    try:
        info = os.stat(ext_path(row["path"]))
    except FileNotFoundError:
        return bool(row["missing"])
    except OSError:
        return False
    return not row["missing"] and (info.st_size, info.st_mtime_ns) == (row["size"], row["mtime_ns"])


def _parts_of(root: Path, doc_id: str, version_id: str) -> set[str]:
    manifest = json.loads((root / doc_id / "versions" / f"{version_id}.json").read_text(encoding="utf-8"))
    return {str(value) for value in (manifest.get("parts") or {}).values()}


def plan_unedited_sweep(conn, rows: list[dict]) -> GarbageSweep | None:
    """假设 ``rows`` 都删了，算出哪些文件就没人用了。只读，不需要库锁；库结构有问题返回 None。"""
    sweep = GarbageSweep(conn)
    found = collect_garbage(conn, dry_run=False, sweep=sweep, without={row["version_id"] for row in rows})
    return None if found["aborted"] else sweep


def drop_unedited_docs(conn, rows: list[dict], sweep: GarbageSweep) -> int:
    """删掉已核对过内容的 ``rows`` 的记录，返回删了几份。文件由调用方拿 ``sweep`` 分批删。

    调用方持有库锁；删前逐份复核没有变化，中途又有了新版本或原件变了的留下。
    """
    doomed = []
    for row in rows:
        doc_id = row["doc_id"]
        versions = [str(r[0]) for r in conn.execute(
            "SELECT version_id FROM versions WHERE doc_id=?", (doc_id,)).fetchall()]
        branched = conn.execute(
            "SELECT 1 FROM doc_branches WHERE doc_id=? OR branched_from_version_id=?",
            (doc_id, row["version_id"])).fetchone()
        now = conn.execute(
            """SELECT d.path, v.health FROM managed_docs AS d JOIN versions AS v ON v.doc_id=d.doc_id
               WHERE d.doc_id=? AND v.version_id=?""", (doc_id, row["version_id"])).fetchone()
        # 路径也要重看：原件找回来又改了名的话，旧路径上当然还是「不存在」
        same_place = (now is not None and str(now[1] or "ok") == "ok"
                      and os.path.normcase(str(now[0])) == os.path.normcase(row["path"]))
        if (same_place and versions == [row["version_id"]] and branched is None
                and _unchanged_since_probe(row)):
            doomed.append(doc_id)
        elif row["version_id"] in versions:
            sweep.keep_version(doc_id, row["version_id"])
    for doc_id in doomed:
        store.delete_doc(conn, doc_id)
    conn.commit()   # 先提交再删文件：中途断电最多留下无主文件，不会留下找不到文件的版本
    sweep.doc_dirs.extend(doomed)
    return len(doomed)


def survivor_version_ids(conn, keep_per_active_doc: int = _SIZE_BUDGET_KEEP_PER_ACTIVE_DOC):
    """每个尚未被明确收割的文档最新 N 个版本——容量驱逐的保底线。

    「源文件还在磁盘上、版本库里却一个可回滚版本都没有」是产品承诺的反面
    （README：改崩了一键回到任意健康历史版本）。全局 ts ASC 驱逐天然先吃最久
    没动过的文档，而那恰恰是最需要旧版的一类：近期文件还能靠 OneDrive/回收站
    找回，两年前的稿子不能。这里按 doc 保留最新 N 个，不受全局驱逐顺序影响。

    ``deleted`` 只表示当前路径暂时不存在，可能是 PowerPoint 原子替换、同步盘离线、
    移动盘未挂载或应用关闭期间搬家。幽灵收割有 30 天宽限与固定盘可判定性门，
    容量驱逐不能绕过这些门立即删掉最后一个找回点。真正确认到期的幽灵会先由
    ``reap_ghost_docs`` 删除整条记录，之后自然不再占保底。
    """
    if keep_per_active_doc <= 0:
        return set()
    by_doc: dict[str, list[tuple[float, str]]] = {}
    for row in conn.execute(
        """SELECT v.doc_id AS doc_id, v.version_id AS version_id, v.ts AS ts
           FROM versions AS v
           JOIN managed_docs AS d ON d.doc_id=v.doc_id"""
    ).fetchall():
        by_doc.setdefault(str(row["doc_id"]), []).append(
            (float(row["ts"] or 0), str(row["version_id"]))
        )
    survivors: set[str] = set()
    for versions in by_doc.values():
        versions.sort(reverse=True)  # ts 新→旧，同 ts 用 version_id 兜底定序
        survivors.update(vid for _ts, vid in versions[:keep_per_active_doc])
    return survivors


def enforce_size_budget(
    conn, *, max_bytes: int,
    keep_per_active_doc: int = _SIZE_BUDGET_KEEP_PER_ACTIVE_DOC,
    measured_bytes: int | None = None,
    preserve_version_ids: set[str] | None = None,
) -> dict:
    """容量上限：超出时按 ts 从老到新驱逐健康版本，随后对象级 GC。

    只驱逐 health='ok'、非分支基、且不在每文档保底线内的版本：隔离版本可能可
    修复、分支基是副本的恢复根、每个尚未被幽灵收割的文档最新 N 个版本是
    「暂时离线也至少留得住一次找回」的底线（见 survivor_version_ids），三者
    永不进驱逐候选。
    versions.size 是快照时源文件大小，只是占用估计；去重共享对象可能让实际回收
    小于估计，因此按轮循环直到达标或候选耗尽。
    GC 安全门一旦中止立即停止——不在结构存疑的库上继续删。
    无进展即停：一轮的估计回收（驱逐前）或实测回收（GC 后）不足缺口 5%
    （且不足最小字节数）时立即 break——预算低于豁免地板（隔离/分支基/保底线
    全量）时继续驱逐只是净损失健康历史。诊断字段：converged（最终是否达标）、
    floor_bytes（豁免地板估计下限，驱逐全部候选也降不到它以下；去重共享使
    真实地板更高）、protected_versions（本轮保底线规模）。
    计量口径见 _budget_relevant_bytes（不含 versions.db 本体）。
    """
    result = {
        "max_bytes": int(max_bytes),
        "skipped": False,
        "vault_bytes_before": 0,
        "evicted_versions": 0,
        "gc": None,
        "vault_bytes_after": 0,
        "converged": True,
        "floor_bytes": 0,
        "protected_versions": 0,
        "aborted": False,
        "preflight": None,
    }
    budget = int(max_bytes)
    if budget <= 0:
        result["skipped"] = True  # 0 = 不限
        return result
    # measured_bytes：调用方在锁外量好的口径。首次测量是整目录遍历（真实 3.4GB
    # 库约 2 秒），没有理由让 watcher 的留底排在它后面——重维护在进锁前先量。
    total = _budget_relevant_bytes() if measured_bytes is None else int(measured_bytes)
    result["vault_bytes_before"] = total
    if total > budget:
        # Structural gate must run before the first destructive DB/artifact
        # change.  The old order deleted candidate versions first and only then
        # called GC, so a missing manifest elsewhere could make GC abort after
        # healthy history had already been irreversibly removed.
        preflight = collect_garbage(conn, dry_run=True)
        result["preflight"] = preflight
        if bool(preflight.get("aborted", False)) or int(preflight.get("errors", 0) or 0):
            result["aborted"] = True
            result["vault_bytes_after"] = total
            result["converged"] = False
            return result
        # Reclaim already-unreachable crash residue before sacrificing another
        # healthy recovery point. The read-only gate above proves this pass
        # cannot mistake a live artifact for garbage.
        gc_result = collect_garbage(conn, dry_run=False)
        result["gc"] = gc_result
        if bool(gc_result.get("aborted", False)) or int(gc_result.get("errors", 0) or 0):
            result["aborted"] = True
            result["vault_bytes_after"] = total
            result["converged"] = False
            return result
        total = _budget_relevant_bytes()
    if total > budget:
        # 豁免地板估计：全部可驱逐候选的 size 总和之外的部分永远降不下去。
        branch_bases = _branch_base_ids(conn)
        protected = branch_bases | survivor_version_ids(conn, keep_per_active_doc) | set(preserve_version_ids or ())
        result["protected_versions"] = len(protected)
        claimable = 0
        for row in conn.execute(
            "SELECT version_id, size FROM versions WHERE COALESCE(health,'ok')='ok'"
        ).fetchall():
            if str(row["version_id"]) not in protected:
                claimable += max(0, int(row["size"] or 0))
        result["floor_bytes"] = max(0, total - claimable)
    gc_result: dict | None = result["gc"]
    for _ in range(_SIZE_BUDGET_MAX_ROUNDS):
        if total <= budget:
            break
        # 保底线每轮重算：上一轮驱逐后某文档的「最新 N 个」会变（少于 N 个时全保）
        protected = _branch_base_ids(conn) | survivor_version_ids(
            conn, keep_per_active_doc
        ) | set(preserve_version_ids or ())
        result["protected_versions"] = len(protected)
        over_by = total - budget
        min_progress = max(
            _SIZE_BUDGET_MIN_PROGRESS_BYTES,
            int(over_by * _SIZE_BUDGET_MIN_PROGRESS_RATIO),
        )
        candidates: list[tuple[str, str, str]] = []
        claimed = 0
        for row in conn.execute(
            """SELECT version_id, doc_id, size, thumb_path FROM versions
               WHERE COALESCE(health,'ok')='ok'
               ORDER BY ts ASC, version_id ASC"""
        ).fetchall():
            vid = str(row["version_id"])
            if vid in protected:
                continue
            candidates.append((vid, str(row["doc_id"]), str(row["thumb_path"] or "")))
            claimed += max(0, int(row["size"] or 0))
            if claimed >= over_by:
                break
        if not candidates:
            break  # 只剩豁免版本：驱逐也降不下去，停
        if claimed < min_progress:
            break  # 估计口径无进展：整轮驱逐也收不到缺口的 5%，纯属损失健康历史
        for vid, _doc_id, _thumb_path in candidates:
            store.delete_version(conn, vid)
        # Commit all logical evictions first. If the process is killed during
        # the following unlink pass, remaining files are merely orphans and a
        # later GC can remove them; no surviving row loses its restore data.
        conn.commit()
        result["evicted_versions"] += len(candidates)
        for vid, doc_id, thumb_path in candidates:
            delete_version_artifacts(doc_id, vid)
            if thumb_path:
                try:
                    Path(thumb_path).unlink(missing_ok=True)
                except OSError:
                    pass
        gc_result = collect_garbage(conn, dry_run=False)
        new_total = _budget_relevant_bytes()
        progressed = total - new_total
        total = new_total
        if bool(gc_result.get("aborted", False)) or int(gc_result.get("errors", 0) or 0):
            break
        if progressed < min_progress:
            break  # 实测口径无进展：去重共享让实际回收远低于估计，同样停
    result["gc"] = gc_result
    result["vault_bytes_after"] = total
    result["converged"] = total <= budget
    return result


def maintain_db(
    conn,
    *,
    min_free_bytes: int = DEFAULT_VACUUM_MIN_FREE_BYTES,
    min_free_ratio: float = DEFAULT_VACUUM_MIN_FREE_RATIO,
) -> dict:
    """versions.db 卫生：FTS optimize + 条件 VACUUM + wal_checkpoint(TRUNCATE)。

    与索引侧（db.maintain）同一思路：删版本留下的 FTS 行先合并段树防退化；
    空闲页同时超过绝对量与比率阈值才做全量 VACUUM，重维护不为小碎片白扛大库重写。
    """
    result = {
        "fts_optimized": 0,
        "checkpointed": False,
        "vacuumed": False,
        "free_bytes_before": 0,
        "free_ratio_before": 0.0,
        # error = 意料之外的失败（会挡住重维护的 7 天节流标记）；
        # vacuum_error = VACUUM 这一步失败，属可选优化，不挡节流标记。
        # 二者分开是因为 VACUUM 需要约两倍库体积的临时空间，磁盘紧张时会稳定失败：
        # 混在一起会让 vault_heavy_maintenance_last_success 永远写不进去，
        # 于是每次启动都重跑一整套幽灵扫描 + 驱逐 + GC（全程持锁）。
        "error": "",
        "vacuum_error": "",
    }
    try:
        try:
            conn.execute(
                "INSERT INTO version_pages_fts(version_pages_fts) VALUES('optimize')"
            )
            result["fts_optimized"] += 1
        except sqlite3.DatabaseError as exc:
            log.debug("fts optimize skipped: %s", exc)
        conn.commit()

        page_size = int(conn.execute("PRAGMA page_size").fetchone()[0])
        page_count = int(conn.execute("PRAGMA page_count").fetchone()[0])
        free_pages = int(conn.execute("PRAGMA freelist_count").fetchone()[0])
        free_bytes = page_size * free_pages
        free_ratio = (free_pages / page_count) if page_count else 0.0
        result["free_bytes_before"] = free_bytes
        result["free_ratio_before"] = free_ratio

        if (
            free_pages > 0
            and free_bytes >= max(0, int(min_free_bytes))
            and free_ratio >= max(0.0, float(min_free_ratio))
        ):
            try:
                conn.execute("VACUUM")
                result["vacuumed"] = True
                log.info(
                    "versions.db vacuum reclaimed candidate space: %.1f MiB (%.1f%% freelist)",
                    free_bytes / (1024 * 1024),
                    free_ratio * 100,
                )
            except sqlite3.DatabaseError as exc:
                result["vacuum_error"] = f"{type(exc).__name__}: {exc}"
                log.warning("versions.db vacuum skipped: %s", exc)

        try:
            row = conn.execute("PRAGMA wal_checkpoint(TRUNCATE)").fetchone()
            result["checkpointed"] = row is None or int(row[0]) == 0
        except sqlite3.DatabaseError as exc:
            log.debug("wal checkpoint skipped: %s", exc)
        conn.commit()
    except Exception as exc:  # noqa: BLE001
        result["error"] = f"{type(exc).__name__}: {exc}"
    return result


def sweep_stale_migration_backups(
    *,
    max_age_sec: float = _MIGRATION_BACKUP_MAX_AGE_SEC,
    data_root: str | None = None,
    vault_root: str | None = None,
) -> int:
    """清理一次性迁移备份：data_dir 下 index.db*.bak、vault/backups/versions-pre-*.db。

    只删匹配明确迁移备份命名模式且 mtime 超过 max_age_sec 的普通文件；
    同目录其它文件（包括现行 versions.db / index.db）一律不动。
    """
    data_dir_path = Path(data_root) if data_root is not None else data_dir()
    backups_dir = (
        Path(vault_root) / "backups"
        if vault_root is not None
        else _vault_dir_no_create() / "backups"
    )
    candidates: list[Path] = []
    try:
        candidates.extend(p for p in data_dir_path.glob("index.db*.bak") if p.is_file())
    except OSError:
        pass
    try:
        if backups_dir.is_dir():
            candidates.extend(
                p for p in backups_dir.glob("versions-pre-*.db") if p.is_file()
            )
    except OSError:
        pass
    now = time.time()
    deleted = 0
    for path in candidates:
        try:
            if max_age_sec > 0 and now - path.stat().st_mtime < max_age_sec:
                continue
            path.unlink()
            deleted += 1
        except OSError:
            continue
    if deleted:
        log.info("swept %d stale migration backups", deleted)
    return deleted


def _copy_db_live(src_db: Path, dst_db: Path) -> None:
    """用 sqlite backup API 复制可能处于打开状态的库（普通 copy 对 WAL 活跃库不安全）。"""
    import sqlite3 as _sq

    src = _sq.connect(str(src_db))
    dst = _sq.connect(str(dst_db))
    try:
        src.backup(dst)
    finally:
        dst.close()
        src.close()


def _migration_files(root: Path) -> list[Path]:
    """Stable migration inventory, excluding SQLite's transient WAL/SHM pair."""
    return sorted(
        (
            path
            for path in root.rglob("*")
            if path.is_file() and not path.name.startswith("versions.db-")
        ),
        # Copy versions.db last.  A direct caller that failed to pause writers
        # then has the smallest possible race window, and the post-copy
        # inventory check catches any new manifest/object created meanwhile.
        key=lambda path: (path.name == "versions.db", str(path.relative_to(root))),
    )


def _same_file_bytes(left: Path, right: Path) -> bool:
    """Byte-for-byte comparison with bounded memory (size equality is insufficient)."""
    try:
        if left.stat().st_size != right.stat().st_size:
            return False
        with left.open("rb") as a, right.open("rb") as b:
            while True:
                a_chunk = a.read(_STREAM_CHUNK_BYTES)
                b_chunk = b.read(_STREAM_CHUNK_BYTES)
                if a_chunk != b_chunk:
                    return False
                if not a_chunk:
                    return True
    except OSError:
        return False


def _paths_overlap(left: Path, right: Path) -> bool:
    """Whether either directory is the same as or nested inside the other."""
    a = os.path.normcase(os.path.abspath(str(left)))
    b = os.path.normcase(os.path.abspath(str(right)))
    try:
        common = os.path.commonpath([a, b])
    except ValueError:
        return False  # different drives cannot be nested
    return common in {a, b}


def _migration_backup_path(src: Path) -> Path:
    stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
    base = src.with_name(f"{src.name}.migration-backup-{stamp}-{os.getpid()}")
    candidate = base
    counter = 1
    while candidate.exists():
        candidate = base.with_name(f"{base.name}-{counter}")
        counter += 1
    return candidate


def migrate_vault_dir(
    src: Path,
    dst: Path,
    progress_cb=None,
    *,
    keep_source_backup: bool = False,
    before_source_move=None,
) -> dict:
    """Safely move a complete vault to ``dst``.

    The destination is verified byte-for-byte, then the source directory is
    atomically renamed to a rollback backup.  A caller that also has to switch
    configuration/reopen connections can retain that backup until those steps
    succeed.  No recursive delete ever runs against the only known-good copy.
    """
    src = Path(os.path.abspath(str(src)))
    dst = Path(os.path.abspath(str(dst)))
    if not src.is_dir():
        raise ValueError(f"源目录不存在: {src}")
    if _paths_overlap(src, dst):
        raise ValueError("源目录与目标目录不能相同，也不能互相嵌套")
    dst.mkdir(parents=True, exist_ok=True)
    if any(dst.iterdir()):
        raise ValueError(f"目标目录非空: {dst}")

    with _VAULT_MIGRATION_LOCK:
        files = _migration_files(src)
        source_rel = [str(path.relative_to(src)) for path in files]
        total = len(files)
        copied = 0
        try:
            for source in files:
                rel = source.relative_to(src)
                target = dst / rel
                target.parent.mkdir(parents=True, exist_ok=True)
                if source.name == "versions.db":
                    _copy_db_live(source, target)
                else:
                    shutil.copy2(source, target)
                copied += 1
                if progress_cb and (copied % 50 == 0 or copied == total):
                    progress_cb(copied, total)

            current_rel = [str(path.relative_to(src)) for path in _migration_files(src)]
            destination_files = _migration_files(dst)
            destination_rel = [str(path.relative_to(dst)) for path in destination_files]
            if source_rel != current_rel or source_rel != destination_rel:
                raise RuntimeError(
                    "迁移校验失败（复制期间源版本库发生变化），已回滚目标目录"
                )

            for source in files:
                target = dst / source.relative_to(src)
                if source.name == "versions.db":
                    if not _sqlite_readable(target):
                        raise RuntimeError(
                            "迁移校验失败（新版本库无法打开或结构损坏），已回滚目标目录"
                        )
                    continue
                if not _same_file_bytes(source, target):
                    raise RuntimeError(
                        "迁移校验失败（文件不完整或内容不一致："
                        f"{source.relative_to(src)}），已回滚目标目录"
                    )
        except Exception:
            shutil.rmtree(dst, ignore_errors=True)
            raise

        dst_bytes = sum(path.stat().st_size for path in destination_files)
        backup = _migration_backup_path(src)
        try:
            # A live VersionManager keeps versions.db open.  Copying via the
            # SQLite backup API is safe with those handles, but Windows cannot
            # rename the source directory until they are closed.  Let the
            # manager close them only after every byte and the copied database
            # have passed verification, keeping the normal read path available
            # throughout the slow copy phase.
            if before_source_move is not None:
                before_source_move()
            os.replace(src, backup)
        except OSError as exc:
            shutil.rmtree(dst, ignore_errors=True)
            raise RuntimeError(
                f"迁移无法安全封存源版本库，源数据未删除：{exc}"
            ) from exc
        except Exception:
            shutil.rmtree(dst, ignore_errors=True)
            raise

        retained = str(backup)
        if not keep_source_backup:
            try:
                shutil.rmtree(backup)
                retained = ""
            except OSError:
                # Destination is already fully verified and source was moved
                # atomically.  A locked backup is harmless and recoverable; do
                # not turn success into a half-switched failure.
                log.warning("verified vault migrated; source backup retained: %s", backup)
        return {
            "files": len(files),
            "bytes": dst_bytes,
            "source_backup": retained,
        }


def _sqlite_readable(db_file: Path) -> bool:
    """迁移后的 versions.db 结构自检。

    它走的是 sqlite backup API（按页重建），体积本就与源不同，比字节没有意义；
    要验的是「这是一个完整可读的库」。quick_check 会校验页结构与完整性，
    足以逮住截断/损坏，又比 integrity_check 快得多（不做逐索引交叉校验）。
    不检查具体表名：本函数只负责目录搬迁的完整性，不替业务层判断库内容。
    """
    conn = None
    try:
        conn = sqlite3.connect(str(db_file))
        conn.execute("SELECT COUNT(*) FROM sqlite_master").fetchone()
        row = conn.execute("PRAGMA quick_check(1)").fetchone()
        return bool(row) and str(row[0]).lower() == "ok"
    except sqlite3.Error:
        return False
    finally:
        if conn is not None:
            conn.close()
