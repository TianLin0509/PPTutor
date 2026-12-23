"""跨字段找稿：词分散在文件名、文件夹名和正文里，也算找到。

旧规则要求所有词都在文件名里、或都在同一页正文里。真实的稿子很少这么配合：
「MSG 汇报」往往是文件名写着「汇报」、里面通篇讲 MSG；「工作交接 节能」一个词在
文件夹名、一个词在文件名。这一层逐个文件看「这几个词分别在哪里找到」，全部找齐才算。

只读现有索引，不改库结构。候选只看用户当前筛选的文档类型（几千份），不碰全盘文件名。
"""
from __future__ import annotations

import logging
import math
import os
import re
import sqlite3
import threading
import time
from collections.abc import Callable
from dataclasses import dataclass, field

from .config import CONTENT_EXTS, PPT_EXT
from .search_terms import Unit
from .text_tokenize import (
    SEPARATOR_CLASS,
    contains_exact_word,
    exact_word_pattern,
    normalize,
    short_word_pattern,
)

log = logging.getLogger(__name__)

#: 单个词在全库的页数统计上限：只用来估稀有度和切词，数到这里就够了。
COUNT_CAP = 2000
#: 这一层的墙钟预算。严格结果已经拿到手，这里宁可少补也不能让用户多等。
TIME_BUDGET_SEC = 0.4
#: 严格匹配一条都没有时多等一会儿：电脑正忙的时候，宁可慢一点也不能谎报「没有」。
EMPTY_BUDGET_SEC = 2.5
_MAX_CANDIDATE_ROWS = 60_000
_MAX_DETAILED = 40
_MAX_LISTED = 400

#: 路径里人人都有、不代表任何含义的目录段。
_NOISE_DIRS = frozenset({
    "users", "desktop", "documents", "downloads", "appdata", "roaming", "local", "locallow",
    "onedrive", "桌面", "文档", "下载", "welink_desktop", "wechat files", "xwechat_files",
    "msg", "file", "filestorage", "receivefile", "receivefiles", "temp", "tmp", "new folder", "新建文件夹",
})
_HEXISH_RE = re.compile(r"^[0-9a-f-]{12,}$")
_SEP_RE = re.compile(rf"{SEPARATOR_CLASS}+")


@dataclass
class SpreadHit:
    """一个「把词找齐了」的文件。"""

    file_id: int
    in_name: int                       # 位掩码：哪些词在文件名里
    in_dir: int                        # 哪些词在文件夹名里
    in_text: int                       # 哪些词在正文里
    covered: float                     # 必须词按稀有度加权后的覆盖率
    name_share: float
    mtime: float = 0.0
    missing: tuple[str, ...] = ()
    one_page: bool = False             # 名字里没有的词，在正文同一页里找齐了
    text_page: bool = False            # 不靠名字，正文同一页就找齐了
    pages: list = field(default_factory=list)   # [(page_no, 命中词数, raw, raw_norm)]


class Deadline:
    def __init__(self, seconds: float, cancel=None) -> None:
        self._end = time.monotonic() + seconds
        self._cancel = cancel

    def hit(self) -> bool:
        return time.monotonic() >= self._end or bool(self._cancel is not None and self._cancel())


def spans_separators(text: str) -> bool:
    """四个字以上才允许跨过分隔符去对：短词会把「调节-能力」认成「节能」。"""
    return len(text) >= 4 and not text.isascii()


def is_short_word(unit: Unit) -> bool:
    return unit.is_ascii and len(unit.norm) <= 2


def squeeze(text: str) -> str:
    """去掉分隔符：「【高级灰】文献」「红色系-国家」连着打也要能对上。"""
    return _SEP_RE.sub("", text)


def name_contains(haystack: str, unit: Unit, *, whole_word: bool) -> bool:
    if whole_word:
        return contains_exact_word(haystack, unit.norm)
    if is_short_word(unit):
        # 两个字母以内的英文按词认：AI 不能命中 main，但「2026Q3」里的 Q3 要认得出来
        return short_word_pattern(unit.norm).search(haystack) is not None
    return unit.norm in haystack


def _ext_params(exts) -> tuple[str, ...]:
    return tuple(sorted({e.lower() for e in (exts or (*CONTENT_EXTS, PPT_EXT)) if e}))


def meaningful_dirs(path: str) -> str:
    """路径里有含义的目录名（去掉盘符、用户目录、随机编号），小写、空格连接。"""
    parts = path.replace("/", "\\").casefold().split("\\")
    if len(parts) > 2 and parts[1] == "users":
        parts = parts[3:]
    return " \\ ".join(
        p for p in parts
        if p and not p.endswith(":") and p not in _NOISE_DIRS and not _HEXISH_RE.match(p)
    )


def _pages_match_files(conn: sqlite3.Connection, clause: str) -> set[int]:
    """某个词在哪些文件的正文里出现。走 rowid 映射表，不去读体积很大的正文内容表。"""
    return {
        row[0] for row in conn.execute(
            "SELECT DISTINCT m.file_id FROM pages_fts JOIN pages_fts_map AS m "
            "ON m.fts_rowid=pages_fts.rowid WHERE pages_fts MATCH ?",
            (clause,),
        )
    }


class CorpusCounter:
    """词在用户稿子里的出现页数（封顶），一次搜索内缓存。"""

    def __init__(self, conn: sqlite3.Connection, deadline: Deadline) -> None:
        self._conn = conn
        self._deadline = deadline
        self._cache: dict[str, int] = {}
        row = conn.execute("SELECT max(rowid) FROM pages_fts_map").fetchone() if self._mapped() else None
        self.total = max(1000, int((row and row[0]) or 0))

    def _mapped(self) -> bool:
        return self._conn.execute(
            "SELECT 1 FROM sqlite_master WHERE type='table' AND name='pages_fts_map'").fetchone() is not None

    def __call__(self, text: str) -> int:
        cached = self._cache.get(text)
        if cached is not None:
            return cached
        if self._deadline.hit():
            return 1
        clause = '"' + " ".join(text) + '"'
        value = 0
        for table in ("pages_fts", "file_names_fts"):
            value += self._conn.execute(
                f"SELECT count(*) FROM (SELECT rowid FROM {table} WHERE {table} MATCH ? LIMIT {COUNT_CAP})",
                (clause,),
            ).fetchone()[0]
        self._cache[text] = value
        return value


class Catalog:
    """当前筛选范围内全部文稿的名字与目录，供逐份核对「这个词在哪儿」。

    几千份稿子只占几 MB；库一有改动（PRAGMA data_version 变化）就重读，连接换了也重读。
    """

    __slots__ = ("ids", "names", "tight_names", "dirs", "mtimes", "paths", "dir_texts", "index")

    def __init__(self, conn: sqlite3.Connection, ext_values: tuple[str, ...]) -> None:
        self.ids: list[int] = []
        self.names: list[str] = []
        self.tight_names: list[str] = []      # 去掉分隔符的名字，只给四字以上的中文用
        self.paths: list[str] = []
        self.mtimes: list[float] = []
        self.dirs: list[int] = []
        self.dir_texts: list[str] = []
        known: dict[str, int] = {}
        for fid, path, name, name_norm, mtime in conn.execute(
            "SELECT id, path, name, name_norm, mtime FROM files "
            f"WHERE lower(ext) IN ({','.join('?' * len(ext_values))}) LIMIT {_MAX_CANDIDATE_ROWS}",
            ext_values,
        ):
            folder = path[: max(path.rfind("\\"), path.rfind("/")) + 1]
            slot = known.get(folder)
            if slot is None:
                slot = known[folder] = len(self.dir_texts)
                self.dir_texts.append(meaningful_dirs(folder))
            self.ids.append(fid)
            self.names.append(name_norm or normalize(name))
            self.tight_names.append(squeeze(self.names[-1]))
            self.paths.append(path)
            self.mtimes.append(float(mtime or 0.0))
            self.dirs.append(slot)
        self.index = {fid: pos for pos, fid in enumerate(self.ids)}


_catalog_lock = threading.Lock()
_catalog: tuple[tuple, Catalog] | None = None


def _load_catalog(conn: sqlite3.Connection, ext_values: tuple[str, ...]) -> Catalog:
    global _catalog
    # total_changes 覆盖「本连接自己写入」，data_version 覆盖「别的连接写入」
    key = (id(conn), conn.total_changes, conn.execute("PRAGMA data_version").fetchone()[0], ext_values)
    with _catalog_lock:
        if _catalog is not None and _catalog[0] == key:
            return _catalog[1]
    fresh = Catalog(conn, ext_values)
    with _catalog_lock:
        _catalog = (key, fresh)
    return fresh


def release_cache() -> None:
    """托盘闲置时归还内存；下次搜索自动重建（几十毫秒）。"""
    global _catalog
    with _catalog_lock:
        _catalog = None


class TextIndex:
    """一次搜索内复用的「某个词出现在哪些文件的正文里」。"""

    def __init__(self, conn: sqlite3.Connection) -> None:
        self._conn = conn
        self._files: dict[str, set[int]] = {}

    def files(self, unit: Unit) -> set[int]:
        found = self._files.get(unit.norm)
        if found is None:
            found = self._files[unit.norm] = _pages_match_files(self._conn, unit.clause)
        return found


def in_scope(path: str, scope: str) -> bool:
    """path 在 scope 目录里；``D:\\test`` 不算上旁边的 ``D:\\testold``。"""
    base = os.path.normcase(scope).rstrip("\\/")
    full = os.path.normcase(path)
    return full == base or full.startswith(base + os.sep)


def find(
    conn: sqlite3.Connection,
    units: list[Unit],
    *,
    text_index: TextIndex,
    exts=None,
    scope: str | None = None,
    whole_word: bool = False,
    across_separators: bool = True,
    min_cover: float = 1.0,
    skip: Callable[[int], bool] | None = None,
    deadline: Deadline,
) -> list[SpreadHit]:
    """返回把（足够多的）必须词找齐的文件，按覆盖率、文件名占比、时间粗排。"""
    required = [u for u in units if not u.optional]
    if not required:
        return []
    catalog = _load_catalog(conn, _ext_params(exts))
    if deadline.hit():
        return []
    # 只有一个必须词时，正文命中已由严格层完整给出，这里只补「文件夹名」这一路
    text_sets: list[set[int]] = []
    for unit in required:
        if deadline.hit():
            return []
        text_sets.append(text_index.files(unit) if len(required) > 1 else set())

    index = catalog.index
    in_text: dict[int, int] = {}
    in_name: dict[int, int] = {}
    dir_masks = [0] * len(catalog.dir_texts)
    df: list[int] = []
    for bit, unit in enumerate(required):
        if deadline.hit():
            return []
        flag = 1 << bit
        count = 0
        for fid in text_sets[bit]:
            pos = index.get(fid)
            if pos is not None:
                in_text[pos] = in_text.get(pos, 0) | flag
                count += 1
        tight = across_separators and spans_separators(unit.norm)
        for pos, name in enumerate(catalog.tight_names if tight else catalog.names):
            if unit.norm in name and name_contains(name, unit, whole_word=whole_word):
                if not in_text.get(pos, 0) & flag:
                    count += 1
                in_name[pos] = in_name.get(pos, 0) | flag
        for slot, text in enumerate(catalog.dir_texts):
            # 目录名噪声大：英文一律按整词认（ai 不命中 aiwork）
            if unit.norm in text and name_contains(text, unit, whole_word=unit.is_ascii or whole_word):
                dir_masks[slot] |= flag
        df.append(count)
    if deadline.hit():
        return []
    candidates = in_text.keys() | in_name.keys()
    if any(dir_masks):
        candidates = candidates | {pos for pos, slot in enumerate(catalog.dirs) if dir_masks[slot]}

    total = max(1, len(catalog.ids))
    weights = [math.log(1.0 + total / (1 + count)) for count in df]
    weight_sum = sum(weights) or 1.0
    full = (1 << len(required)) - 1
    out: list[SpreadHit] = []
    for pos in candidates:
        fid = catalog.ids[pos]
        name_mask = in_name.get(pos, 0)
        text_mask = in_text.get(pos, 0)
        mask = name_mask | text_mask
        dir_mask = dir_masks[catalog.dirs[pos]] if mask != full else 0
        mask |= dir_mask
        covered = 1.0
        if mask != full:
            if min_cover >= 1.0:
                continue
            covered = sum(w for bit, w in enumerate(weights) if mask >> bit & 1) / weight_sum
            if covered < min_cover:
                continue
        if skip is not None and skip(fid):
            continue
        if scope and not in_scope(catalog.paths[pos], scope):
            continue
        out.append(SpreadHit(
            file_id=fid, in_name=name_mask, in_dir=dir_mask, in_text=text_mask, covered=covered,
            mtime=catalog.mtimes[pos],
            name_share=sum(w for bit, w in enumerate(weights) if name_mask >> bit & 1) / weight_sum,
            missing=tuple(u.norm for bit, u in enumerate(required) if not mask >> bit & 1),
        ))
    out.sort(key=lambda h: (-h.covered, -h.name_share, -h.mtime))
    return out


def attach_pages(
    conn: sqlite3.Connection,
    hits: list[SpreadHit],
    units: list[Unit],
    *,
    normalizer: Callable[[str], str],
    whole_word: bool,
    deadline: Deadline,
) -> list[SpreadHit]:
    """给排在前面的文件找出最相关的几页，并用原文核验掉字级召回的假命中。"""
    required = [u for u in units if not u.optional]
    patterns = [
        exact_word_pattern(u.norm) if whole_word
        else short_word_pattern(u.norm) if is_short_word(u) else None
        for u in required
    ]
    full = (1 << len(required)) - 1
    kept: list[SpreadHit] = []
    opened = 0
    for hit in hits[:_MAX_LISTED]:
        if hit.in_text:
            # 只有要翻正文核验的才费时间；词全在名字里的不占名额
            if opened >= _MAX_DETAILED or deadline.hit():
                continue
            opened += 1
        found = 0
        pages = []
        outside = hit.in_name | hit.in_dir
        hit.one_page = outside == full
        if hit.in_text:
            for row in conn.execute(
                "SELECT page_no, raw_text FROM pages_raw WHERE file_id=? ORDER BY page_no", (hit.file_id,)
            ):
                raw = row["raw_text"] or ""
                if not raw:
                    continue
                text = normalizer(raw)
                squeezed = None
                mask = 0
                for bit, unit in enumerate(required):
                    if patterns[bit] is not None:
                        ok = patterns[bit].search(text) is not None
                    else:
                        ok = unit.norm in text
                        if not ok and not unit.is_ascii:
                            if squeezed is None:
                                squeezed = squeeze(text)
                            ok = unit.norm in squeezed
                    if ok:
                        mask |= 1 << bit
                if mask:
                    found |= mask
                    hit.one_page = hit.one_page or (mask | outside) == full
                    hit.text_page = hit.text_page or mask == full
                    pages.append((row["page_no"], mask.bit_count(), raw, text))
        real = hit.in_name | hit.in_dir | found
        claimed = hit.in_name | hit.in_dir | hit.in_text
        if real != claimed:
            # 字级索引召回的是「疑似」，原文里其实没有 → 不算找齐
            continue
        pages.sort(key=lambda p: (-p[1], p[0]))
        hit.pages = pages
        kept.append(hit)
    return kept
