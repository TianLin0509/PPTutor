"""检索：FTS5 内容命中 + 文件名命中，按相关度+修改时间排序，生成高亮片段。"""
from __future__ import annotations

import hashlib
import logging
import os
import re
import sqlite3
import unicodedata
import heapq
from collections import defaultdict
from collections.abc import Callable
from difflib import SequenceMatcher
from functools import lru_cache

from . import cluster, namequery, opened_files, search_relax, search_spread, search_terms
from .models import FileResult, SearchHit
from .ranking import (
    result_sort_key,
    sort_results as _core_sort_results,
)
from .text_tokenize import (
    SEPARATOR_CLASS, char_match, contains_exact_word, normalize, parse_query,
)

log = logging.getLogger(__name__)

# 排序权重
W_REL = 0.60      # 内容相关度（bm25）
W_RECENCY = 0.25  # 修改时间（越新越高）
#: 时间新鲜度按半衰期衰减，以本次结果里最新的一份为基准。原先按「最旧→最新」线性
#: 归一化：库里只要有一份十年前的稿子，近两年的新旧就几乎分不出差别——真实库里搜
#: 「新员工」，2022 年的稿子排在 2026 年 12 月的前面。
RECENCY_HALF_LIFE_SEC = 180 * 86400.0
W_NAME_RECENCY = 0.60   # 都在文件名里命中时，用户几乎总是要最近那份
W_TITLE = 0.35          # 封面 / 页标题命中：说明这份稿子就是讲这个的
W_OPENED = 0.35           # 最近在 PowerPoint 里打开过：同名同题的一堆里多半要这份
W_SPREAD_PAGES = 0.15   # 命中页数（饱和）：通篇在讲，胜过顺带一提
JUNK_NAME_PENALTY = 0.20
NAME_BONUS = 0.50  # 文件名命中加分
MAX_HITS_PER_FILE = 10
# 「任意文件名」模式的文件名 FTS 候选上限：全盘盘点后 3000 会稳定截断召回
ANY_FILE_NAME_LIMIT = 100_000
# SQLite 单语句变量上限 32766：id IN (...) 查询按此分批，留足余量
_ID_IN_BATCH = 10_000

_EXT_RE = re.compile(r"\.(pptx?|potx?|ppsx?)$", re.IGNORECASE)
_CAND_SPLIT_RE = re.compile(rf"{SEPARATOR_CLASS}+")
_TEXT_CAND_RE = re.compile(r"[A-Za-z][A-Za-z0-9_-]{2,40}|[0-9A-Za-z]{3,40}|[\u4e00-\u9fff]{2,12}")
# 只删标点/空白/下划线，保留所有 Unicode 字母数字。原先写死 [^0-9a-z 汉字]
# 会把 τ é ひ 一并抹掉，导致 query_exact 变空串、含希腊字母的命中永远评不到
# exact 档、只能落 partial（召回没问题，排序被压低）。
_COMPACT_RE = re.compile(rf"{SEPARATOR_CLASS}+")
_WS_RE = re.compile(r"\s+")
_ASCII_CASE_TOKEN_RE = re.compile(r"[A-Za-z0-9]+")
def _stem_name(name: str) -> str:
    return _EXT_RE.sub("", name or "").strip()


def _case_rank_needles(query: str) -> list[str]:
    """Extract cheap case-bearing tokens used only as a ranking signal.

    Recall and strict case-sensitive filtering keep using the full normalized
    pipeline. Default relevance merely needs to distinguish ``FINAL`` from
    ``final``; doing a second OpenCC pass over up to 3000 slide bodies would add
    needless CPU. NFKC handles full-width Latin text, and uncased Chinese does
    not affect a case comparison.
    """
    normalized = unicodedata.normalize("NFKC", query or "")
    # 全小写多半是图省事，不代表「只要小写」：搜 ai bp 不该让 AI BP.pptx 排到后面。
    # 用户特意按了 Shift 才算大小写信号。
    return [
        token
        for token in _ASCII_CASE_TOKEN_RE.findall(normalized)
        if any(ch.isupper() for ch in token)
    ]


def _candidate_parts(text: str) -> list[str]:
    parts: list[str] = []
    for p in _CAND_SPLIT_RE.split(text or ""):
        p = p.strip()
        if len(normalize(p)) >= 2:
            parts.append(p)
    return parts


#: _suggest_score 里「包含关系」最多能加的分。上界剪枝要扣掉它才仍是必要条件。
_SUGGEST_MAX_BONUS = 0.18


def _suggest_threshold(target_norm: str) -> float:
    if target_norm.isascii():
        return 0.72 if len(target_norm) <= 6 else 0.66
    return 0.54 if len(target_norm) <= 4 else 0.50


def _suggest_score(target_norm: str, cand_norm: str, weight: float) -> float:
    if not target_norm or not cand_norm or target_norm == cand_norm:
        return 0.0
    ratio = SequenceMatcher(None, target_norm, cand_norm).ratio()
    if target_norm in cand_norm or cand_norm in target_norm:
        ratio += 0.18
    # Very long candidates often look close only because they contain common words.
    length_penalty = min(abs(len(cand_norm) - len(target_norm)) / max(len(target_norm), 1), 1.4) * 0.08
    return ratio + weight - length_penalty


def suggest_queries(
    conn: sqlite3.Connection,
    query: str,
    *,
    limit: int = 3,
    max_files: int = 1200,
    max_pages: int = 1200,
    budget: search_relax.RelaxBudget | None = None,
) -> list[str]:
    """Return lightweight zero-result query suggestions.

    This is intentionally bounded and only called after a search misses. It uses
    filenames first, then a small recent-page text sample, so normal typing never
    pays this cost.
    """
    terms, phrases = parse_query(query)
    pieces = [p.strip() for p in (phrases + terms) if p.strip()]
    if not pieces:
        return []
    target = max(pieces, key=lambda p: len(normalize(p)))
    target_norm = normalize(target).strip()
    if len(target_norm) < 2 or (target_norm.isascii() and len(target_norm) < 3):
        return []

    best: dict[str, tuple[float, str]] = {}
    threshold = _suggest_threshold(target_norm)

    def add_candidate(value: str, *, weight: float) -> None:
        value = value.strip()
        cand_norm = normalize(value).strip()
        if len(cand_norm) < 2 or cand_norm == target_norm:
            return
        # 先用便宜的上界挡一道。real_quick_ratio()/quick_ratio() 都是 ratio() 的
        # 严格上界（只看长度、只看字符多重集），够不到门槛的候选压根不必跑
        # O(n·m) 的 ratio()。加分项只会让分数变高，所以扣掉最大加分再比就仍是
        # 必要条件，召回一条不少。
        # 真机 profile：这一层把 SequenceMatcher 从 67,263 次降到几百次。
        need = threshold - _SUGGEST_MAX_BONUS - weight
        if need > 0:
            matcher = SequenceMatcher(None, target_norm, cand_norm)
            if matcher.real_quick_ratio() < need or matcher.quick_ratio() < need:
                return
        score = _suggest_score(target_norm, cand_norm, weight)
        if score < threshold:
            return
        prev = best.get(cand_norm)
        if prev is None or score > prev[0]:
            best[cand_norm] = (score, value)

    budget = budget if budget is not None else search_relax.RelaxBudget()
    for row in conn.execute(
        "SELECT name FROM files ORDER BY mtime DESC LIMIT ?",
        (int(max_files),),
    ):
        if not budget.spend():
            break
        stem = _stem_name(row["name"])
        add_candidate(stem, weight=0.12)
        for part in _candidate_parts(stem):
            add_candidate(part, weight=0.06)

    # Content terms help when the filename is generic ("template.pptx") but the
    # user mistyped an in-slide term. The LIMIT keeps this a fallback, not a scan.
    for row in conn.execute(
        "SELECT raw_text FROM pages_raw WHERE raw_text IS NOT NULL AND raw_text<>'' "
        "ORDER BY file_id DESC, page_no LIMIT ?",
        (int(max_pages),),
    ):
        if not budget.spend():
            break
        raw = row["raw_text"] or ""
        for m in _TEXT_CAND_RE.finditer(raw):
            add_candidate(m.group(0), weight=0.0)

    suggestions: list[str] = []
    seen: set[str] = set()
    for _score, value in sorted(best.values(), key=lambda x: x[0], reverse=True):
        suggested = query.replace(target, value, 1) if target in query else value
        norm = normalize(suggested).strip()
        if norm and norm not in seen and norm != normalize(query).strip():
            seen.add(norm)
            suggestions.append(suggested)
        if len(suggestions) >= limit:
            break
    return suggestions


@lru_cache(maxsize=2048)
def _normalized_raw(raw: str) -> str:
    """Bounded hot-query cache; the raw string itself makes stale entries harmless."""
    return normalize(raw)


@lru_cache(maxsize=512)
def _normalized_raw_case_sensitive(raw: str) -> str:
    """Case-preserving counterpart used only after case-insensitive FTS recall."""
    return normalize(raw, case_sensitive=True)


def _normalized_for_verify(text: str, *, case_sensitive: bool) -> str:
    return (
        _normalized_raw_case_sensitive(text)
        if case_sensitive
        else _normalized_raw(text)
    )


def _compact_normalized(text: str, *, case_sensitive: bool = False) -> str:
    return _COMPACT_RE.sub("", normalize(text, case_sensitive=case_sensitive))


def _contains_compact_exact(text_norm: str, query_exact: str) -> bool:
    """Match the compact query through separators without ASCII prefix leaks."""
    if not query_exact:
        return False
    separator = rf"{SEPARATOR_CLASS}*"
    pattern = separator.join(re.escape(ch) for ch in query_exact)
    if query_exact[0].isascii() and query_exact[0].isalnum():
        pattern = r"(?<![0-9A-Za-z])" + pattern
    if query_exact[-1].isascii() and query_exact[-1].isalnum():
        pattern += r"(?![0-9A-Za-z])"
    return re.search(pattern, text_norm) is not None


def _full_query_phrase(
    terms: list[str],
    phrases: list[str],
    *,
    case_sensitive: bool,
) -> str:
    """Return the user's whole single- or multi-word query for classification.

    Unquoted ``AI SP`` remains an AND query for recall, but the contiguous phrase
    receives a harder ranking tier. A single explicit quoted phrase gets the same
    treatment. Mixed quoted/unquoted clauses keep their existing AND semantics.
    """
    value = ""
    if not phrases and terms:
        value = " ".join(terms)
    elif not terms and len(phrases) == 1:
        value = phrases[0]
    if not value:
        return ""
    return _WS_RE.sub(" ", normalize(value, case_sensitive=case_sensitive)).strip()


def _contains_full_phrase(text_norm: str, phrase_norm: str) -> bool:
    if not phrase_norm:
        return False
    text = _WS_RE.sub(" ", text_norm).strip()
    start = 0
    while True:
        pos = text.find(phrase_norm, start)
        if pos < 0:
            return False
        end = pos + len(phrase_norm)
        # FTS treats contiguous ASCII letters/digits as one token. Mirror that
        # boundary here so ``AI SP`` is not promoted by the prefix of ``AI SPARK``.
        # Chinese remains substring-based, preserving the existing character recall.
        left_ok = not (
            phrase_norm[0].isascii()
            and phrase_norm[0].isalnum()
            and pos > 0
            and text[pos - 1].isascii()
            and text[pos - 1].isalnum()
        )
        right_ok = not (
            phrase_norm[-1].isascii()
            and phrase_norm[-1].isalnum()
            and end < len(text)
            and text[end].isascii()
            and text[end].isalnum()
        )
        if left_ok and right_ok:
            return True
        start = pos + 1


def _snippet_from_raw(
    raw: str,
    needles: list[str],
    width: int = 34,
    *,
    raw_norm: str | None = None,
) -> str:
    if not raw:
        return ""
    raw = raw.replace("\n", " ")
    # 搜索召回阶段已经归一化过原文；复用它，避免为每条摘要再次跑 OpenCC。
    low = raw_norm.replace("\n", " ") if raw_norm is not None else _normalized_raw(raw)
    pos, hit_len = -1, 0
    for n in needles:
        if not n:
            continue
        i = low.find(n)
        if i >= 0:
            pos, hit_len = i, len(n)
            break
    if pos < 0:
        return raw[: width * 2].strip()
    start = max(0, pos - width)
    end = min(len(raw), pos + hit_len + width)
    rel = pos - start
    seg = raw[start:end]
    seg = seg[:rel] + "【" + seg[rel:rel + hit_len] + "】" + seg[rel + hit_len:]
    return ("…" if start > 0 else "") + seg + ("…" if end < len(raw) else "")


def _snippet(conn: sqlite3.Connection, file_id: int, page_no: int,
             needles: list[str], width: int = 34) -> str:
    """Compatibility wrapper for callers/tests; search() uses the joined raw row."""
    row = conn.execute(
        "SELECT raw_text FROM pages_raw WHERE file_id=? AND page_no=?",
        (file_id, page_no),
    ).fetchone()
    return _snippet_from_raw(row["raw_text"] if row and row["raw_text"] else "", needles, width)


def _raw_contains(conn, fid: int, page: int, nw: str) -> bool:
    """原文验证：归一化后的页原文里有没有这个连续子串（尊重标点，保证精度）。"""
    row = conn.execute(
        "SELECT raw_text FROM pages_raw WHERE file_id=? AND page_no=?", (fid, page)
    ).fetchone()
    return bool(row and row["raw_text"] and nw in _normalized_raw(row["raw_text"]))


def _first_verified_page(conn, fid: int, clause: str, nw: str) -> int | None:
    """跨页放宽用：找该文件里含此词、且原文连续子串验证通过的某页（作代表页/片段）。"""
    try:
        for r in conn.execute(
            "SELECT page_no FROM pages_fts WHERE pages_fts MATCH ? AND file_id=? LIMIT 50",
            (clause, fid)):
            if _raw_contains(conn, fid, r["page_no"], nw):
                return r["page_no"]
    except sqlite3.OperationalError:
        pass
    return None


def _text_contains(raw_norm: str, needle: str, *, exact_match: bool) -> bool:
    """原文核验。中文词允许被排版拆开（标题里手动换行、字间加空格），其余逐字比对。"""
    if exact_match:
        if contains_exact_word(raw_norm, needle):
            return True
    elif needle in raw_norm:
        return True
    pattern = _layout_break_pattern(needle)
    return pattern is not None and pattern.search(raw_norm) is not None


@lru_cache(maxsize=256)
def _layout_break_pattern(needle: str) -> re.Pattern[str] | None:
    """「智能调度方案」要能找到标题里写成「智能调度⏎方案」的那页。

    只放行空白，不放行标点；而且只在挨着中文的位置放行，英文单词和型号数字
    （3.5G / 35G、AI RAN / AIRAN）仍旧必须原样连续。
    """
    compact = _WS_RE.sub("", needle)
    if len(compact) < 2 or compact.isascii():
        return None
    parts = [re.escape(compact[0])]
    for left, right in zip(compact, compact[1:]):
        if not (left.isascii() and right.isascii()):
            parts.append(r"\s*")
        parts.append(re.escape(right))
    head = r"(?<![0-9A-Za-z])" if compact[0].isascii() and compact[0].isalnum() else ""
    tail = r"(?![0-9A-Za-z])" if compact[-1].isascii() and compact[-1].isalnum() else ""
    return re.compile(head + "".join(parts) + tail)


def _recall(
    conn,
    words: list[str],
    *,
    scope: str | None = None,
    exts: tuple[str, ...] | None = None,
    case_sensitive: bool = False,
    exact_match: bool = False,
) -> dict[int, list[tuple[int, float, str, str]]]:
    """字级 FTS5 召回 + 原文验证 → {file_id: [(page, rank)]}。

    同页（所有词都在一页）优先：用 FTS5 一次性 AND，**只返回全含的页**——天然被最稀有
    的词收窄，无需 per-term 限额（根治「常见词召回截断漏掉同时含稀有词的文件」假阴性）。
    多词无同页命中时放宽到「同一文件不同页」，低相关排后。原文验证保精度（不相邻不误中）。
    """
    pairs = [
        (char_match(w), normalize(w, case_sensitive=case_sensitive))
        for w in words
    ]
    pairs = [(c, nw) for c, nw in pairs if c]
    if not pairs:
        return {}
    clauses = [c for c, _ in pairs]
    nws = [nw for _, nw in pairs]
    # file_id -> (page_no, bm25 rank, raw text, normalized raw text)
    content: dict[int, list[tuple[int, float, str, str]]] = {}

    # 同页：一次 FTS5 AND，只命中所有词都在的页（选择性查询结果集很小，LIMIT 仅兜底）
    m_and = " AND ".join(clauses)
    # 类型/目录筛选必须在 LIMIT 前进入 SQL。旧实现先从全库截 3000 条、再在 Python
    # 里筛选，某一类型或目录被更高相关候选挤到第 3001 名后会稳定漏召回。
    predicates = ["pages_fts MATCH ?"]
    params: list[object] = [m_and]
    if scope:
        predicates.append("instr(lower(f.path), lower(?)) = 1")
        params.append(scope)
    ext_values = tuple(e.lower() for e in (exts or ()) if e)
    if ext_values:
        predicates.append(f"lower(f.ext) IN ({','.join('?' * len(ext_values))})")
        params.extend(ext_values)
    # Rank only lightweight hit identifiers, then fetch the 3000 selected texts.
    # The hidden FTS rank column streams the global top hits. Filtered cold
    # queries can be slower with that stream (it traverses unrelated hits), so
    # retain bm25 sorting for scope/type-filtered queries, still without texts.
    score = "bm25(pages_fts)" if scope or ext_values else "pages_fts.rank"
    order = "score" if scope or ext_values else "pages_fts.rank"
    sql = (
        "WITH hits AS MATERIALIZED ("
        f"SELECT pages_fts.file_id, pages_fts.page_no, {score} AS score "
        "FROM pages_fts JOIN files AS f ON f.id=pages_fts.file_id "
        f"WHERE {' AND '.join(predicates)} "
        "AND EXISTS (SELECT 1 FROM pages_raw AS p "
        "WHERE p.file_id=pages_fts.file_id AND p.page_no=pages_fts.page_no) "
        f"ORDER BY {order} LIMIT 3000) "
        "SELECT h.file_id, h.page_no, h.score AS rank, pr.raw_text "
        "FROM hits AS h JOIN pages_raw AS pr "
        "ON pr.file_id=h.file_id AND pr.page_no=h.page_no ORDER BY h.score"
    )
    try:
        for r in conn.execute(sql, tuple(params)):
            fid, pg = r["file_id"], r["page_no"]
            raw = r["raw_text"] or ""
            raw_norm = _normalized_for_verify(raw, case_sensitive=case_sensitive)
            if all(_text_contains(raw_norm, nw, exact_match=exact_match) for nw in nws):
                content.setdefault(fid, []).append((pg, r["rank"], raw, raw_norm))
    except sqlite3.OperationalError as e:
        db_error = str(e).casefold()
        # A lock/busy error is a database availability condition, not an empty
        # FTS result. Propagate it once so SearchWorker can clear the spinner
        # promptly; swallowing it makes the remaining fallback queries each
        # consume another busy-timeout window.
        if any(marker in db_error for marker in ("interrupted", "locked", "busy")):
            raise
        log.warning("FTS match failed %r: %s", m_and, e)

    # 多词只认「同一页」：所有词必须出现在同一页（上面同页 AND 已实现）。不再做「跨页放宽」
    # （A 在第 3 页、B 在第 50 页也算命中）——按用户要求，多词搜索更精准、避免结果过多。
    return content


def _recency(mtime: float, newest: float) -> float:
    return 0.5 ** (max(0.0, newest - mtime) / RECENCY_HALF_LIFE_SEC)


_JUNK_NAME_RE = re.compile(r"^(?:tmp[0-9a-z_]{6,}|~.*|[0-9a-f]{16,}|\d{1,4}|[0-9a-f-]{32,40})$")


def _is_junk_name(name: str) -> bool:
    """tmp9zepzltz.pptx、046.pptx 这类名字说明不了内容：同等条件下让位给有名字的那份。"""
    return _JUNK_NAME_RE.match(_stem_name(name).casefold()) is not None


def _title_strength(pages, needles: list[str]) -> float:
    """命中落在封面 → 1.0，落在某页标题 → 0.6，只在正文里 → 0。

    解析时没有单独存标题，用「该页第一行非空文字」近似；封面通常字少，整页都算。
    """
    best = 0.0
    for page_no, _rank, _raw, raw_norm in pages[:40]:
        text = raw_norm.strip()
        if page_no == 1 and len(text) <= 400:
            head, value = text, 1.0
        else:
            head, value = text.split("\n", 1)[0][:80], 0.6
        if value > best and all(n in head for n in needles):
            best = value
            if best >= 1.0:
                break
    return best


def _search_strict(conn: sqlite3.Connection, query: str, scope: str | None = None,
                   limit: int = 200, exts: tuple[str, ...] | None = None,
                   case_sensitive: bool = False,
                   group_similar: bool = True,
                   name_limit: int = 3000,
                   name_only: bool = False,
                   sort_keys=None,
                   descending: bool = False,
                   exact_match: bool = False) -> list[FileResult]:
    ext_filter = {e.lower() for e in exts} if exts else None  # 文件类型过滤；None=全部类型
    terms, phrases = parse_query(query)
    if not terms and not phrases:
        return []
    # 「AI & 最优化」里的 & 不含任何可检索的字，不能要求它必须出现
    terms = [t for t in terms if char_match(t)] or terms
    needles = [
        normalize(x, case_sensitive=case_sensitive)
        for x in (phrases + terms)
        if x.strip()
    ]
    case_needles = _case_rank_needles(query)
    has_case_signal = bool(case_needles)
    full_phrase = _full_query_phrase(
        terms, phrases, case_sensitive=case_sensitive)
    # 文件名搜索意图：整个 query 去扩展名，用于「完全/前缀匹配」加权（如搜 b.pptx → b）
    q_stem = normalize(query, case_sensitive=case_sensitive).strip()
    for _e in (".pptx", ".ppt"):
        if q_stem.casefold().endswith(_e):
            q_stem = q_stem[: -len(_e)]
            break

    # 字级召回 + 原文验证（精度）；多词必须在同一页共同出现。
    # name_only（任意文件名模式）：结果只保留文件名命中，内容召回纯空转，直接跳过。
    content = (
        {}
        if name_only
        else _recall(
            conn,
            terms + phrases,
            scope=scope,
            exts=exts,
            case_sensitive=case_sensitive,
            exact_match=exact_match,
        )
    )

    # 文件名命中：索引期维护 name_norm + file_names_fts。查询先走 FTS 收窄候选，再用
    # name_norm 字面子串做最终验证，避免每次搜索都把 files 全表拉到 Python 逐行 normalize。
    name_hits: set[int] = set()
    # 文件名按「中英文交界也算分词」核验：搜「AI人才」要能找到《AI范式下组织人才建设》，
    # 和用户手动加空格搜「AI 人才」一致；引号里的短语仍旧要求连续。
    name_units, _split = search_terms.literal_units(query)
    if case_sensitive:
        nterms = [
            normalize(t, case_sensitive=True) for t in (terms + phrases) if t.strip()
        ]
    else:
        nterms = [u.norm for u in name_units]
    if nterms:
        clauses = (
            [c for c in (char_match(t) for t in (terms + phrases)) if c]
            if case_sensitive else [u.clause for u in name_units]
        )
        if clauses:
            match = " AND ".join(clauses)
            try:
                name_predicates = ["file_names_fts MATCH ?"]
                name_params: list[object] = [match]
                if scope:
                    name_predicates.append("instr(lower(f.path), lower(?)) = 1")
                    name_params.append(scope)
                if ext_filter:
                    name_predicates.append(
                        f"lower(f.ext) IN ({','.join('?' * len(ext_filter))})")
                    name_params.extend(sorted(ext_filter))
                name_rows = conn.execute(
                    "SELECT f.id, f.name, f.name_norm "
                    "FROM file_names_fts JOIN files AS f ON f.id=file_names_fts.file_id "
                    f"WHERE {' AND '.join(name_predicates)} "
                    # LIMIT 截断必须有确定性序：否则常见词的召回丢弃是随机的
                    f"ORDER BY f.mtime DESC, f.id LIMIT {max(1, int(name_limit))}",
                    tuple(name_params),
                )
            except sqlite3.OperationalError as e:
                db_error = str(e).casefold()
                if any(marker in db_error for marker in ("interrupted", "locked", "busy")):
                    raise
                log.warning("filename fts match failed %r: %s", match, e)
                name_rows = ()
            for r in name_rows:
                nm = (
                    normalize(r["name"], case_sensitive=True)
                    if case_sensitive
                    else (r["name_norm"] or normalize(r["name"]))
                )
                if all(
                    contains_exact_word(nm, t) if exact_match
                    else t in nm or (
                        not phrases and search_spread.spans_separators(t) and t in search_spread.squeeze(nm))
                    for t in nterms
                ):
                    name_hits.add(r["id"])

    file_ids = set(content) | name_hits
    if not file_ids:
        return []

    # 相似稿归组是高阶功能。关闭时连旧 minhash 表也不读，避免基础搜索
    # 为低频能力承担额外查询和折叠语义。
    gmap = cluster.group_map(conn) if group_similar else {}

    rows: dict[int, sqlite3.Row] = {}
    # id IN (...) 单语句变量上限 32766：任意文件名模式候选可达 10 万，必须分批
    id_list = list(file_ids)
    for i in range(0, len(id_list), _ID_IN_BATCH):
        chunk = id_list[i:i + _ID_IN_BATCH]
        qmarks = ",".join("?" * len(chunk))
        for r in conn.execute(
            f"SELECT * FROM files WHERE id IN ({qmarks})", chunk
        ):
            rows[r["id"]] = r

    # 收集中间结果用于归一化
    raw_items = []  # (row, hits, name_hit, best_rank, recalled_pages)
    for fid in file_ids:
        row = rows.get(fid)
        if row is None:
            continue
        if scope and not search_spread.in_scope(row["path"], scope):
            continue
        if ext_filter is not None and (row["ext"] or "").lower() not in ext_filter:
            continue
        pages = sorted(content.get(fid, []), key=lambda x: x[1])  # rank 升序=更相关
        best_rank = pages[0][1] if pages else None
        hits = [
            SearchHit(pno, _snippet_from_raw(raw, needles, raw_norm=raw_norm))
            for pno, _rank, raw, raw_norm in pages[:MAX_HITS_PER_FILE]
        ]
        raw_items.append((row, hits, fid in name_hits, best_rank, pages))

    if not raw_items:
        return []

    ranks = [item[3] for item in raw_items if item[3] is not None]
    rmin, rmax = (min(ranks), max(ranks)) if ranks else (0.0, 0.0)
    mmax = max(item[0]["mtime"] for item in raw_items)

    def rel_norm(b: float | None) -> float:
        if b is None:
            return 0.0
        if rmax == rmin:
            return 1.0
        return (rmax - b) / (rmax - rmin)

    def rec_norm(m: float) -> float:
        return _recency(m, mmax)

    def name_bonus(name: str, name_norm: str | None = None) -> float:
        """文件名命中质量：完全匹配绝对优先（搜 b.pptx 时 b.pptx 居首），其余看占比。

        不再给「以查询词开头」单独加分：公司稿子的名字常以日期、项目名开头，词在前在后
        说明不了什么，却足以盖过两年的新旧差别。
        """
        nstem = _stem_name(name_norm or normalize(name))
        if q_stem and nstem == q_stem:
            return 2.0
        return NAME_BONUS + 0.05 * min(1.0, len(q_stem) / max(1, len(nstem)))

    query_exact = _compact_normalized(query, case_sensitive=case_sensitive)
    opened = opened_files.recent()
    results: list[FileResult] = []
    for row, hits, name_hit, best_rank, pages in raw_items:
        normalized_name = (
            normalize(row["name"], case_sensitive=True)
            if case_sensitive
            else (row["name_norm"] or normalize(row["name"]))
        )
        case_preserved_name = unicodedata.normalize("NFKC", row["name"] or "")
        filename_phrase = bool(
            name_hit
            and _contains_full_phrase(_stem_name(normalized_name), full_phrase)
        )
        content_phrase = bool(
            full_phrase
            and any(
                _contains_full_phrase(raw_norm, full_phrase)
                for *_head, raw_norm in pages
            )
        )
        filename_exact = bool(
            name_hit
            and query_exact
            and _COMPACT_RE.sub("", _stem_name(normalized_name)) == query_exact
        )
        content_exact = bool(
            query_exact
            and any(_contains_compact_exact(raw_norm, query_exact) for *_head, raw_norm in pages)
        )
        if name_hit:
            match_kind = (
                "filename_exact" if filename_exact
                else "filename_phrase" if filename_phrase
                else "partial"
            )
        else:
            match_kind = (
                "content_phrase" if content_phrase
                else "content_exact" if content_exact
                else "partial"
            )
        if not has_case_signal:
            case_exact = True
        elif name_hit:
            case_exact = bool(
                case_needles
                and all(needle in case_preserved_name for needle in case_needles)
            )
        else:
            case_exact = any(
                all(
                    needle in unicodedata.normalize("NFKC", raw)
                    for needle in case_needles
                )
                for _page_no, _rank, raw, _raw_norm in pages
            )
        if name_hit:
            score = (
                name_bonus(row["name"], normalized_name)
                + W_NAME_RECENCY * rec_norm(row["mtime"])
                + 0.03 * rel_norm(best_rank)
            )
        else:
            score = (
                W_REL * rel_norm(best_rank)
                + W_RECENCY * rec_norm(row["mtime"])
                + W_TITLE * _title_strength(pages, needles)
                + W_SPREAD_PAGES * min(1.0, len(pages) / 8)
            )
        score += W_OPENED * opened_files.strength(row["path"], opened)
        if _is_junk_name(row["name"]):
            score -= JUNK_NAME_PENALTY
        results.append(FileResult(
            file_id=row["id"], path=row["path"], name=row["name"], ext=row["ext"],
            mtime=row["mtime"], size=row["size"], page_count=row["page_count"],
            status=row["status"], score=score, name_hit=name_hit, hits=hits,
            match_kind=match_kind, case_exact=case_exact,
            content_hash=row["content_hash"] or "", group_id=gmap.get(row["id"]),
        ))

    # 相关度硬分层：文件名来源 > 内容来源；同来源内大小写一致 > 折叠命中，
    # 然后比较连续全字/分隔符压缩/部分命中的质量。
    # 修改时间仍进入 score，并作为最终 tie-breaker。这里与 UI 二次排序共用同一组件。
    # 版本组内标记“最新版”：文件名含 终稿/定稿/final/最终 优先，否则修改时间最新
    members: dict[int, list[FileResult]] = defaultdict(list)
    for r in results:
        if r.group_id is not None:
            members[r.group_id].append(r)
    for ms in members.values():
        def _latest_key(r: FileResult):
            n = r.name.lower()
            kw = any(k in n for k in ("终稿", "定稿", "final", "最终"))
            return (kw, r.mtime)
        max(ms, key=_latest_key).is_latest = True

    ordered = _core_sort_results(
        results,
        sort_keys or ("relevance",),
        descending=bool(descending),
    )
    return _collapse_copies(conn, ordered[:max(limit * 2, limit + 50)])[:limit]


def _is_exact_hash(value: str) -> bool:
    return bool(value and value.startswith("sha256:") and len(value) == len("sha256:") + 64)


def _member_ids(rows) -> tuple[int, ...]:
    return tuple(dict.fromkeys(i for r in rows for i in (r.file_id, *getattr(r, "_dup_ids", ()))))


def _collapse_exact_duplicates(results: list[FileResult]) -> list[FileResult]:
    """Collapse byte-identical PPTX copies into the first-ranked result.

    Search ranking has already decided which copy is most relevant for this query.
    We keep that row as the actionable primary path, while preserving all locations
    in duplicate_paths for UI display.
    """
    by_hash: dict[str, list[FileResult]] = defaultdict(list)
    for r in results:
        if _is_exact_hash(r.content_hash):
            by_hash[r.content_hash].append(r)

    duplicate_sets = {h: rs for h, rs in by_hash.items() if len(rs) > 1}
    for r in results:
        if not getattr(r, "_dup_ids", ()):   # 前一轮已经折叠出来的位置要留着
            r.duplicate_paths = []
    if not duplicate_sets:
        return results

    seen: set[str] = set()
    collapsed: list[FileResult] = []
    for r in results:
        group = duplicate_sets.get(r.content_hash)
        if not group:
            collapsed.append(r)
            continue
        if r.content_hash in seen:
            continue
        seen.add(r.content_hash)
        ordered = [r] + [x for x in group if x is not r]
        r.duplicate_paths = list(dict.fromkeys(
            path for x in ordered for path in (x.duplicate_paths or [x.path])))
        r._dup_ids = _member_ids(ordered)
        collapsed.append(r)
    return collapsed


_RELAX_TRIGGER_MAX_STRICT = 40
#: 模糊（编辑距离）比别名贵好几个量级，只在严格几乎没结果时才兜底。
_FUZZY_TRIGGER_MAX_STRICT = 3
_RELAX_VARIANT_LIMIT = 4
#: 严格结果少于这么多时，才把中文长串继续拆词去找。
_SEGMENT_TRIGGER = 15
#: 结果少于这么多时，才补「词散落在不同页」和「只找到其中几个词」的稿子。
_SCARCE_TRIGGER = 1
_LOOSE_MIN_COVER = 0.55
_LOOSE_LIMIT = 30


def _with_spread(conn, query, strict, *, scope, limit, exts, case_sensitive, group_similar,
                 sort_keys, descending, exact_match, cancel) -> list[FileResult]:
    """在严格结果之上补「词分散在文件名 / 文件夹 / 正文」的稿子。

    四步，越往后越宽，前面够用就不往后走：
      1. 用户自己分开的词（含中英文交界）在文件名、文件夹、正文里合起来找齐 —— 每个词都
         原样命中，视同正常结果参与排序；
      2. 中文长串按用户自己的语料拆词，再找齐；
      3. 词都有，但散在同一份稿子的不同页（2026-06 定过「多词只认同页」以免结果太多，
         所以只在结果很少时补，且排在最后）；
      4. 还是很少：只找到其中大部分词的，标明缺了哪个。
    """
    deadline = search_spread.Deadline(
        search_spread.TIME_BUDGET_SEC if strict else search_spread.EMPTY_BUDGET_SEC, cancel)
    units, joined = search_terms.literal_units(query)
    if not units or len(units) > search_terms.MAX_UNITS:
        return strict
    quoted = bool(parse_query(query)[1])     # 中文引号、书名号也算
    seen = set(_member_ids(strict))
    normalizer = lambda raw: _normalized_for_verify(raw, case_sensitive=False)  # noqa: E731
    found: list[FileResult] = []
    text_index = search_spread.TextIndex(conn)

    def stage(stage_units, *, kind: str, min_cover: float = 1.0, keep=None, cap: int = 0) -> None:
        hits = search_spread.find(
            conn, stage_units, text_index=text_index, exts=exts, scope=scope, whole_word=exact_match,
            across_separators=not quoted and not exact_match, min_cover=min_cover, skip=seen.__contains__, deadline=deadline)
        if keep is not None:
            hits = [h for h in hits if keep(h, len([u for u in stage_units if not u.optional]))]
        hits = search_spread.attach_pages(
            conn, hits, stage_units, normalizer=normalizer, whole_word=exact_match, deadline=deadline)
        if kind in ("cross", "split"):
            # 不在名字里的词必须同一页找齐；散在几页的是「词在不同页」，只在一条都没有时补
            hits = [h for h in hits if h.one_page]
        if cap:
            hits = hits[:cap]
        if not hits:
            return
        newest = max([h.mtime for h in hits] + [r.mtime for r in strict])
        required = [u for u in stage_units if not u.optional]
        full = (1 << len(required)) - 1
        ids = [h.file_id for h in hits]
        records = {r["id"]: r for r in conn.execute(
            f"SELECT * FROM files WHERE id IN ({','.join('?' * len(ids))})", ids)}
        for hit in hits:
            record = records.get(hit.file_id)
            if record is None:
                continue
            seen.add(hit.file_id)
            found.append(_spread_result(
                record, hit, required, full, kind=kind, newest=newest,
                query=query, case_sensitive=case_sensitive))

    def total() -> int:
        return len(strict) + len(found)

    def anchored(hit, _n) -> bool:
        return bool(hit.in_name or hit.in_dir)

    # 大小写敏感是用户明确要的「逐字一致」，这里的核验不区分大小写，不能掺进去
    if case_sensitive:
        return strict
    marked = search_terms.mark_fillers(units)
    # 只打了一个词（或没加空格）而结果已经够多时，说明原样就搜得到，不必再花时间
    if (len(units) == 1 and search_spread.is_short_word(units[0])
            and total() >= _RELAX_TRIGGER_MAX_STRICT):
        # 单搜「Q3」：全文索引按整串切词，认不出「2026Q3-…」。结果再多也要从名字里补上
        stage(units, kind="cross", keep=lambda hit, _n: bool(hit.in_name))
    elif len(query.split()) > 1 or total() < _RELAX_TRIGGER_MAX_STRICT:
        # 「AI人才」这种连写：正文同一页里分开出现也算，用户自己分开的词同页命中严格层已给全
        stage(units, kind="cross", keep=None if joined else anchored)
    # 引号 = 逐字连续；精确匹配 = 先严格，只有一条都没有时才放宽
    widen_below = _SCARCE_TRIGGER if exact_match else _SEGMENT_TRIGGER
    if (any(u.optional for u in marked) and not quoted and not deadline.hit()
            and (not exact_match or total() < widen_below)):
        # 「MSG 胶片」「关于节能的材料」：去掉顺口带上的词，等于直接搜剩下的词
        core = " ".join(u.norm for u in marked if not u.optional)
        for row in _search_strict(
                conn, core, scope=scope, limit=limit, exts=exts, group_similar=group_similar,
                exact_match=exact_match):
            if row.file_id not in seen:
                seen.update(_member_ids([row]))
                if exact_match:
                    row.relaxed, row.relaxed_kind, row.match_kind = True, "loose", "spread_loose"
                    row.relaxed_query = core
                    row.relaxed_missing = " ".join(u.norm for u in marked if u.optional)
                found.append(row)
        if total() < widen_below:
            stage(marked, kind="cross", keep=anchored)
    segmented = marked
    if total() < widen_below and not quoted and not deadline.hit():
        counter = search_spread.CorpusCounter(conn, deadline)
        segmented = search_terms.segmented_units(marked, counter, total=counter.total)
        if segmented is not marked:
            stage(segmented, kind="split")
    if total() < _SCARCE_TRIGGER and len([u for u in segmented if not u.optional]) > 1:
        stage(segmented, kind="pages")
        if total() < _SCARCE_TRIGGER and not exact_match:
            stage(segmented, kind="loose", min_cover=_LOOSE_MIN_COVER, cap=_LOOSE_LIMIT)
    if not found:
        return strict
    return _collapse_copies(conn, _core_sort_results(
        strict + found, sort_keys or ("relevance",), descending=bool(descending)))[:max(1, int(limit))]


def _spread_result(record, hit, required, full, *, kind, newest, query, case_sensitive) -> FileResult:
    all_in_name = hit.in_name == full
    if kind == "cross" and not (hit.in_name or hit.in_dir):
        kind = "split"                      # 连写的词在正文同一页里是分开的
    snippet_needles = sorted((u.norm for u in required), key=len, reverse=True)
    shown = [
        SearchHit(page_no, _snippet_from_raw(raw, snippet_needles, raw_norm=raw_norm))
        for page_no, _count, raw, raw_norm in hit.pages[:MAX_HITS_PER_FILE]
    ]
    pages = [(page_no, 0.0, raw, raw_norm) for page_no, _count, raw, raw_norm in hit.pages]
    # 词在文件夹名里最弱（一个目录会带出一整批），在文件名里最强
    score = (
        0.60 * hit.name_share
        + W_NAME_RECENCY * _recency(record["mtime"], newest)
        + W_TITLE * _title_strength(pages, [u.norm for u in required if u.norm not in hit.missing][:1])
        + W_SPREAD_PAGES * min(1.0, len(hit.pages) / 8)
        + 0.60 * (hit.covered - 1.0)
        + W_OPENED * opened_files.strength(record["path"], opened_files.recent())
        - (JUNK_NAME_PENALTY if _is_junk_name(record["name"]) else 0.0)
    )
    result = FileResult(
        file_id=record["id"], path=record["path"], name=record["name"], ext=record["ext"],
        mtime=record["mtime"], size=record["size"], page_count=record["page_count"],
        status=record["status"], score=score, name_hit=False, hits=shown,
        match_kind="partial", case_exact=True, content_hash=record["content_hash"] or "",
    )
    if kind == "cross" and all_in_name:
        result.name_hit = True              # 「AI人才」→《AI范式下组织人才建设》：词都在名字里
        result.score += NAME_BONUS
    elif kind == "cross":
        # 有词在文件名里 → 和「同页命中」同档按分数比；只靠文件夹名凑齐的排其后
        result.match_kind = "cross_name" if hit.in_name else "cross_folder"
    else:
        result.relaxed = True
        result.relaxed_kind = kind
        result.relaxed_query = " ".join(u.norm for u in required if u.norm not in hit.missing)
        result.match_kind = f"spread_{kind}"
        if hit.missing:
            result.relaxed_missing = " ".join(hit.missing)
        result.name_hit = all_in_name
    # 「仅正文」模式要的是正文里就找得齐的，靠名字、文件夹凑上的不算
    by_name = (hit.in_name | hit.in_dir) & ~hit.in_text
    result._text_only = hit.text_page if kind in ("cross", "split") else not by_name
    return result


_COPY_MARK_RE = re.compile(
    r"^(?:\d{8}[-_]\d{6}[-_])+|(?:\s*[(（]\d{1,3}[)）]|\s*-\s*副本(?:\s*[(（]\d+[)）])?|\s*-\s*copy)+$",
    re.IGNORECASE)
_COPY_MIN_TEXT = 200


def _copy_family(name: str) -> str:
    """去掉「(1)」「- 副本」和转存时加的时间戳前缀后的名字。"""
    stem = _stem_name(name).casefold()
    return _COPY_MARK_RE.sub("", stem).strip() or stem


_DIGEST_CACHE: dict[tuple[int, str], str] = {}


def _deck_text_digest(conn, file_id: int, fingerprint: str = "") -> str:
    key = (file_id, fingerprint)
    cached = _DIGEST_CACHE.get(key) if fingerprint else None
    if cached is not None:
        return cached
    value = _read_text_digest(conn, file_id)
    if fingerprint:
        if len(_DIGEST_CACHE) >= 8192:
            _DIGEST_CACHE.clear()
        _DIGEST_CACHE[key] = value
    return value


def _read_text_digest(conn, file_id: int) -> str:
    digest = hashlib.sha256()
    size = 0
    for (raw,) in conn.execute(
            "SELECT raw_text FROM pages_raw WHERE file_id=? ORDER BY page_no", (file_id,)):
        text = raw or ""
        size += len(text)
        digest.update(text.encode("utf-8", "surrogatepass") + b"\x00")
    # 图片为主、几乎没字的稿子，文字相同说明不了是同一份
    return digest.hexdigest() if size >= _COPY_MIN_TEXT else ""


def _collapse_copies(conn, results: list[FileResult]) -> list[FileResult]:
    """同一份稿子的多个拷贝合成一条，其余位置放进 duplicate_paths。

    字节完全一致的早就合并了；收发、转存过的拷贝字节会变，旧逻辑照单全列——真实库里
    搜「P2E」，前七条是同一份稿子。这里要求逐页文字完全一致、页数一致，并且名字只差
    「(1)」「副本」「时间戳前缀」或其中一个是临时名，才认定是拷贝。
    """
    results = _collapse_exact_duplicates(results)
    buckets: dict[int, list[FileResult]] = defaultdict(list)
    for row in results:
        if row.page_count and row.status == "ok":
            buckets[row.page_count].append(row)
    head_of: dict[int, FileResult] = {}
    for rows in buckets.values():
        families = {id(r): _copy_family(r.name) for r in rows}
        junk = [r for r in rows if _is_junk_name(r.name)]
        by_family: dict[str, list[FileResult]] = defaultdict(list)
        for r in rows:
            by_family[families[id(r)]].append(r)
        suspects = rows if junk and len(rows) > 1 else [
            r for group in by_family.values() if len(group) > 1 for r in group]
        if len(suspects) < 2:
            continue
        by_text: dict[str, list[FileResult]] = defaultdict(list)
        for r in suspects:
            digest = _deck_text_digest(conn, r.file_id, r.content_hash)
            if not digest and r.content_hash:
                # 几乎没字的稿子：大小和修改时间都一样（内容指纹相同）才算拷贝
                digest = f"stat:{r.content_hash}:{families[id(r)]}"
            if digest:
                by_text[digest].append(r)
        for group in by_text.values():
            named = [r for r in group if not _is_junk_name(r.name)]
            for family_rows in _copy_groups(group, named, families):
                if len(family_rows) > 1:
                    head = next((r for r in family_rows if r in named), family_rows[0])
                    for r in family_rows:
                        head_of[r.file_id] = head
    if not head_of:
        return results
    out: list[FileResult] = []
    emitted: set[int] = set()
    members: dict[int, list[FileResult]] = defaultdict(list)
    for r in results:
        head = head_of.get(r.file_id)
        if head is not None:
            members[head.file_id].append(r)
    for r in results:
        head = head_of.get(r.file_id, r)
        if head.file_id in emitted:
            continue
        emitted.add(head.file_id)
        group = members.get(head.file_id)
        if group:
            paths = list(head.duplicate_paths or [head.path])
            for other in group:
                for path in (other.duplicate_paths or [other.path]):
                    if path not in paths:
                        paths.append(path)
            head.duplicate_paths = paths
            head._dup_ids = _member_ids(group)
        out.append(head)
    return out


def _copy_groups(group, named, families) -> list[list[FileResult]]:
    """文字相同的一组里，按名字家族分开；临时名的并进第一个有名字的家族。"""
    by_family: dict[str, list[FileResult]] = {}
    for r in named:
        by_family.setdefault(families[id(r)], []).append(r)
    loose = [r for r in group if r not in named]
    if not by_family:
        return [loose]
    next(iter(by_family.values())).extend(loose)
    return list(by_family.values())


def _mark_relaxed(result: FileResult, relaxation: search_relax.Relaxation) -> FileResult:
    result.relaxed = True
    result.relaxed_kind = relaxation.kind
    result.relaxed_query = relaxation.value
    result.match_kind = (
        f"filename_{relaxation.kind}" if result.name_hit
        else f"content_{relaxation.kind}"
    )
    return result


def _fuzzy_ppt_results(
    conn: sqlite3.Connection,
    query: str,
    *,
    scope: str | None,
    exts: tuple[str, ...] | None,
    group_similar: bool,
    name_only: bool,
    candidate_limit: int = 300,
    budget: search_relax.RelaxBudget | None = None,
) -> list[FileResult]:
    """Use strict n-gram anchors to find, then Unicode similarity to verify."""
    anchors = search_relax.fuzzy_anchors(query)
    if not anchors:
        return []
    budget = budget if budget is not None else search_relax.RelaxBudget()
    best: dict[int, tuple[float, FileResult]] = {}
    normalized_anchors = [normalize(anchor) for anchor in anchors]
    for anchor in anchors:
        if budget.exhausted:
            break
        for row in _search_strict(
            conn,
            anchor,
            scope=scope,
            limit=candidate_limit,
            exts=exts,
            case_sensitive=False,
            group_similar=group_similar,
            name_limit=candidate_limit,
            name_only=name_only,
        ):
            if budget.exhausted:
                break
            name_score = search_relax.fuzzy_name_score(
                query, row.name, budget=budget, anchors=anchors)
            content_score = 0.0
            fuzzy_hits: list[SearchHit] = []
            if not name_only:
                for hit in row.hits:
                    if budget.exhausted:
                        break
                    raw_row = conn.execute(
                        "SELECT raw_text FROM pages_raw WHERE file_id=? AND page_no=?",
                        (row.file_id, hit.page_no),
                    ).fetchone()
                    raw = str(raw_row["raw_text"] or "") if raw_row else ""
                    score = search_relax.fuzzy_text_score(
                        query, raw, budget=budget, anchors=anchors)
                    if score:
                        content_score = max(content_score, score)
                        fuzzy_hits.append(SearchHit(
                            hit.page_no,
                            _snippet_from_raw(raw, normalized_anchors),
                        ))
            score = max(name_score, content_score)
            if not score:
                continue
            row.name_hit = bool(name_score)
            row.hits = fuzzy_hits[:MAX_HITS_PER_FILE]
            if not row.name_hit and not row.hits:
                continue
            row.score += score
            row.case_exact = True
            _mark_relaxed(row, search_relax.Relaxation(query, "fuzzy"))
            previous = best.get(row.file_id)
            if previous is None or score > previous[0]:
                best[row.file_id] = (score, row)
    return [item[1] for item in best.values()]


def search(conn: sqlite3.Connection, query: str, scope: str | None = None,
           limit: int = 200, exts: tuple[str, ...] | None = None,
           case_sensitive: bool = False,
           group_similar: bool = True,
           name_limit: int = 3000,
           name_only: bool = False,
           sort_keys=None,
           descending: bool = False,
           enable_relaxed: bool = True,
           exact_match: bool = False,
           cancel=None) -> list[FileResult]:
    """Strict results plus bounded automatic aliases/typo correction.

    ``exact_match``（界面上的「精确匹配」）：英文/数字按整词核验，且不做任何联想。

    Relaxed results are concatenated after the complete strict tier even when
    the user selects another secondary sort.  This is the hard product promise:
    fuzzy recall can fill an empty/short result set, never steal the first row.
    """
    strict = _search_strict(
        conn, query, scope=scope, limit=limit, exts=exts,
        case_sensitive=case_sensitive, group_similar=group_similar,
        name_limit=name_limit, name_only=name_only,
        sort_keys=sort_keys, descending=descending,
        exact_match=exact_match,
    )
    if enable_relaxed and not name_only and conn is not None:
        try:
            strict = _with_spread(
                conn, query, strict, scope=scope, limit=limit, exts=exts,
                case_sensitive=case_sensitive, group_similar=group_similar,
                sort_keys=sort_keys, descending=descending,
                exact_match=exact_match, cancel=cancel,
            )
        except sqlite3.OperationalError as exc:
            if any(m in str(exc).casefold() for m in ("interrupted", "locked", "busy")):
                raise
            log.warning("cross-field search unavailable: %s", exc)
    # 「缺了某个词」「词在不同页」都不算真找到了：不该挡住别名和错字纠正，也不能排在它们前面
    everything = strict
    partial = [r for r in everything if r.relaxed_kind in ("loose", "pages")]
    strict = [r for r in everything if r.relaxed_kind not in ("loose", "pages")]
    if (
        not enable_relaxed
        or exact_match
        or len(strict) >= max(1, int(limit))
        or len(strict) > _RELAX_TRIGGER_MAX_STRICT
        or not search_relax.is_relaxable_query(query)
    ):
        return everything
    partial_ids = set(_member_ids(partial))
    # 词其实都有、只是散在不同页，说明没打错字，用不着猜
    typed_right = any(r.relaxed_kind == "pages" for r in partial)

    # 三条打分路径（建议库 / PPT 名字 / PPT 正文）共用一份预算，
    # 免得各自限一次、合起来还是超。
    budget = search_relax.RelaxBudget(cancel=cancel)
    if (search_relax.alias_expansions(query)
            or typed_right or len(strict) > _FUZZY_TRIGGER_MAX_STRICT):
        # 建议库要扫 1200 个文件名 + 1200 页正文，只在「严格几乎没结果」时才值得。
        suggestions = []
    else:
        try:
            suggestions = suggest_queries(conn, query, limit=3, budget=budget)
        except Exception:  # noqa: BLE001 relaxation must never break strict search
            log.debug("query suggestion fallback failed", exc_info=True)
            suggestions = []
    relaxations = search_relax.automatic_relaxations(query, suggestions)
    seen = set(_member_ids(strict))
    # ``name_limit`` is a public candidate cap used by the legacy SQLite
    # filename path.  Automatic relaxation must not silently bypass it by
    # issuing several independent strict searches (or by using fuzzy anchors).
    # Content-only matches do not consume this budget, preserving the original
    # meaning of the parameter.
    remaining_name_slots = max(
        0,
        max(1, int(name_limit)) - sum(1 for row in strict if row.name_hit),
    )
    relaxed: list[FileResult] = []
    for relaxation in relaxations[:_RELAX_VARIANT_LIMIT]:
        rows = _search_strict(
            conn, relaxation.value, scope=scope, limit=limit, exts=exts,
            case_sensitive=False, group_similar=group_similar,
            name_limit=name_limit, name_only=name_only,
            sort_keys=sort_keys, descending=descending,
        )
        for row in rows:
            if row.file_id in seen:
                continue
            if row.name_hit and remaining_name_slots <= 0:
                continue
            seen.add(row.file_id)
            relaxed.append(_mark_relaxed(row, relaxation))
            if row.name_hit:
                remaining_name_slots -= 1

    # Alias/suggester expansion handles known terms.  N-gram anchors extend the
    # same automatic behavior to old filenames/slide bodies outside the bounded
    # suggestion sample, while final similarity prevents anchor-only false hits.
    #
    # 别名很便宜（几次普通检索），模糊匹配很贵（逐条编辑距离），所以两者的触发
    # 门槛不同：别名沿用 _RELAX_TRIGGER_MAX_STRICT，模糊只在「严格几乎没结果」
    # 时才兜底。原来两者共用 40 这个门槛，等于用户边打字边搜的每一个中间态都要
    # 付一次最贵的路径——真机实测 0.1 毫秒的查询被拖到 51 秒。
    for row in ([] if typed_right or len(strict) > _FUZZY_TRIGGER_MAX_STRICT else _fuzzy_ppt_results(
        conn,
        query,
        scope=scope,
        exts=exts,
        group_similar=group_similar,
        name_only=name_only,
        budget=budget,
    )):
        if row.file_id in seen or row.file_id in partial_ids:   # 「缺哪个词」比「可能相似」说得清楚
            continue
        if row.name_hit and remaining_name_slots <= 0:
            continue
        seen.add(row.file_id)
        relaxed.append(row)
        if row.name_hit:
            remaining_name_slots -= 1

    if partial:
        relaxed.extend(r for r in partial if r.file_id not in seen)
    if not relaxed:
        return strict
    relaxed = _collapse_exact_duplicates(_core_sort_results(
        relaxed, sort_keys or ("relevance",), descending=bool(descending)))
    return (strict + relaxed)[:max(1, int(limit))]


# ---------------------------------------------------------------- 全盘文件名（namestore）

def _split_relaxations(query: str) -> list[search_relax.Relaxation]:
    """「AI人才」→「AI 人才」、「MSG 胶片」→「MSG」：全部文件范围没有正文语料，只做这两种。"""
    units, _split = search_terms.literal_units(query)
    value = " ".join(u.norm for u in search_terms.mark_fillers(units) if not u.optional)
    if not value or value == normalize(query).strip():
        return []
    return [search_relax.Relaxation(value, "split")]


def search_names(store, query: str, *, limit: int = 200,
                 recall_limit: int = ANY_FILE_NAME_LIMIT,
                 scope: str | None = None,
                 exts: tuple[str, ...] | None = None,
                 case_sensitive: bool = False,
                 exists: Callable[[str], bool] = os.path.exists,
                 sort_keys=None,
                 descending: bool = False,
                 cancel=None,
                 enable_relaxed: bool = True,
                 exact_match: bool = False) -> list[FileResult]:
    """「全部文件」范围的搜索：只认文件名，数据来自平铺索引而不是 SQLite。

    刻意长在 search.py 里而不是单开一个模块：打分要素（name_bonus、match_kind、
    case_exact、relevance_components 的排序口径）必须与内容搜索**逐条一致**，
    抄一份到别处的结局一定是两边慢慢漂开。这里直接复用上面那些私有函数。

    file_id 给的是「按名次递减的负数」。三个理由，缺一不可：
      · 负数 → 那两处 `WHERE file_id=?` 的查询（页标题、复制本页文字）必然查空，
        而不是撞上某个真实 PPT 的行、把别人的内容显示成这个文件的；
      · 每条不同 → search.py 与 ui/result_utils.py 都拿 f"s{file_id}" 当归组桶键，
        全体共用一个 id 会让所有文件名结果塌进同一个桶、被整体提到首条的位置，
        排序当场作废；
      · 不入库、不持久化 → 全应用没有任何地方存过 file_id，用完即弃是安全的。
    """
    # 这个范围用 Everything 那套语法（通配符 / ext: / size: / dm: / | / !），
    # 而不是 PPT 内容搜索的 parse_query——两者的用户习惯完全不同。
    # 语法写错时当零结果处理，不能让搜索线程抛异常。
    stores = [store] if not isinstance(store, (list, tuple)) else list(store)
    stores = [st for st in stores if st is not None]
    if not stores:
        return []
    keep = max(1, int(limit))
    ext_filter = {e.lower() for e in exts} if exts else None
    keys = (sort_keys,) if isinstance(sort_keys, str) else tuple(sort_keys or ("relevance",))
    explicit_sort = bool(keys and keys[0] != "relevance")

    # Later stores (the live overlay) replace older metadata/name state even if
    # the new name no longer matches the query. Reuse compact exact membership
    # indices; copying their full paths into suffix sets defeats the memory bound.
    suffix_overrides = [() for _ in stores]
    running = ()
    for pos in range(len(stores) - 1, -1, -1):
        suffix_overrides[pos] = running
        if pos > 0:
            st = stores[pos]
            running = (*running, st.path_keys())

    def row_from(st, i):
        path, name, size, mtime, is_dir = st.entry(i)
        if scope:
            try:
                if os.path.commonpath([
                    os.path.normcase(os.path.abspath(path)),
                    os.path.normcase(os.path.abspath(scope)),
                ]) != os.path.normcase(os.path.abspath(scope)):
                    return None
            except ValueError:
                return None
        ext = "" if is_dir else os.path.splitext(name)[1].lower()
        if ext_filter is not None and (is_dir or ext not in ext_filter):
            return None
        return (path, name, ext, int(size), float(mtime), bool(is_dir))

    def iter_rows(parsed, *, unlimited: bool):
        for pos, st in enumerate(stores):
            ordinals = (
                st.iter_search(parsed, scope=scope or "", cancel=cancel)
                if unlimited else
                st.search(parsed, limit=max(1, int(recall_limit)),
                          scope=scope or "", cancel=cancel)
            )
            for i in ordinals:
                row = row_from(st, i)
                if row is None:
                    continue
                path_key = os.path.normcase(row[0])
                if any(path_key in index for index in suffix_overrides[pos]):
                    continue
                yield row

    def build_results(rows, effective_query: str, *, relaxation=None,
                      fuzzy_scores: dict[str, float] | None = None):
        rows = list(rows)
        if not rows:
            return []
        terms, phrases = parse_query(effective_query)
        q_norm = (effective_query.strip() if case_sensitive and relaxation is None
                  else namequery.fold(effective_query).strip())
        q_stem = os.path.splitext(q_norm)[0] or q_norm
        full_phrase = _full_query_phrase(
            terms, phrases, case_sensitive=case_sensitive and relaxation is None)
        query_exact = _compact_normalized(
            effective_query, case_sensitive=case_sensitive and relaxation is None)
        case_needles = _case_rank_needles(effective_query)
        has_case_signal = bool(case_needles)
        mmax = max(row[4] for row in rows)

        def rec_norm(value: float) -> float:
            return _recency(value, mmax)

        opened = opened_files.recent()
        built: list[FileResult] = []
        for ordinal, (path, name, ext, size, mtime, is_dir) in enumerate(rows, start=1):
            normalized_name = namequery.fold(name)
            stem = os.path.splitext(normalized_name)[0] or normalized_name
            case_preserved_name = namequery.fold(name, case_sensitive=True)
            if q_norm and (normalized_name == q_norm or stem == q_stem):
                bonus = 2.0
            elif q_norm and (normalized_name.startswith(q_norm) or stem.startswith(q_stem)):
                bonus = 1.0
            else:
                bonus = NAME_BONUS
            if relaxation is not None:
                match_kind = f"filename_{relaxation.kind}"
            elif query_exact and query_exact in (
                    _COMPACT_RE.sub("", stem), _COMPACT_RE.sub("", normalized_name)):
                match_kind = "filename_exact"
            elif (_contains_full_phrase(stem, full_phrase)
                  or _contains_full_phrase(normalized_name, full_phrase)):
                match_kind = "filename_phrase"
            else:
                match_kind = "partial"
            case_exact = True if relaxation is not None or not has_case_signal else bool(
                case_needles and all(n in case_preserved_name for n in case_needles))
            extra = (fuzzy_scores or {}).get(os.path.normcase(path), 0.0)
            built.append(FileResult(
                file_id=-ordinal, path=path, name=name, ext=ext, mtime=mtime, size=size,
                page_count=0, status="filename_only",
                score=(W_RECENCY * rec_norm(mtime) + bonus + extra
                       + W_OPENED * opened_files.strength(path, opened)),
                name_hit=True, hits=[], match_kind=match_kind, case_exact=case_exact,
                is_dir=is_dir,
                relaxed=relaxation is not None,
                relaxed_kind=relaxation.kind if relaxation is not None else "",
                relaxed_query=relaxation.value if relaxation is not None else "",
            ))
        return built

    def raw_sort_key(row, q_norm: str, q_stem: str):
        path, name, _ext, size, mtime, _is_dir = row
        out: list = []
        for key in keys:
            if key == "recent":
                out.append(-mtime)
            elif key == "name":
                out.append(name.casefold())
            elif key == "size":
                out.append(-size)
            elif key == "path":
                out.append(path.casefold())
            else:
                normalized = namequery.fold(name)
                stem = os.path.splitext(normalized)[0] or normalized
                quality = 0 if q_norm and (normalized == q_norm or stem == q_stem) else (
                    1 if q_norm and (normalized.startswith(q_norm) or stem.startswith(q_stem))
                    else 2
                )
                out.extend((0, 0, quality, -float(2 - quality)))
        out.extend((-mtime, name.casefold()))
        return tuple(out)

    def strict_for(effective_query: str, *, relaxation=None):
        try:
            parsed = namequery.parse(effective_query, exact_words=exact_match)
            if not parsed:
                return []
            if explicit_sort:
                pool = max(keep * 5, 1000)
                rows_iter = iter_rows(parsed, unlimited=True)
                chooser = heapq.nlargest if descending else heapq.nsmallest
                q_norm = namequery.fold(effective_query).strip()
                q_stem = os.path.splitext(q_norm)[0] or q_norm
                rows = chooser(pool, rows_iter,
                               key=lambda row: raw_sort_key(row, q_norm, q_stem))
            else:
                by_path = {
                    os.path.normcase(row[0]): row
                    for row in iter_rows(parsed, unlimited=False)
                }
                rows = list(by_path.values())
        except namequery.QueryError as exc:
            # Syntax mistakes remain a friendly zero-result query, but a
            # runtime timeout is operational failure and must reach the worker
            # so the UI can say so instead of lying that nothing matched.
            if "超时" in str(exc):
                raise
            log.info("bad all-files query %r: %s", effective_query, exc)
            return []
        except RuntimeError as exc:
            if "interrupted" in str(exc).casefold():
                raise
            log.info("bad all-files query %r: %s", effective_query, exc)
            return []
        results = build_results(rows, effective_query, relaxation=relaxation)
        results.sort(key=lambda result: result_sort_key(result, keys),
                     reverse=bool(descending))
        alive: list[FileResult] = []
        for result in results:
            if exists(result.path):
                alive.append(result)
                if len(alive) >= keep:
                    break
        return alive

    strict = strict_for(query)
    if (
        not enable_relaxed
        or exact_match
        or len(strict) >= keep
        or len(strict) > _RELAX_TRIGGER_MAX_STRICT
        or not search_relax.is_relaxable_query(query, all_files=True)
    ):
        final = strict
    else:
        relaxed: list[FileResult] = []
        for relaxation in (
                _split_relaxations(query) + search_relax.automatic_relaxations(query)
        )[:_RELAX_VARIANT_LIMIT]:
            relaxed.extend(strict_for(relaxation.value, relaxation=relaxation))

        # Corpus-independent typo/fuzzy fallback: n-grams only generate a small
        # candidate set; Unicode similarity is the final gate.
        anchors = search_relax.fuzzy_anchors(query)
        fuzzy_rows: dict[str, tuple] = {}
        fuzzy_scores: dict[str, float] = {}
        # 候选生成会查 cancel，但打分循环原来一次都不查——实测「1 秒时置取消」
        # 仍要跑满 7.3 秒。预算对象把墙钟、工作量、取消三件事一起管住。
        budget = search_relax.RelaxBudget(cancel=cancel)
        if anchors and len(strict) <= _FUZZY_TRIGGER_MAX_STRICT:
            scores_by_name: dict[str, float] = {}
            for pos in range(len(stores) - 1, -1, -1):
                if budget.time_exhausted():
                    break
                st = stores[pos]
                for i in st.iter_fuzzy_candidates(anchors, cancel=cancel, budget=budget):
                    name = st.raw_name(i)
                    if ext_filter is not None and (os.path.splitext(name)[1].lower() not in ext_filter
                                                   or st.record_for(i).is_dir):
                        continue
                    score = scores_by_name.get(name)
                    if score is None:
                        score = search_relax.fuzzy_name_score(query, name, budget=budget, anchors=anchors)
                        scores_by_name[name] = score
                    if not score:
                        continue
                    row = row_from(st, i)
                    if row is None:
                        continue
                    key = os.path.normcase(row[0])
                    if any(key in index for index in suffix_overrides[pos]):
                        continue
                    if score > fuzzy_scores.get(key, 0.0):
                        fuzzy_rows[key] = row
                        fuzzy_scores[key] = score
            fuzzy_relaxation = search_relax.Relaxation(query, "fuzzy")
            fuzzy = build_results(
                fuzzy_rows.values(), query, relaxation=fuzzy_relaxation,
                fuzzy_scores=fuzzy_scores,
            )
            fuzzy.sort(key=lambda result: result_sort_key(result, keys),
                       reverse=bool(descending))
            relaxed.extend(fuzzy)

        seen = {os.path.normcase(result.path) for result in strict}
        deduped: list[FileResult] = []
        for result in relaxed:
            key = os.path.normcase(result.path)
            if key in seen or not exists(result.path):
                continue
            seen.add(key)
            deduped.append(result)
        # Strict tier is never mixed with relaxed sorting.
        final = (strict + deduped)[:keep]

    for rank, result in enumerate(final, start=1):
        result.file_id = -rank
    return final
