"""查询理解：把用户随手打的一串字拆成「必须都找到的几个词」。

索引是字级的，本身不需要词典；缺的是查询这一侧——用户打「AI人才」「上研创新先锋」
时心里想的是几个词，而旧逻辑要求整串原样连续出现，结果要么漏掉真正想要的稿子，要么
零结果。这里只做查询侧拆分，不改索引、不需要重建，也不引入词典和常驻内存：

1. 中英文交界处天然是词边界（``AI人才`` → ``AI`` + ``人才``）；
2. 纯中文长串按「这几个字在用户自己的稿子里一起出现过多少次」来切。语料就是用户的
   PPT，所以「统一调度」「载波聚合」这类行话不需要任何词典也能切对；
3. 「的」「PPT」「材料」这类词用户只是顺口带上，只有原样搜不到时才当成可有可无。
"""
from __future__ import annotations

import math
import re
from collections.abc import Callable
from dataclasses import dataclass

from .text_tokenize import CJK_RANGES, char_match, normalize, parse_query

#: 顺口带上的词：不参与「必须都找到」，但原样命中时照旧优先（严格层先跑）。
FILLER_WORDS = frozenset({
    "的", "和", "与", "及", "或", "了", "在", "是", "把", "给",
    "ppt", "pptx", "胶片", "幻灯片", "片子", "文档", "文件", "材料", "资料", "稿子",
    "关于", "有关", "相关", "那个", "这个", "那份", "这份", "一份", "一下", "最新", "最新版",
})

#: 英文数字之间的连字符、结尾的加号都是词的一部分（「5G-A」「3-7」「C++」）：拆开来找，
#: 会把所有带 5G 又带 a 的名字、「7-3」都当成命中。
_RUN_RE = re.compile(rf"[0-9a-z]+(?:[._+-][0-9a-z]+)*\+*|[{CJK_RANGES}]+|[^\W_]+", re.IGNORECASE)
_CJK_RE = re.compile(rf"[{CJK_RANGES}]")
#: 中文长串里几乎不可能是词内成分的虚字，直接当分隔。
_HARD_SPLIT_RE = re.compile(r"[的和与及]")

#: 结果太少时再把「wi-fi」拆成 wi + fi；两边都是数字的（日期、编号）始终不拆。
_HYPHEN_RE = re.compile(r"(?<![0-9])-|-(?![0-9])")

MAX_UNITS = 8
_MAX_PIECE = 4
_RARE_PIECE_HITS = 5
_MAX_SEGMENT_RUN = 16


@dataclass(frozen=True)
class Unit:
    """一个必须找到的词。``norm`` 用于原文核验，``clause`` 用于全文索引召回。"""

    norm: str
    clause: str
    optional: bool = False

    @property
    def is_ascii(self) -> bool:
        return self.norm.isascii()


def is_cjk(text: str) -> bool:
    return bool(text) and all(_CJK_RE.match(ch) for ch in text)


def make_unit(text: str, *, optional: bool = False) -> Unit | None:
    norm = normalize(text).strip()
    clause = char_match(norm)
    return Unit(norm, clause, optional) if norm and clause else None


def literal_units(query: str) -> tuple[list[Unit], bool]:
    """用户自己分开的词，再按中英文交界拆一次。返回 (词, 是否比原查询多拆出了词)。

    引号里的短语是用户明确要求连续的，原样保留、绝不拆。
    """
    terms, phrases = parse_query(query)
    units: list[Unit] = []
    seen: set[str] = set()
    split = False

    def push(text: str) -> None:
        unit = make_unit(text)
        if unit is not None and unit.norm not in seen:
            seen.add(unit.norm)
            units.append(unit)

    for phrase in phrases:
        push(phrase)
    for term in terms:
        runs = _RUN_RE.findall(normalize(term))
        if len(runs) > 1:
            split = True
        for run in runs or ():
            push(run)
    return units, split


def mark_fillers(units: list[Unit]) -> list[Unit]:
    """把顺口带上的词标成可选；全是这种词时不动（用户就是在搜它）。"""
    marked: list[Unit] = []
    for unit in units:
        core = unit.norm.strip("的") if is_cjk(unit.norm) else unit.norm   # 「的材料」→「材料」
        if not core or core in FILLER_WORDS:
            marked.append(Unit(unit.norm, unit.clause, True))
        else:
            marked.append(unit if core == unit.norm else make_unit(core) or unit)
    return marked if any(not u.optional for u in marked) else units


def segment_cjk(run: str, count: Callable[[str], int], *, total: int) -> list[str]:
    """按语料共现次数把一串中文切成 2~4 字的词；切不动就原样返回。

    就是最朴素的一元语言模型：每个候选片段的概率 = 它在用户稿子里出现的页数 / 总页数，
    动态规划取乘积最大的切法。跨词的假片段（「线智」）出现次数极低，自然不会被选中。
    """
    n = len(run)
    if n < 4 or n > _MAX_SEGMENT_RUN:
        return [run]
    log_total = math.log(max(2, total))
    # 单字几乎不携带信息：允许出现（奇数长度、动词前缀），但代价要高过任何真词
    single_cost = -log_total - 2.0
    best: list[tuple[float, int]] = [(0.0, 0)] + [(-math.inf, 0)] * n
    for end in range(1, n + 1):
        for size in range(1, min(_MAX_PIECE, end) + 1):
            if size == n:
                continue
            prev = best[end - size][0]
            if prev == -math.inf:
                continue
            if size == 1:
                cost = single_cost
            else:
                hits = count(run[end - size:end])
                # 三字以上的片段只出现过几次，多半是两个词碰巧挨着（《【高级灰】文献汇报》
                # 里的「高级灰文」）。这种按长度加价，否则它会因为段数少反而赢过真词；
                # 真是个词也不怕拆，拆开照样要求都找到
                if hits > (_RARE_PIECE_HITS if size > 2 else 0):
                    cost = math.log(hits) - log_total
                elif hits:
                    cost = (-1.5 - log_total) * size / 2
                else:            # 从没出现过（「风风格」）：连成一个词必然搜不到，不如拆开
                    cost = (-1.5 - log_total) * ((size + 1) // 2) - (0.6 if size > 2 else 0.0)
            if prev + cost > best[end][0]:
                best[end] = (prev + cost, size)
    pieces: list[str] = []
    pos = n
    while pos > 0:
        size = best[pos][1]
        if size <= 0:
            return [run]
        pieces.append(run[pos - size:pos])
        pos -= size
    pieces.reverse()
    return pieces


def segmented_units(units: list[Unit], count: Callable[[str], int], *, total: int) -> list[Unit]:
    """把中文长词继续拆开；拆出来的单字只当可选词。没有可拆的就返回原列表。"""
    out: list[Unit] = []
    seen: set[str] = set()
    changed = False
    for unit in units:
        pieces = [unit.norm]
        if is_cjk(unit.norm) and len(unit.norm) >= 4 and unit.norm not in FILLER_WORDS:
            pieces = []
            for chunk in _HARD_SPLIT_RE.split(unit.norm):
                if chunk:
                    pieces.extend(segment_cjk(chunk, count, total=total))
            changed = changed or pieces != [unit.norm]
        elif unit.is_ascii and "-" in unit.norm:
            pieces = [p for p in _HYPHEN_RE.split(unit.norm) if p]
            changed = changed or pieces != [unit.norm]
        for piece in pieces:
            if piece in seen:
                continue
            seen.add(piece)
            made = make_unit(piece, optional=unit.optional or (len(piece) == 1 and is_cjk(piece)))
            if made is not None:
                out.append(made)
    if not changed:
        return units
    return mark_fillers(out)[:MAX_UNITS] if any(not u.optional for u in out) else units
