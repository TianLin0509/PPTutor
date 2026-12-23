"""查询理解与跨字段找稿：都来自真实搜索里「明明有却搜不到 / 排不上来」的例子。"""
from __future__ import annotations

import pytest

from pptx_finder import db, ranking, search, search_spread, search_terms
from pptx_finder.text_tokenize import tokenize
from pptx_finder.ui.search_worker import SearchWorker

DAY = 86400.0
NOW = 1_798_000_000.0


def _add(conn, path, pages, *, days_ago=0.0, pages_count=None, content_hash=None):
    name = path.rsplit("\\", 1)[-1]
    mtime = NOW - days_ago * DAY
    fid = db.upsert_file(
        conn, path=path, name=name, ext=".pptx", size=1000, mtime=mtime,
        content_hash=content_hash or f"h-{path}", page_count=pages_count or len(pages) or 1,
        status="ok", error="", indexed_at=mtime)
    db.replace_pages(conn, fid, [(i, t, tokenize(t)) for i, t in enumerate(pages, 1)])
    return fid


@pytest.fixture
def conn(tmp_path):
    c = db.connect(tmp_path / "i.db")
    db.init_db(c)
    yield c
    c.close()


def _names(rows):
    return [r.name for r in rows]


# ---------- 查询拆分 ----------

@pytest.mark.parametrize("query,expected", [
    ("AI人才", ["ai", "人才"]),
    ("8848样机", ["8848", "样机"]),
    ("P2E", ["p2e"]),
    ("v2.0方案", ["v2.0", "方案"]),
    ('"AI人才"', ["ai人才"]),
    ("AI & 最优化", ["ai", "最优化"]),
])
def test_literal_units(query, expected):
    assert [u.norm for u in search_terms.literal_units(query)[0]] == expected


def test_segment_follows_the_users_own_corpus():
    seen = {"上研": 90, "创新": 400, "先锋": 40, "研创": 1, "新先": 0}
    assert search_terms.segment_cjk("上研创新先锋", lambda s: seen.get(s, 0), total=5000) == ["上研", "创新", "先锋"]


def test_filler_words_are_optional_unless_nothing_else_is_left():
    units, _ = search_terms.literal_units("MSG 胶片")
    assert [(u.norm, u.optional) for u in search_terms.mark_fillers(units)] == [("msg", False), ("胶片", True)]
    units, _ = search_terms.literal_units("材料")
    assert not search_terms.mark_fillers(units)[0].optional


# ---------- 找得到 ----------

def test_unspaced_mixed_query_finds_words_in_the_filename(conn):
    """真实例子：搜「AI人才」只出正文命中，文件名里两个词都有的那份反而没有。"""
    _add(conn, r"D:\w\AI范式下组织人才建设.pptx", ["封面"])
    _add(conn, r"D:\w\大事记.pptx", ["AI人才 座谈"])
    rows = search.search(conn, "AI人才")
    assert _names(rows) == ["AI范式下组织人才建设.pptx", "大事记.pptx"]
    assert rows[0].name_hit and not rows[0].relaxed


def test_words_split_between_filename_and_body(conn):
    _add(conn, r"D:\w\季度汇报.pptx", ["封面", "MSG 空频外推", "MSG 增益"])
    _add(conn, r"D:\w\季度汇报-别的主题.pptx", ["节能"])
    rows = search.search(conn, "MSG 汇报")
    assert _names(rows) == ["季度汇报.pptx"]
    assert rows[0].match_kind == "cross_name" and not rows[0].relaxed
    assert [h.page_no for h in rows[0].hits] == [2, 3]


def test_folder_name_counts(conn):
    _add(conn, r"D:\工作交接\U6G 节能\方案说明.pptx", ["封面"])
    assert _names(search.search(conn, "节能 方案")) == ["方案说明.pptx"]
    assert search.search(conn, "工作交接")[0].match_kind == "cross_folder"


def test_folder_match_ignores_user_profile_and_glued_english(conn):
    _add(conn, r"C:\Users\ai\AppData\Roaming\x\无关.pptx", ["封面"])
    _add(conn, r"D:\aiwork\也无关.pptx", ["封面"])
    assert search.search(conn, "AI") == []


def test_long_chinese_query_is_split_when_nothing_matches_whole(conn):
    for i in range(6):
        _add(conn, rf"D:\w\背景{i}.pptx", ["无线 网络", "智能 演进", "调度 算法"])
    _add(conn, r"D:\w\智能调度总体.pptx", ["无线侧", "增益"])
    rows = search.search(conn, "无线智能调度")
    assert rows[0].name == "智能调度总体.pptx"


def test_filler_word_does_not_hide_the_deck(conn):
    _add(conn, r"D:\w\MSG技术全景.pptx", ["外推"])
    for query in ("MSG 胶片", "关于MSG的材料", "MSG PPT"):
        assert _names(search.search(conn, query)) == ["MSG技术全景.pptx"], query


def test_title_broken_by_a_line_break_still_matches(conn):
    _add(conn, r"D:\w\a.pptx", ["智能调度\n方案设计"])
    assert _names(search.search(conn, "智能调度方案")) == ["a.pptx"]
    assert _names(search.search(conn, "智能调度方案", exact_match=True)) == ["a.pptx"]


def test_punctuation_still_separates_words(conn):
    _add(conn, r"D:\w\a.pptx", ["他很聪明，硕果累累"])
    _add(conn, r"D:\w\b.pptx", ["3.5G 频段"])
    assert search.search(conn, "明硕") == []
    assert search.search(conn, "35G") == []


def test_partial_match_says_what_is_missing(conn):
    _add(conn, r"D:\w\载波聚合增益.pptx", ["载波聚合 外场 测试"])
    rows = search.search(conn, "载波聚合 外场 火星")
    assert _names(rows) == ["载波聚合增益.pptx"]
    assert rows[0].relaxed_kind == "loose" and rows[0].relaxed_missing == "火星"


def test_exact_mode_keeps_whole_words_and_never_guesses(conn):
    _add(conn, r"D:\w\brand 汇报.pptx", ["封面"])
    _add(conn, r"D:\w\RAN 汇报.pptx", ["封面"])
    assert _names(search.search(conn, "RAN 汇报", exact_match=True)) == ["RAN 汇报.pptx"]
    assert search.search(conn, "RAN 汇报 火星", exact_match=True) == []


# ---------- 排得对 ----------

def test_newer_deck_wins_even_when_the_library_is_very_old(conn):
    """真实例子：搜「新员工」，2022 年的稿子排在 2026 年 12 月的前面。"""
    _add(conn, r"D:\w\新员工中期.pptx", ["x"], days_ago=1500)
    _add(conn, r"D:\w\算法大赛-新员工交流.pptx", ["x"], days_ago=1)
    _add(conn, r"D:\w\很久以前新员工.pptx", ["x"], days_ago=6000)
    assert _names(search.search(conn, "新员工"))[0] == "算法大赛-新员工交流.pptx"


def test_lowercase_query_is_not_a_case_request(conn):
    _add(conn, r"D:\w\AI BP 整合.pptx", ["x"], days_ago=1)
    _add(conn, r"D:\w\ai bp old.pptx", ["x"], days_ago=900)
    assert _names(search.search(conn, "ai bp"))[0] == "AI BP 整合.pptx"


def test_deck_about_the_topic_beats_a_passing_mention(conn):
    _add(conn, r"D:\w\a.pptx", ["别的\n" + "说明 " * 30 + "混合记忆 " + "其他 " * 30, "其他"], days_ago=1)
    _add(conn, r"D:\w\b.pptx", ["混合记忆\n总体方案", "混合记忆 机制 " * 5, "混合记忆 实验 " * 5], days_ago=20)
    assert _names(search.search(conn, "混合记忆"))[0] == "b.pptx"


LONG = "面向比拼的性能节能转换方案，" * 30


def test_resaved_copies_fold_into_one_row(conn):
    """真实例子：搜「P2E」前七条是同一份稿子。"""
    _add(conn, r"D:\a\P2E转换v15.pptx", [LONG], days_ago=1)
    _add(conn, r"D:\b\P2E转换v15(1).pptx", [LONG], days_ago=5)
    _add(conn, r"D:\c\20261205-214820-P2E转换v15.pptx", [LONG], days_ago=9)
    _add(conn, r"D:\d\P2E转换v14.pptx", [LONG + "旧结论"], days_ago=30)
    rows = search.search(conn, "P2E")
    assert _names(rows) == ["P2E转换v15.pptx", "P2E转换v14.pptx"]
    assert len(rows[0].duplicate_paths) == 3


def test_temp_named_copy_yields_to_the_named_one(conn):
    _add(conn, r"D:\t\tmpnzy7iztt.pptx", [LONG + "生成式学习"], days_ago=1)
    _add(conn, r"D:\w\生成式介绍.pptx", [LONG + "生成式学习"], days_ago=90)
    rows = search.search(conn, "生成式学习")
    assert _names(rows) == ["生成式介绍.pptx"]


def test_different_names_with_same_text_stay_separate(conn):
    _add(conn, r"D:\w\方案甲.pptx", [LONG])
    _add(conn, r"D:\w\方案乙.pptx", [LONG])
    assert len(search.search(conn, "性能节能")) == 2


# ---------- 契约 ----------

def test_ui_resort_keeps_backend_order(conn):
    _add(conn, r"D:\w\季度汇报.pptx", ["MSG 外推"], days_ago=3)
    _add(conn, r"D:\w\x.pptx", ["MSG 汇报 同页"], days_ago=400)
    _add(conn, r"D:\w\MSG 汇报.pptx", ["x"], days_ago=900)
    rows = search.search(conn, "MSG 汇报")
    assert rows[0].name == "MSG 汇报.pptx"
    assert _names(ranking.sort_results(list(reversed(rows)), "relevance")) == _names(rows)


def test_content_mode_excludes_matches_that_lean_on_the_name(conn):
    _add(conn, r"D:\w\季度汇报.pptx", ["MSG 外推"])
    rows = search.search(conn, "MSG 汇报")
    assert SearchWorker._apply_mode(rows, "content") == []
    assert len(SearchWorker._apply_mode(rows, "all")) == 1


def test_catalog_sees_files_added_after_the_first_search(conn):
    _add(conn, r"D:\w\季度汇报.pptx", ["MSG 外推"])
    assert len(search.search(conn, "MSG 汇报")) == 1
    _add(conn, r"D:\w\年度汇报.pptx", ["MSG 增益"])
    assert len(search.search(conn, "MSG 汇报")) == 2
    search_spread.release_cache()
    assert len(search.search(conn, "MSG 汇报")) == 2


def test_cancelled_search_stops_spreading(conn):
    _add(conn, r"D:\w\季度汇报.pptx", ["MSG 外推"])
    assert search.search(conn, "MSG 汇报", cancel=lambda: True) == []


# ---------- 审查发现的常见路径 ----------

def test_words_scattered_over_pages_do_not_mix_with_same_page_hits(conn):
    _add(conn, r"D:\a\alpha 方案.pptx", ["beta only", "gamma only"])
    _add(conn, r"D:\a\同页.pptx", ["alpha beta gamma"])
    assert _names(search.search(conn, "alpha beta gamma")) == ["同页.pptx"]


def test_unspaced_query_finds_words_apart_on_one_page(conn):
    _add(conn, r"D:\a\分开.pptx", ["AI 项目 人才 盘点"])
    _add(conn, r"D:\a\连着.pptx", ["AI人才 计划"])
    rows = {r.name: r for r in search.search(conn, "AI人才")}
    assert set(rows) == {"分开.pptx", "连着.pptx"}
    assert rows["分开.pptx"].relaxed_kind == "split" and not rows["连着.pptx"].relaxed


def test_quoted_phrase_is_never_split(conn):
    _add(conn, r"D:\a\无线 规划.pptx", ["资源 调度"])
    assert search.search(conn, '"无线调度"') == [] or all(
        r.relaxed for r in search.search(conn, '"无线调度"'))
    assert not [r for r in search.search(conn, '"无线调度"', exact_match=True)]


def test_exact_mode_widens_only_when_empty_and_says_so(conn):
    _add(conn, r"D:\a\MSG 时延.pptx", ["MSG 正文"])
    (row,) = search.search(conn, "MSG 胶片", exact_match=True)
    assert row.relaxed and row.relaxed_missing == "胶片"
    _add(conn, r"D:\a\MSG 全.pptx", ["MSG 胶片 要求"])
    assert _names(search.search(conn, "MSG 胶片", exact_match=True)) == ["MSG 全.pptx"]


def test_scope_does_not_leak_into_sibling_folder(conn):
    _add(conn, r"D:\test\甲 star.pptx", ["正文"])
    _add(conn, r"D:\testold\乙 star.pptx", ["正文"])
    assert _names(search.search(conn, "star", scope=r"D:\test")) == ["甲 star.pptx"]
    assert _names(search.search(conn, "star 正文", scope="D:\\test\\")) == ["甲 star.pptx"]


def test_folded_copies_keep_their_paths_when_folder_hits_join(conn):
    body = "star " + "同一份稿子的正文 " * 40
    _add(conn, r"D:\a\方案.pptx", [body])
    _add(conn, r"D:\b\方案(1).pptx", [body])
    _add(conn, r"D:\star\别的.pptx", ["无关内容"])
    rows = search.search(conn, "star")
    folded = next(r for r in rows if "方案" in r.name)
    assert len(folded.duplicate_paths) == 2 and sum("方案" in r.name for r in rows) == 1


def test_numbers_joined_by_hyphen_stay_together():
    """「3-7」是一个编号：拆成 3 和 7 会把「7-3」也当成命中。"""
    def norms(query):
        return [u.norm for u in search_terms.literal_units(query)[0]]

    assert norms("report 3-7") == ["report", "3-7"]
    assert norms("1-6月经营") == ["1-6", "月经营"]
    assert norms("AI-人才") == ["ai", "人才"]
    assert norms("5G-A") == ["5g-a"] and norms("C++ 规范") == ["c++", "规范"]


# ---------- 第二轮审查 + 换种子压测发现的 ----------

def test_name_with_brackets_or_dashes_matches_when_typed_without_them(conn):
    """压测真例：连着打「高级灰文献汇报」「红色系国家自然」都是 0 条。"""
    _add(conn, r"D:\a\【高级灰】文献汇报.pptx", ["封面"])
    _add(conn, r"D:\a\6红色系-国家自然科学项目申请.pptx", ["封面"])
    (row,) = search.search(conn, "高级灰文献汇报")
    assert row.name_hit and not row.relaxed
    assert _names(search.search(conn, "红色系国家自然")) == ["6红色系-国家自然科学项目申请.pptx"]


def test_segment_ignores_pieces_that_only_touch_by_accident():
    seen = {"高级灰文": 1, "献汇报": 3, "高级灰": 1, "高级": 170, "文献": 236, "汇报": 598}
    pieces = search_terms.segment_cjk("高级灰文献汇报", lambda s: seen.get(s, 0), total=380_000)
    assert pieces == ["高级灰", "文献", "汇报"]
    seen = {"团队": 2020, "汇报": 598, "汇报风": 4, "报风": 5, "风格": 66}
    pieces = search_terms.segment_cjk("团队汇报风风格", lambda s: seen.get(s, 0), total=380_000)
    assert pieces == ["团队", "汇报", "风", "风格"]


def test_busy_machine_does_not_turn_into_no_results(conn, monkeypatch):
    """电脑正忙时第一步就超过 0.4 秒：一条严格结果都没有的查询要继续找完。"""
    _add(conn, r"D:\a\季度汇报.pptx", ["MSG 空频外推"])
    clock = [0.0]
    monkeypatch.setattr(search_spread.time, "monotonic", lambda: clock.__setitem__(0, clock[0] + 0.05) or clock[0])
    assert _names(search.search(conn, "MSG 汇报")) == ["季度汇报.pptx"]


def test_quarter_inside_a_longer_token_is_found(conn):
    """「2026Q3」在索引里是一整串，单打 Q3 要认得出来；main 里的 ai 不算。"""
    _add(conn, r"D:\a\2026Q3-算法进展.pptx", ["目录 总体情况"])
    _add(conn, r"D:\a\main plan.pptx", ["目录"])
    assert _names(search.search(conn, "Q3")) == ["2026Q3-算法进展.pptx"]
    assert _names(search.search(conn, "Q3 目录")) == ["2026Q3-算法进展.pptx"]
    assert not [r for r in search.search(conn, "ai 目录") if not r.relaxed]


def test_hyphenated_and_plus_terms_do_not_match_by_single_letters(conn):
    _add(conn, r"D:\a\5G_plan a.pptx", ["正文"])
    _add(conn, r"D:\a\5G-A 演进.pptx", ["正文"])
    _add(conn, r"D:\a\c 盘清理.pptx", ["正文"])
    strict = [r for r in search.search(conn, "5G-A") if not r.relaxed]
    assert _names(strict) == ["5G-A 演进.pptx"]
    assert not [r for r in search.search(conn, "C++") if r.name_hit and not r.relaxed]


def test_short_word_inside_another_word_does_not_make_one_page(conn):
    _add(conn, r"D:\a\散.pptx", ["main 调度", "AI 简介"])
    _add(conn, r"D:\a\齐.pptx", ["AI 调度"])
    assert _names([r for r in search.search(conn, "AI 调度") if not r.relaxed]) == ["齐.pptx"]


def test_partial_hits_do_not_hide_typo_correction(conn):
    """「缺了某个词」不算找到：错字纠正照常跑，而且排在它前面。"""
    _add(conn, r"D:\a\无线智算报告.pptx", ["正文"])
    for i in range(6):
        _add(conn, rf"D:\b{i}\无线智算平台{i}.pptx", [f"内容 {i}"])
    rows = search.search(conn, "无线智算 报搞")
    assert rows and rows[0].name == "无线智算报告.pptx"
    kinds = [r.relaxed_kind for r in rows]
    assert "loose" not in kinds[:1]


def test_content_mode_ignores_words_borrowed_from_the_name(conn):
    _add(conn, r"D:\a\节能汇报.pptx", ["基站 方案"])
    rows = search.search(conn, "节能基站")
    assert rows
    assert SearchWorker._apply_mode(rows, "content") == []


def test_chinese_quotes_keep_the_phrase_together(conn):
    _add(conn, r"D:\a\节能.pptx", ["关于 其他 材料"])
    assert not [r for r in search.search(conn, "“关于节能的材料”", exact_match=True)]


# ---------- 修复核对时发现的 ----------

def test_short_words_do_not_form_across_a_separator(conn):
    """《调节-能力》去掉短横线会拼出「节能」：短词不跨分隔符，精确和加引号的更不跨。"""
    _add(conn, r"D:\a\调节-能力提升.pptx", ["封面"])
    _add(conn, r"D:\a\【高级灰】文献汇报.pptx", ["封面"])
    assert not [r for r in search.search(conn, "节能") if not r.relaxed]
    assert not search.search(conn, "节能", exact_match=True)
    assert not search.search(conn, "“高级灰文献汇报”")
    assert all(r.relaxed for r in search.search(conn, "高级灰文献汇报", exact_match=True))   # 放宽了就标明


def test_short_word_still_finds_its_folder(conn):
    _add(conn, r"D:\项目\AI\方案说明.pptx", ["封面"])
    assert _names(search.search(conn, "AI")) == ["方案说明.pptx"]


def test_alias_full_match_beats_words_on_different_pages(conn):
    for i in range(4):
        _add(conn, rf"D:\a\散{i}.pptx", [f"百度云 介绍 {i}", f"节能 {i}"])
    _add(conn, r"D:\a\齐.pptx", ["百度网盘 节能"])
    names = _names(search.search(conn, "百度云 节能"))
    assert names[0] == "齐.pptx" and len(names) == 5


def test_content_mode_drops_rows_completed_by_the_filename(conn):
    _add(conn, r"D:\a\2026Q3-调度.pptx", ["调度 总览"])
    rows = search.search(conn, "Q3 调度")
    assert _names(rows) == ["2026Q3-调度.pptx"]
    assert SearchWorker._apply_mode(rows, "content") == []


def test_chinese_quotes_switch_off_guessing(conn):
    _add(conn, r"D:\a\网盘.pptx", ["百度网盘 使用"])
    assert search.search(conn, "百度云")
    assert search.search(conn, "“百度云”") == search.search(conn, '"百度云"') == []
