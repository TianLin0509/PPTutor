"""2026-12-09 文件名归一化 ASCII 快路径：结果与原通用路径逐字一致。"""
from __future__ import annotations

import string
import unicodedata

from pptx_finder import db, namequery, text_tokenize


def _slow_normalize(text, *, case_sensitive=False):
    text = unicodedata.normalize("NFKC", text)
    text = text_tokenize._to_simplified(text)
    return text if case_sensitive else text.casefold()


def _slow_safe(text):
    return "".join(ch for ch in str(text) if not 0xD800 <= ord(ch) <= 0xDFFF)


SAMPLES = [
    "".join(chr(c) for c in range(128)),          # 含 NUL：走原路径
    "".join(chr(c) for c in range(1, 128)),
    string.printable,
    "Q3_Review-FINAL (v2).PPTX", "README.md", "node_modules", "~$lock.pptx",
    "a" * 300, "MiXeD Case 123 !@#$%^&*()",
]


def test_ascii_fastpath_matches_general_path():
    for s in SAMPLES:
        for cs in (False, True):
            assert text_tokenize.normalize(s, case_sensitive=cs) == _slow_normalize(s, case_sensitive=cs)
        assert namequery.fold(s) == _slow_normalize(s)
        assert db.sqlite_safe_text(s) == _slow_safe(s)


def test_non_ascii_paths_unchanged():
    for s in ("汇报材料.pptx", "résumé.pdf", "ＦＵＬＬ width", "臺灣報告.docx"):
        assert text_tokenize.normalize(s) == _slow_normalize(s)
        assert db.sqlite_safe_text(s) == _slow_safe(s)
    assert db.sqlite_safe_text("bad\ud800x") == "badx"
    assert namequery.fold("résumé") == "resume"
