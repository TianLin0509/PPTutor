"""SQL optimizations preserve exact recall and report sampling boundaries."""
from __future__ import annotations

import sqlite3

import pytest

from pptx_finder import db, health, report_insights, search


def _file(conn, i, *, ext=".pptx", mtime=10, page_count=1):
    return db.upsert_file(conn, path=f"C:/m6/{i}{ext}", name=f"{i}{ext}", ext=ext,
                          size=10,mtime=mtime,content_hash="sha256:"+"a"*64,
                          page_count=page_count,status="ok",error="",indexed_at=0)


def test_new_database_has_no_additional_mtime_write_index(tmp_path):
    conn = db.connect(tmp_path / "index.db")
    try:
        db.init_db(conn)
        names = {r[1] for r in conn.execute("PRAGMA index_list(files)")}
        assert "idx_files_ext_mtime" not in names
        assert "idx_files_ext_status" in names
    finally:
        conn.close()


def test_candidate_index_upgrade_removes_only_new_index_without_data_loss(tmp_path):
    conn = db.connect(tmp_path / "candidate.db")
    try:
        db.init_db(conn)
        fid = _file(conn, "presentation")
        _file(conn, "ordinary-log", ext=".log")
        db.replace_pages(conn, fid, [(1, "needle", "needle")])
        conn.execute("CREATE INDEX IF NOT EXISTS idx_files_ext_mtime ON files(lower(ext),mtime DESC)")
        conn.execute("CREATE INDEX idx_custom_name_mtime ON files(name,mtime)")
        conn.commit()
        before_indices = {r[1] for r in conn.execute("PRAGMA index_list(files)")}
        before = {table: [tuple(row) for row in conn.execute(f"SELECT * FROM {table}")]
                  for table in ("files", "pages_raw", "pages_fts", "file_names_fts")}
        db.init_db(conn)
        db.init_db(conn)  # Reopening after the candidate migration is idempotent.
        after = {table: [tuple(row) for row in conn.execute(f"SELECT * FROM {table}")]
                 for table in before}
        assert after == before
        assert {r[1] for r in conn.execute("PRAGMA index_list(files)")} == (
            before_indices - {"idx_files_ext_mtime"})
    finally:
        conn.close()


def test_health_uses_one_file_scan_and_keeps_duplicate_groups(tmp_path):
    conn = db.connect(tmp_path / "index.db")
    try:
        db.init_db(conn)
        for i in range(4):
            _file(conn,i)
        expected = health.find_duplicate_groups(conn)
        queries=[]
        conn.set_trace_callback(queries.append)
        result = health.scan_health(conn)
        assert result.duplicate_groups == expected
        assert sum("FROM FILES" in q.upper() for q in queries) == 1
    finally:
        conn.close()


@pytest.mark.parametrize("filter_kind", [None,"ext","scope"])
def test_recall_top_3000_keeps_ties_filters_and_orphan_exclusion(tmp_path,filter_kind):
    conn=db.connect(tmp_path / "index.db")
    try:
        db.init_db(conn)
        fid=_file(conn,"wanted",page_count=3200)
        noisy=_file(conn,"other",ext=".pdf",page_count=3200)
        for target in (fid,noisy):
            db.replace_pages(conn,target,[(i,"needle "+str(i),"needle") for i in range(1,3201)])
        # Stale FTS rows without raw pages must not occupy the 3000-row budget.
        conn.executemany("INSERT INTO pages_fts(content,file_id,page_no) VALUES(?,?,?)",
                         [("needle",fid,10_000+i) for i in range(20)])
        params=[search.char_match("needle")]
        suffix=""
        kwargs={}
        if filter_kind=="ext":
            suffix=" AND lower(f.ext) IN (?)";params.append(".pptx");kwargs['exts']=(".pptx",)
        elif filter_kind=="scope":
            suffix=" AND instr(lower(f.path),lower(?)) = 1";params.append("C:/m6/wanted");kwargs['scope']="C:/m6/wanted"
        old=conn.execute("SELECT pages_fts.file_id,pages_fts.page_no,bm25(pages_fts) AS rank,pr.raw_text "
            "FROM pages_fts JOIN files f ON f.id=pages_fts.file_id JOIN pages_raw pr ON "
            "pr.file_id=pages_fts.file_id AND pr.page_no=pages_fts.page_no WHERE pages_fts MATCH ?"+
            suffix+" ORDER BY rank LIMIT 3000",params).fetchall()
        result=search._recall(conn,["needle"],**kwargs)
        got=[(file_id,page,rank,raw) for file_id,pages in result.items() for page,rank,raw,_norm in pages]
        # Grouping is the public recall shape; compare exact per-file order too.
        expected={}
        for r in old:
            expected.setdefault(r['file_id'],[]).append((r['file_id'],r['page_no'],r['rank'],r['raw_text']))
        assert got==[row for values in expected.values() for row in values]
    finally:
        conn.close()


def test_report_keeps_latest_2500_pages_across_more_than_1000_short_docs(tmp_path,monkeypatch):
    conn=db.connect(tmp_path / "index.db")
    try:
        db.init_db(conn)
        # Avoid loading the functional jieba dictionary in this SQL boundary test.
        monkeypatch.setattr(report_insights,"_terms",lambda text:(text,))
        for i in range(2501):
            fid=_file(conn,i,mtime=1_800_000_000+i)
            conn.execute("INSERT INTO pages_raw(file_id,page_no,raw_text) VALUES(?,?,?)",(fid,1,"word"))
        # Newest empty files must not evict older actual pages from the sample.
        for i in range(100):
            _file(conn,f"empty-{i}",mtime=1_900_000_000+i)
        result=report_insights.content_insights(conn)
        assert result.total_pages==2501
        assert result.sampled_pages==2500
        assert result.sampled_decks==2500
    finally:
        conn.close()
