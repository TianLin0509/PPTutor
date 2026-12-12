"""Full scan and live updater must coexist on a real WAL database."""
from concurrent.futures import Future

import pytest

import fixtures_gen as fx
from pptx_finder import db, indexer, search


class HeldParser:
    """Hold the old page until a second connection finishes an actual save."""
    def submit(self, fn, *args):
        self.before = fn(*args)
        self.pending = Future()
        return self.pending

    def shutdown(self, **kwargs):
        pass


@pytest.mark.parametrize("finish", ["success", "failure", "timeout", "delete"])
def test_slow_parser_does_not_lock_out_live_update_or_replace_it(tmp_path, monkeypatch, finish):
    deck = tmp_path / "同名更新.pptx"
    fx.make_pptx(deck, [{"body": "SequoiaOriginal"}])
    dbpath = tmp_path / "search.db"
    conn = db.connect(dbpath)
    db.init_db(conn)
    live = db.connect(dbpath)
    live.execute("PRAGMA busy_timeout=50")
    parser = HeldParser()
    monkeypatch.setattr(indexer, "_make_executor", lambda *a, **k: parser)
    phases = []

    def complete_during_wait(fs, **kwargs):
        # The name must already be visible to a reader before the slow parse finishes.
        if phases or kwargs["timeout"] < 0.1:
            return set(), set(fs)
        phases.append(True)
        live.execute("BEGIN IMMEDIATE")
        assert db.get_file_by_path(live, str(deck))["status"] == "pending"
        live.commit()
        if finish == "delete":
            deck.unlink()
        else:
            fx.make_pptx(deck, [{"body": "FreshlySavedRevision"}])
        assert indexer.index_single(live, str(deck))
        if finish == "failure":
            parser.pending.set_exception(ValueError("late parser failure"))
        elif finish == "timeout":
            monkeypatch.setattr(indexer, "PARSE_TIMEOUT_S", -1)
        else:
            parser.pending.set_result(parser.before)
        return set(fs), set()

    monkeypatch.setattr(indexer, "wait", complete_during_wait)
    try:
        indexer.update_index(conn, [str(tmp_path)], scan_iter=[deck], workers=1,
                             isolated_worker=True, max_pending_factor=1)
        assert phases
        row = db.get_file_by_path(live, str(deck))
        if finish == "delete":
            assert row is None
        else:
            assert row["status"] == "ok"
            assert search.search(live, "FreshlySavedRevision", exact_match=True)
            assert not search.search(live, "SequoiaOriginal", exact_match=True)
    finally:
        live.close()
        conn.close()
