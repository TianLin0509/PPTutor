"""最近在 PowerPoint 里打开过的稿子排得更前。"""
import time

from pptx_finder import namestore, opened_files, search
from test_search_spread import _add, _names, conn  # noqa: F401


def _stamp(days_ago):
    return int((time.time() - days_ago * 86400 + 11644473600) * 1e7)


def test_parse_registry_item():
    path, when = opened_files.parse_item(f"[F00000000][T{_stamp(2):016X}][O00000000]*D:\\a\\方案.pptx")
    assert path == "d:\\a\\方案.pptx" and abs(time.time() - 2 * 86400 - when) < 5
    assert opened_files.parse_item("[F00000000][T01DB][O0]*https://x.example/方案.pptx") is None
    assert opened_files.parse_item("乱七八糟") is None


def test_recently_opened_deck_comes_first_among_look_alikes(conn, monkeypatch):  # noqa: F811
    for i in range(6):
        _add(conn, rf"D:\\a{i}\\节能汇报{i}.pptx", [f"内容 {i}"], days_ago=i)
    assert _names(search.search(conn, "节能"))[0] == "节能汇报0.pptx"
    monkeypatch.setattr(opened_files, "recent", lambda: {"d:\\a4\\节能汇报4.pptx": time.time()})
    assert _names(search.search(conn, "节能"))[0] == "节能汇报4.pptx"


def test_unreadable_list_never_breaks_search(conn, monkeypatch):  # noqa: F811
    def broken():
        raise OSError("注册表读不了")
    monkeypatch.setattr(opened_files, "_read_registry", broken)
    _add(conn, r"D:\\a\\节能.pptx", ["正文"])
    assert _names(search.search(conn, "节能")) == ["节能.pptx"]


def test_all_files_scope_also_prefers_recently_opened(monkeypatch, tmp_path):
    monkeypatch.setenv("PPTX_FINDER_DATA_DIR", str(tmp_path / "appdata"))
    builder = namestore.NameStoreBuilder()
    for i in range(6):
        builder.add(rf"D:\a{i}\节能汇报{i}.pptx", 1000, time.time() - i * 86400)
    with namestore.NameStore(builder.write()) as store:
        def first():
            return search.search_names(store, "节能", exists=lambda p: True)[0].name
        assert first() == "节能汇报0.pptx"
        monkeypatch.setattr(opened_files, "recent", lambda: {"d:\\a4\\节能汇报4.pptx": time.time()})
        assert first() == "节能汇报4.pptx"


def test_list_shrinking_while_being_read_keeps_what_was_read():
    def read(_handle, i):
        if i >= 2:
            raise OSError("条目没了")
        return i
    assert opened_files._listed(read, None, 5) == [0, 1]
