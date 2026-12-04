"""2026-12-04：内源 by_id 匿名也要登录后，主路改读内源 Pages 上的 hub-index.json（匿名可读）。
同事反馈 2.1.23 的文字识别组件一键下载失败：组件包一直在内源上，是查附件地址的接口要登录了。"""
from __future__ import annotations

import io
import json
import urllib.error

from pptx_finder import openx_source

API = "https://openx.huawei.com/openxApi/project/version/release/query/"
PAGES = openx_source.PAGES_URLS[8214]
F = "https://file.openx.huawei.com/openx-file/file/2026/11/25/"


class _Resp(io.BytesIO):
    def __enter__(self):
        return self

    def __exit__(self, *a):
        self.close()


def _doc(project_id=8214, releases=None):
    if releases is None:
        releases = [
            {"id": 12893, "version": "ppt-doctor-update-2.1.23", "time": "2026-11-29T00:06:19+08:00",
             "binaryPackages": [{"id": 1, "originalFileName": "manifest.json", "url": F + "m.json"}]},
            {"id": 12487, "version": "ppt-doctor-ocr-1.2.0", "time": "2026-11-25T00:29:35+08:00",
             "binaryPackages": [{"id": 2, "originalFileName": "component.json", "url": F + "c.json"},
                                {"id": 3, "originalFileName": "component.zip", "url": F + "c.zip"},
                                {"id": 4, "originalFileName": "evil.zip", "url": "https://evil.example.com/x.zip"}]},
            {"id": 12489, "version": "ppt-doctor-formula-1.0.0", "time": "",
             "binaryPackages": [{"id": 5, "originalFileName": "component.json", "url": F + "f.json"},
                                {"id": 6, "originalFileName": "component.zip.000", "url": F + "f0"},
                                {"id": 7, "originalFileName": "component.zip.001", "url": F + "f1"}]},
        ]
    return {"schema": 1, "product": "PPT Doctor", "projectId": project_id, "indexReleaseId": 12826,
            "generatedAt": "2026-11-30T10:13:44+08:00", "releases": releases}


class Opener:
    """pages: dict（返回该文档）/ "404" / "offline" / "html"；接口一律匿名 401（11-28 晚起的真实情况）。"""

    def __init__(self, pages):
        self.pages = pages
        self.calls = []

    def open(self, req, timeout=None):
        url = req.full_url
        self.calls.append(url)
        if url == PAGES:
            if self.pages == "offline":
                raise urllib.error.URLError("getaddrinfo failed")
            if self.pages == "404":
                raise urllib.error.HTTPError(url, 404, "x", {"Content-Type": "text/html"}, io.BytesIO(b"<html/>"))
            if self.pages == "html":
                return _Resp(b"<html>login</html>")
            return _Resp(json.dumps(self.pages).encode())
        return _Resp(json.dumps({"code": 401, "message": "登录状态过期或未登录", "data": ""}).encode())


def _ix(op, **kw):
    return openx_source.OpenxIndex(api=API, opener=op, project_id=8214, index_id=12826, pages_url=PAGES, **kw)


def test_pages_gives_component_urls_without_any_api_call():
    op = Opener(_doc())
    ix = _ix(op)
    assert openx_source.component_manifest_url("ocr", index=ix) == F + "c.json"
    assert openx_source.component_archive_urls("ocr", "1.2.0", "component.zip", index=ix) == [F + "c.zip"]
    assert openx_source.component_archive_urls("formula", "1.0.0", "component.zip", index=ix) == [F + "f0", F + "f1"]
    assert ix.pages_mode and op.calls == [PAGES]


def test_pages_also_serves_program_update_and_recorder_meta():
    ix = _ix(Opener(_doc()))
    url, ver = ix.latest_file("manifest.json")
    assert (url, ver) == (F + "m.json", "2.1.23")
    meta = ix.find_meta("ppt-doctor-ocr-1.2.0", "component.zip")
    assert meta["release_id"] == 12487 and meta["package_id"] == 3 and meta["project_id"] == 8214


def test_pages_drops_foreign_hosts():
    ix = _ix(Opener(_doc()))
    files = ix.release_files("ppt-doctor-ocr-", "1.2.0")
    assert "evil.zip" not in files


def test_pages_missing_falls_back_to_old_api_path():
    for bad in ("404", "html", _doc(project_id=7938), _doc(releases=[])):
        op = Opener(bad)
        ix = _ix(op)
        try:
            ix.releases()
        except openx_source.OpenxUnavailable as e:
            assert getattr(e, "auth", False), bad    # 接口路照旧报「要登录」，不说成网络问题
        assert any("openxApi" in c for c in op.calls), bad
        assert not ix.pages_mode


def test_pages_offline_does_not_wait_for_api_again():
    op = Opener("offline")
    ix = _ix(op)
    try:
        ix.releases()
        raise AssertionError("应当报连不上")
    except openx_source.OpenxUnavailable as e:
        assert not getattr(e, "auth", False)
    assert op.calls == [PAGES]


def test_module_index_reads_pages_for_both_projects():
    urls = [ix.pages_url for ix in openx_source.INDEX.indexes]
    assert urls == [openx_source.PAGES_URLS[8214], openx_source.PAGES_URLS[7938]]


# ---- 审查补测（Antigravity 12-04：P1-1 / P1-2 / P1-3）----
class _Lister:
    def __init__(self):
        self.calls = []
        self.last_reason = "x"

    def get(self, pid):
        self.calls.append(pid)
        return None

    def clear(self):
        pass


class _Multi:
    """一个 opener 同时伺候两个项目的 Pages：pages 是 {url: doc | "404"}。"""

    def __init__(self, pages):
        self.pages = pages
        self.calls = []

    def open(self, req, timeout=None):
        url = req.full_url
        self.calls.append(url)
        got = self.pages.get(url)
        if isinstance(got, dict):
            return _Resp(json.dumps(got).encode())
        if got == "404":
            raise urllib.error.HTTPError(url, 404, "x", {"Content-Type": "text/html"}, io.BytesIO(b"<html/>"))
        return _Resp(json.dumps({"code": 401, "message": "登录状态过期或未登录", "data": ""}).encode())


def _two(pages, lister):
    op = _Multi(pages)
    return op, openx_source.MultiIndex([
        openx_source.OpenxIndex(api=API, opener=op, project_id=pid, index_id=iid, login_lister=lister,
                                pages_url=openx_source.PAGES_URLS[pid])
        for pid, iid in ((8214, 12826), (7938, 12787))])


def test_8214_pages_hit_never_opens_edge_even_if_7938_pages_broken():
    lister = _Lister()
    op, mi = _two({openx_source.PAGES_URLS[8214]: _doc(), openx_source.PAGES_URLS[7938]: "404"}, lister)
    assert openx_source.component_manifest_url("ocr", index=mi) == F + "c.json"
    url, ver = mi.latest_file("manifest.json")
    assert ver == "2.1.23" and lister.calls == []
    assert openx_source.PAGES_URLS[7938] in op.calls     # 程序更新仍看了 7938，只是没起 Edge


def test_component_hit_in_8214_does_not_read_7938():
    lister = _Lister()
    op, mi = _two({openx_source.PAGES_URLS[8214]: _doc(), openx_source.PAGES_URLS[7938]: _doc(7938)}, lister)
    openx_source.component_manifest_url("ocr", index=mi)
    assert openx_source.PAGES_URLS[7938] not in op.calls


def test_all_anonymous_fail_then_second_round_borrows_login():
    lister = _Lister()
    _op, mi = _two({}, lister)
    try:
        mi.latest_file("manifest.json")
    except openx_source.OpenxUnavailable:
        pass
    assert sorted(lister.calls) == [7938, 8214]


def test_rejected_pages_does_not_poison_cache():
    bad = _doc(releases=[{"id": 12893, "version": "ppt-doctor-2.1.23", "binaryPackages": []},
                         {"id": [], "version": "ppt-doctor-update-9.9.9", "binaryPackages": []}])
    ix = _ix(Opener(bad))
    try:
        ix.releases()
    except openx_source.OpenxUnavailable:
        pass
    assert ix._details == {} and ix._pkg_meta == {}


def test_manual_check_rereads_pages():
    op = Opener(_doc())
    ix = _ix(op)
    ix.releases()
    ix.releases()
    assert op.calls.count(PAGES) == 1
    ix.clear_down()
    ix.releases()
    assert op.calls.count(PAGES) == 2
