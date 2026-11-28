"""借本机 Edge 登录查内源版本（2026-11-28 晚，与 AI HUB-H R63 同一做法）。

背景：内源 11-27 起版本列表（by_project_id）匿名要登录，客户端改读版本索引（by_id）；
11-28 21:38 公司电脑实测 by_id 匿名也回 {code:401,"登录状态过期或未登录"}，只带 cookie 也是 401，
只有页面 localStorage 里的 token 以 Authorization: Bearer 发出才行。附件（file.openx）仍可匿名下载（206）。
做法：不登录的两条路都说「要求登录」时，后台起无头 Edge（复制本机 Edge 登录状态，与下载记录器同一套），
打开内源下载页等单点登录完成，在页面里带 token 查各项目的版本列表，并顺带取每类 ppt-doctor-* 版本
最新几版的附件列表；附件照旧由主下载链路匿名下载、逐块校验 SHA-256。
只在打包版生效（与下载记录器同一开关）；成功结果缓存 10 分钟，失败 10 分钟内不再起浏览器（手动检查清掉）。
"""
from __future__ import annotations

import json
import logging
import shutil
import subprocess
import tempfile
import threading
import time
from pathlib import Path
from typing import Any, Callable

log = logging.getLogger(__name__)

PAGE_URL = "https://openx.huawei.com/PPT-Doctor/download"
API_PATH = "/openxApi/project/version/release/query/"
SESSION_TIMEOUT_SEC = 60.0
OK_TTL = 10 * 60
FAIL_TTL = 10 * 60
PER_GROUP = 5            # 每类版本（程序更新、各组件）取最新几版的附件（与发版保留的上 5 版一致）
LOGIN_PAGE_GIVEUP_SEC = 5.0   # 跳到登录页（密码框 / 扫码）这么久就放弃：无头浏览器没法输密码
_OWN_PIDS: set[int] = set()   # 本模块起的浏览器（关窗时只杀这些，不碰下载记录器的会话）


def build_list_js(project_ids, per_group: int = PER_GROUP) -> str:
    cfg = json.dumps({"apiPath": API_PATH, "projectIds": [int(p) for p in project_ids], "perGroup": int(per_group)})
    return f"""(async () => {{
  const cfg = {cfg};
  let token = '';
  try {{ token = localStorage.getItem('token') || sessionStorage.getItem('token') || ''; }} catch (_) {{}}
  if (!token) return {{ ok: false, needsLogin: true, reason: 'no-token' }};
  const H = {{ Authorization: 'Bearer ' + token }};
  const get = async url => {{
    const r = await fetch(url, {{ headers: H, credentials: 'include', cache: 'no-store', redirect: 'error', signal: AbortSignal.timeout(8000) }});
    if (r.status === 401 || r.status === 403) {{ const e = new Error('auth'); e.auth = true; throw e; }}
    const j = await r.json();
    if (String(j.code) === '401' || String(j.code) === '403') {{ const e = new Error('auth'); e.auth = true; throw e; }}
    if (String(j.code) !== '0') throw new Error('code ' + j.code);
    return j.data;
  }};
  const semver = v => {{ const m = /^(.*?)(\\d+)\\.(\\d+)\\.(\\d+)$/.exec(String(v || '').trim()); return m ? [m[1], +m[2], +m[3], +m[4]] : null; }};
  const out = {{ ok: true, projects: {{}} }};
  let lastErr = null;
  for (const pid of cfg.projectIds) {{
    try {{
      const data = await get(cfg.apiPath + 'by_project_id?projectId=' + pid + '&currentPage=1&pageSize=100');
      const recs = ((data || {{}}).records || []).filter(r => r && r.id != null)
        .map(r => ({{ id: r.id, version: String(r.version || ''), releaseTime: String(r.releaseTime || '') }}));
      const groups = {{}};
      for (const r of recs) {{
        const s = semver(r.version);
        if (!s || !s[0].startsWith('ppt-doctor-')) continue;
        (groups[s[0]] = groups[s[0]] || []).push([s, r]);
      }}
      const pick = [];
      for (const g of Object.values(groups)) {{
        g.sort((a, b) => (b[0][1] - a[0][1]) || (b[0][2] - a[0][2]) || (b[0][3] - a[0][3]));
        pick.push(...g.slice(0, cfg.perGroup).map(x => x[1]));
      }}
      const details = {{}};
      await Promise.all(pick.map(r => get(cfg.apiPath + 'by_id?id=' + encodeURIComponent(r.id)).then(d => {{
        details[r.id] = {{ version: String((d || {{}}).version || ''), binaryPackages: ((d || {{}}).binaryPackages || []).map(p => ({{
          id: p.id, url: p.url, originalFileName: p.originalFileName, tag: p.tag, urlSource: p.urlSource }})) }};
      }}).catch(() => {{}})));
      out.projects[pid] = {{ records: recs, details }};
    }} catch (e) {{ lastErr = e; }}     // 一个项目失败不丢另一个项目的结果
  }}
  if (Object.keys(out.projects).length) return out;
  if (lastErr && lastErr.auth) {{
    try {{ localStorage.removeItem('token'); sessionStorage.removeItem('token'); }} catch (_) {{}}   // 过期口令清掉，让页面重新单点登录
    return {{ ok: false, needsLogin: true, reason: 'token-401' }};
  }}
  return {{ ok: false, reason: String((lastErr && lastErr.message) || lastErr).slice(0, 80) }};
}})()"""


def run_login_eval(js: str, *, page_url: str = PAGE_URL, timeout_sec: float = SESSION_TIMEOUT_SEC,
                   env: dict[str, str] | None = None) -> dict[str, Any]:
    """无头 Edge（复制本机登录）打开内源页，单点登录完成后执行 js；js 回 needsLogin 时继续等登录直到超时。"""
    from . import openx_recorder as rec
    from urllib.parse import urlparse
    started = time.monotonic()
    edge_exe = rec.find_edge(env)
    if not edge_exe:
        return {"ok": False, "reason": "本机没有找到 Edge"}
    host = (urlparse(page_url).hostname or "").lower()
    rec.sweep_stale_temp_dirs()
    tmp_dir = Path(tempfile.mkdtemp(prefix=rec.TEMP_PREFIX))
    proc = None
    cdp = None
    pid = 0
    try:
        rec.copy_edge_login(tmp_dir, env)
        proc = subprocess.Popen(
            [edge_exe, "--headless=new", "--remote-debugging-port=0", f"--user-data-dir={tmp_dir}",
             "--no-first-run", "--no-default-browser-check", "--disable-extensions",
             "--disable-background-mode", "about:blank"],
            stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            creationflags=rec._CREATE_NO_WINDOW,
        )
        pid = proc.pid or 0
        with rec._LOCK:
            if pid:
                rec._RUNNING_PIDS.add(pid)
                _OWN_PIDS.add(pid)
        deadline = started + timeout_sec
        port = 0
        port_file = tmp_dir / "DevToolsActivePort"
        while time.monotonic() < min(deadline, started + rec.START_WAIT_SEC) and not port:
            if proc.poll() is not None:
                break
            try:
                p = int(port_file.read_text(encoding="utf-8").splitlines()[0].strip())
                rec._http_json(f"http://127.0.0.1:{p}/json/version", timeout=2.0)
                port = p
            except Exception:  # noqa: BLE001
                time.sleep(0.3)
        if not port:
            return {"ok": False, "reason": "无头 Edge 没有启动"}
        ws = ""
        for _ in range(20):
            if proc.poll() is not None:
                break
            try:
                pages = rec._http_json(f"http://127.0.0.1:{port}/json/list", timeout=2.0)
                pg = next((x for x in pages if isinstance(x, dict) and x.get("type") == "page"), None)
                if pg and pg.get("webSocketDebuggerUrl"):
                    ws = pg["webSocketDebuggerUrl"]
                    break
            except Exception:  # noqa: BLE001
                pass
            time.sleep(0.3)
        if not ws:
            return {"ok": False, "reason": "未获取到无头 Edge 页面"}
        cdp = rec._CdpClient(ws)
        cdp.send("Page.enable")
        cdp.send("Page.navigate", {"url": page_url})
        clicked_login = False
        anon_since = 0.0
        login_since = 0.0
        expired = 0
        last = "内源页面打开超时"
        while time.monotonic() < deadline:
            time.sleep(0.7)
            if cdp.closed:
                return {"ok": False, "reason": "和无头 Edge 的连接断了"}
            ev = cdp.send("Runtime.evaluate", {"expression": rec._AUTH_PAGE_STATE_JS, "returnByValue": True, "awaitPromise": True})
            st = (((ev.get("result") or {}).get("result") or {}).get("value")) or {}
            if not isinstance(st, dict) or st.get("errorPage"):
                last = "内源页面没有打开"
                continue
            on_target = str(st.get("host") or "").lower().split(":")[0] == host
            if st.get("hasPassword") or (st.get("hasQr") and not on_target):
                login_since = login_since or time.monotonic()
                if time.monotonic() - login_since >= LOGIN_PAGE_GIVEUP_SEC:
                    return {"ok": False, "reason": "本机 Edge 没有登录内源"}
                continue
            login_since = 0.0
            if not on_target or st.get("ready") != "complete":
                last = "等待单点登录"
                continue
            if not st.get("hasToken"):
                anon_since = anon_since or time.monotonic()
                if not clicked_login and time.monotonic() - anon_since >= 4.0:
                    clicked_login = True
                    cdp.send("Runtime.evaluate", {"expression": rec._CLICK_LOGIN_JS, "returnByValue": True})
                last = "本机 Edge 没有登录内源"
                continue
            res = cdp.send("Runtime.evaluate", {"expression": js, "returnByValue": True, "awaitPromise": True}, timeout=40.0)
            val = (((res.get("result") or {}).get("result") or {}).get("value"))
            if isinstance(val, dict) and val.get("ok"):
                val["took_ms"] = int((time.monotonic() - started) * 1000)
                return val
            if isinstance(val, dict) and val.get("needsLogin"):
                expired += 1
                if expired >= 2:      # 清掉旧口令重新单点登录后还是不行，不再空刷接口
                    return {"ok": False, "reason": "本机 Edge 的内源登录已过期"}
                last = "本机 Edge 的内源登录已过期"
                anon_since, clicked_login = 0.0, False
                continue
            return {"ok": False, "reason": str((val or {}).get("reason") if isinstance(val, dict) else "查询脚本没有返回")[:120]}
        return {"ok": False, "reason": last}
    except Exception as exc:  # noqa: BLE001
        return {"ok": False, "reason": str(exc)[:160]}
    finally:
        if cdp is not None:
            try:
                cdp.send("Browser.close", timeout=1.5)
            except Exception:  # noqa: BLE001
                pass
            cdp.close()
        if pid:
            rec._kill_pid_tree(pid)
            with rec._LOCK:
                rec._RUNNING_PIDS.discard(pid)
                _OWN_PIDS.discard(pid)
        for _ in range(5):
            shutil.rmtree(tmp_dir, ignore_errors=True)
            if not tmp_dir.exists():
                break
            time.sleep(0.25)


def cancel_running() -> None:
    """关窗退出时调：杀掉本模块正在用的无头 Edge，CDP 立刻断开，查询线程几秒内收尾（不碰下载记录器）。"""
    from . import openx_recorder as rec
    with rec._LOCK:
        pids = list(_OWN_PIDS)
    for pid in pids:
        rec._kill_pid_tree(pid)


class LoginLister:
    """一次 Edge 会话查齐所有项目；结果按项目给 OpenxIndex。线程安全，同一时刻最多一个浏览器。"""

    def __init__(self, project_ids, *, run: Callable[[str], dict] | None = None,
                 active: Callable[[], bool] | None = None, clock=time.monotonic):
        self.project_ids = [int(p) for p in project_ids]
        self._run = run
        self._active = active
        self._clock = clock
        self._lock = threading.Lock()
        self._result: dict | None = None
        self._at = 0.0
        self._fail_until = 0.0
        self.last_reason = ""

    def _is_active(self) -> bool:
        if self._active is not None:
            return bool(self._active())
        from . import openx_recorder
        return openx_recorder.is_active()

    def clear(self) -> None:
        # 不拿锁：界面线程（手动检查）调它，后台正开着浏览器（锁内最长约 60 秒）时也不能卡界面；单次赋值是原子的
        self._fail_until = 0.0

    def get(self, project_id: int) -> dict | None:
        """{"records": [...], "details": {release_id: by_id 数据}}；查不到回 None（原因在 last_reason）。"""
        if not self._is_active():
            self.last_reason = "仅打包版借 Edge 登录"
            return None
        with self._lock:
            now = self._clock()
            if self._result is None or now - self._at > OK_TTL:
                if now < self._fail_until:
                    return None
                run = self._run or (lambda js: run_login_eval(js))
                try:
                    res = run(build_list_js(self.project_ids))
                except Exception as exc:  # noqa: BLE001
                    res = {"ok": False, "reason": str(exc)[:120]}
                if not (isinstance(res, dict) and res.get("ok") and isinstance(res.get("projects"), dict)):
                    self.last_reason = str((res or {}).get("reason") or "没查到") if isinstance(res, dict) else "没查到"
                    self._fail_until = self._clock() + FAIL_TTL
                    self._result = None
                    log.warning("openx login list failed: %s", self.last_reason)
                    return None
                self._result = {int(k): v for k, v in res["projects"].items() if str(k).isdigit()}
                self._at = self._clock()
                log.info("openx login list ok in %s ms", res.get("took_ms"))
            got = self._result.get(int(project_id))
        if not isinstance(got, dict) or not isinstance(got.get("records"), list):
            return None
        details = {}
        for k, v in (got.get("details") or {}).items():
            try:
                details[int(k)] = v
            except (TypeError, ValueError):
                continue
        return {"records": got["records"], "details": details}
