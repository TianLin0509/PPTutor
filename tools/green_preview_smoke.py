r"""发内源前的真机冒烟（2026-12-09 核心功能真机冒烟铁律）：在绿区装上「这次要发的」安装包，
用真实 PowerPoint 跑点击预览自检，三种状态全过才放行：

1. PowerPoint 没开（预览自己拉起 PowerPoint）；
2. PowerPoint 已开着另一份稿（借用用户会话）；
3. 只有一个无窗口、无自动化服务的残留 POWERPNT 进程（2026-12-09 公司电脑事故场景）。

用法：python tools/green_preview_smoke.py <version> [--keep-for-stress]    退出码 0 = 通过
默认结束时清除本次临时安装。接着跑压测时用 --keep-for-stress，压测后按 run_id 清理本次副本。
安装包取备用服务器 openx-stage/ 上的 Base 包（tools/openx_stage.py 刚放上去的那一份）。
只回小文本（JSON 摘要），不回传文件。
"""
from __future__ import annotations

import base64
import json
import os
import re
import subprocess
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
REMOTE = Path(r"C:\Users\lintian\.agents\skills\company-remote\remote_entry.py")
GUARDIAN = Path(r"C:\Users\lintian\.agents\skills\company-guardian\scripts\guardian_client.py")
STAGE_URL = "https://me.lt-stockpartner.tech/pptutor/openx-stage/PPT-Doctor-Setup-v{v}-Base.exe"
FLAGS = subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0
WORK = r"green-work\pptd-preview-smoke"
CHUNK = 20000

PS1 = r"""
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$Dir = Join-Path $env:USERPROFILE '__WORK__'
$Out = Join-Path $Dir 'result.json'
$RunId = [guid]::NewGuid().ToString('N')
$AppDir = Join-Path $Dir ('app-' + $RunId)
$Exe = Join-Path $AppDir 'PPT-Doctor.exe'
$Setup = Join-Path $Dir "setup-$PID.exe"
$Deck = Join-Path $Dir 'deck.pptx'
$res = [ordered]@{ version_expected = '__VER__'; run_id = $RunId; done = $false }
function Save {
  $res | ConvertTo-Json -Depth 6 | Set-Content -Path $Out -Encoding UTF8
  $sum = [ordered]@{ done = $res.done; installed = $res.version_installed; run_id = $RunId; setup_sha256 = $res.setup_sha256; error = $res.error }
  foreach ($k in 'normal','stale_stub','workflow','history') { if ($res[$k]) { $sum[$k] = [bool]$res[$k].all_pass; $sum[$k + '_error'] = [string]$res[$k].error } }
  $sum | ConvertTo-Json -Compress | Set-Content -Path (Join-Path $Dir 'summary.json') -Encoding UTF8
}
function RunSelftest($name) {
  $rep = Join-Path $Dir ($name + '.json')
  Remove-Item $rep -EA SilentlyContinue
  $params = @('--preview-selftest', ('"' + $Deck + '"'), ('"' + $rep + '"'))
  if ($name -eq 'workflow') { $params += '--check-workflow' }
  if ($name -eq 'history') { $params += '--check-history' }
  $p = Start-Process -FilePath $Exe -ArgumentList $params -PassThru -WindowStyle Hidden
  $null = $p.Handle
  if (-not $p.WaitForExit(300000)) { Stop-Process -Id $p.Id -Force -EA SilentlyContinue; $res[$name] = [ordered]@{ exit = -1; all_pass = $false; error = 'selftest timed out (old build without --preview-selftest opens the GUI)' }; Save; return }
  $r = $null
  if (Test-Path $rep) { $r = Get-Content $rep -Raw -Encoding UTF8 | ConvertFrom-Json }
  $problem = if (-not $r) { 'no report' } elseif ($r.error) { $r.error } elseif ($p.ExitCode -ne 0) { "exit $($p.ExitCode)" } elseif ($name -eq 'workflow') {
    if ('workflow' -notin $r.results.scenario) { 'missing workflow check' }
  } elseif ($name -eq 'history') {
    if ('history' -notin $r.results.scenario) { 'missing history check' }
  } elseif ('open_at_page' -notin $r.results.scenario) { 'missing open check' }
  elseif ($name -eq 'normal' -and ('cold' -notin $r.results.scenario -or 'borrowed' -notin $r.results.scenario)) { 'missing cold or borrowed preview check' }
  elseif ($name -eq 'stale_stub' -and 'borrowed-user-session' -notin $r.results.scenario) { 'missing stub preview check' }
  $res[$name] = [ordered]@{ exit = $p.ExitCode; all_pass = [bool]($r -and $r.all_pass -and -not $problem); results = $(if ($r) { $r.results } else { $null }); error = $problem }
  Save
}
function AssertIdle {
  if (Get-Process POWERPNT,PPT-Doctor -EA SilentlyContinue) { throw 'PowerPoint or PPT Doctor already running on green; refusing' }
}
function WaitOfficeExit {
  $until = (Get-Date).AddSeconds(90)
  while (Get-Process POWERPNT -EA SilentlyContinue) {
    if ((Get-Date) -ge $until) { throw 'PowerPoint still running after previous scenario; left untouched' }
    Start-Sleep 2
  }
}
try {
  Save
  AssertIdle
  Invoke-WebRequest -Uri '__URL__' -OutFile $Setup -UseBasicParsing -TimeoutSec 900
  $res.setup_sha256 = (Get-FileHash -LiteralPath $Setup -Algorithm SHA256).Hash
  AssertIdle
  $argsSetup = @('/VERYSILENT','/SUPPRESSMSGBOXES','/NORESTART','/NOCLOSEAPPLICATIONS','/NOICONS',
                 '/MERGETASKS=!desktopicon,!cleanlegacy',('/DIR="' + $AppDir + '"'),('/PPTDoctorSmoke="' + $AppDir + '"'))
  $ip = Start-Process -FilePath $Setup -ArgumentList $argsSetup -PassThru -WindowStyle Hidden
  $null = $ip.Handle
  if (-not $ip.WaitForExit(480000)) { throw 'installer timeout; left running for safe completion' }
  $res.installer_exit = $ip.ExitCode
  if ($ip.ExitCode -ne 0) { throw "installer exit $($ip.ExitCode)" }
  $res.version_installed = [string](Get-Item $Exe).VersionInfo.ProductVersion
  if ($res.version_installed -notin @('__VER__','__VER__.0')) { throw 'installed version differs from candidate' }
  AssertIdle
  Save
  RunSelftest 'normal'
  WaitOfficeExit
  $stubDir = Join-Path $Dir 'stub'
  New-Item -ItemType Directory -Force -Path $stubDir | Out-Null
  Copy-Item (Join-Path $env:SystemRoot 'System32\PING.EXE') (Join-Path $stubDir 'POWERPNT.EXE') -Force
  # stub is started by an intermediate powershell that exits at once, so (like the real leftover)
  # its parent is gone. Wait only for that intermediate process: Start-Process -Wait would also
  # wait for the whole child tree, i.e. for the stub itself to finish.
  $inner = "Start-Process -FilePath '" + (Join-Path $stubDir 'POWERPNT.EXE') + "' -ArgumentList '-n','900','127.0.0.1' -WindowStyle Hidden"
  $mid = Start-Process powershell -ArgumentList '-NoProfile','-Command',$inner -WindowStyle Hidden -PassThru
  [void]$mid.WaitForExit(30000)
  Start-Sleep 2
  $stub = Get-Process POWERPNT -EA SilentlyContinue | ? { $_.Path -like ($stubDir + '*') } | Select -First 1
  $res.stub_running = [bool]$stub
  if (-not $stub) { throw 'leftover stub did not start' }
  try { RunSelftest 'stale_stub' } finally { if (-not $stub.HasExited) { $stub.Kill() } }
  WaitOfficeExit
  RunSelftest 'workflow'
  WaitOfficeExit
  RunSelftest 'history'
  WaitOfficeExit
} catch { $res.error = $_.Exception.Message }
finally {
  Remove-Item -LiteralPath $Setup -Force -EA SilentlyContinue
  if ('__KEEP__' -ne 'yes' -and $ip -and $ip.HasExited -and (Test-Path -LiteralPath $AppDir)) {
    # Only the fresh, private installation created by this invocation. Never follow links.
    $root = (Resolve-Path -LiteralPath $Dir).ProviderPath
    $item = Get-Item -LiteralPath $AppDir
    if ($item.FullName -eq (Join-Path $root ('app-' + $RunId)) -and
        -not ($item.Attributes -band [IO.FileAttributes]::ReparsePoint) -and
        -not (Get-ChildItem -LiteralPath $item.FullName -Recurse -Force -Attributes ReparsePoint | Select-Object -First 1)) {
      Remove-Item -LiteralPath $item.FullName -Recurse -Force -EA SilentlyContinue
    }
  }
}
$res.done = $true
Save
"""


def _remote(cmd: str, *, timeout: int = 240) -> str:
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    r = subprocess.run([sys.executable, str(REMOTE), "run", cmd, "--ps", "--to", "green", "--text"],
                       capture_output=True, text=True, encoding="utf-8", errors="replace",
                       timeout=timeout, creationflags=FLAGS, env=env)
    out = r.stdout or ""
    if "状态 done" not in out:
        raise RuntimeError(f"green command failed: {out[-600:]}")
    return out.split("输出：", 1)[-1]


def _upload(data: bytes, name: str, *, work: str = WORK) -> None:
    text = base64.b64encode(data).decode()
    base = f"$d=Join-Path $env:USERPROFILE '{work}'; New-Item -ItemType Directory -Force -Path $d | Out-Null; "
    tmp = f"(Join-Path $d '{name}.b64')"
    for i in range(0, len(text), CHUNK):
        part = text[i:i + CHUNK]
        verb = "Set-Content" if i == 0 else "Add-Content"
        _remote(base + f"{verb} -Path {tmp} -Value '{part}' -NoNewline -Encoding ASCII; 'ok'")
    _remote(base + f"[IO.File]::WriteAllBytes((Join-Path $d '{name}'), "
            f"[Convert]::FromBase64String((Get-Content {tmp} -Raw))); Remove-Item {tmp}; "
            f"(Get-Item (Join-Path $d '{name}')).Length")


def _fixture_deck() -> bytes:
    sys.path.insert(0, str(ROOT / "tests"))
    import fixtures_gen as fx  # noqa: PLC0415

    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "deck.pptx"
        fx.make_pptx(path, [{"title": "预览冒烟 第一页", "body": "算力 模型 Preview smoke"},
                            {"title": "第二页", "body": "第二页正文"}])
        return path.read_bytes()


def main(argv: list[str]) -> int:
    version = argv[1].lstrip("v")
    if not re.fullmatch(r"\d+\.\d+\.\d+", version):
        raise ValueError("需要 x.y.z 版本号")
    ps1 = (PS1.replace("__WORK__", WORK).replace("__VER__", version)
           .replace("__KEEP__", "yes" if "--keep-for-stress" in argv[2:] else "no")
           .replace("__URL__", STAGE_URL.format(v=version)))
    assert ps1.isascii()
    _upload(_fixture_deck(), "deck.pptx")
    _upload(("\ufeff" + ps1).encode("utf-8"), "smoke.ps1")
    _remote(f"Remove-Item (Join-Path $env:USERPROFILE '{WORK}\\result.json'),"
            f"(Join-Path $env:USERPROFILE '{WORK}\\summary.json') -EA SilentlyContinue; 'ok'")
    env = dict(os.environ, GUARDIAN_PEER="green", PYTHONIOENCODING="utf-8")
    subprocess.run([sys.executable, str(GUARDIAN), "job",
                    f'powershell -NoProfile -ExecutionPolicy Bypass -File "%USERPROFILE%\\{WORK}\\smoke.ps1"',
                    "--timeout", "2700"], capture_output=True, timeout=300, creationflags=FLAGS, env=env,
                   check=True)
    # 公司网络下载安装包 + 安装 + 三场景，实测约 12 分钟起；完整结果很长、远控回传会截断，只轮询小摘要
    deadline = time.monotonic() + 2800
    result: dict = {}
    while time.monotonic() < deadline:
        time.sleep(30)
        try:
            raw = _remote(f"Get-Content (Join-Path $env:USERPROFILE '{WORK}\\summary.json') -Raw -Encoding UTF8")
            m = re.search(r"\{.*\}", raw, re.S)
            result = json.loads(m.group(0)) if m else {}
        except Exception:  # noqa: BLE001 结果文件还没写出来或一次查询失败：继续等
            continue
        if result.get("done"):
            break
    ok = (result.get("done") is True and result.get("installed") in (version, version + ".0")
          and not result.get("error") and result.get("normal") is True
          and result.get("stale_stub") is True and result.get("workflow") is True
          and result.get("history") is True)
    print(json.dumps({"version": version, "pass": ok, **result}, ensure_ascii=False))
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv))
