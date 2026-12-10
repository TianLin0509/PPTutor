r"""绿区真机压测（2026-12-10 田哥要求）：装上待测安装包，用真实 PowerPoint、真实大稿，在四种常见状态下
反复跑「点预览（2 页）+ 打开并跳到第 2 页」，统计通过率和耗时。只回小文本摘要。

状态：cold（PowerPoint 没开）/ user（用户 PowerPoint 开着另一份稿）/ stub（只有父进程已退出的无窗口残留）/
user_stub（用户 PowerPoint + 残留同时在）/ dead_user（0 线程死空壳 + 用户 PowerPoint，公司电脑 12-10 实况）。每种状态 × 每份稿 × ROUNDS 轮，每轮调一次
`PPT-Doctor.exe --preview-selftest <稿> <报告>`。

用法：python tools/green_preview_stress.py <version> [--rounds 3] [--decks <绿区路径;...>]
"""
from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import green_preview_smoke as smoke  # noqa: E402

WORK = r"green-work\pptd-preview-stress"
DEFAULT_DECKS = ";".join([
    r"%USERPROFILE%\green-work\ppt-backup\20261205-172305-TDD外场点位讨论20261109.pptx",
    r"%USERPROFILE%\green-work\ppt-backup\20261205-215235-基站智能化关键技术突破3.0 TMT B类汇报1117 v1.6.pptx",
    r"%USERPROFILE%\green-work\ppt-backup\20261205-172314-LTS到LTG汇报_PDU_v2.pptx",
])

PS1 = r"""
$ErrorActionPreference = 'Continue'
$Dir = Join-Path $env:USERPROFILE '__WORK__'
$Exe = Join-Path $env:LOCALAPPDATA 'Programs\PPT-Doctor\PPT-Doctor.exe'
$PptExe = 'C:\Program Files\Microsoft Office\Root\Office16\POWERPNT.EXE'
$Rounds = __ROUNDS__
$Decks = @((Join-Path $Dir 'deck.pptx'))
foreach ($p in ('__DECKS__' -split ';')) { if ($p) { $x = [Environment]::ExpandEnvironmentVariables($p); if (Test-Path -LiteralPath $x) { $Decks += $x } } }
$sum = [ordered]@{ done = $false; version_expected = '__VER__'; decks = $Decks.Count; runs = 0; fails = 0; lingered = 0; rows = @() }
function Save {
  $sum | ConvertTo-Json -Depth 5 -Compress | Set-Content -Path (Join-Path $Dir 'summary.json') -Encoding UTF8
  [ordered]@{ done = $sum.done; runs = $sum.runs; fails = $sum.fails; error = $sum.error; version_installed = $sum.version_installed; decks = $sum.decks; leftover_hidden_ppt = $sum.leftover_hidden_ppt; lingered = $sum.lingered } | ConvertTo-Json -Compress | Set-Content -Path (Join-Path $Dir 'progress.json') -Encoding UTF8
}
function StartStub {
  $sd = Join-Path $Dir 'stub'; New-Item -ItemType Directory -Force -Path $sd | Out-Null
  Copy-Item (Join-Path $env:SystemRoot 'System32\PING.EXE') (Join-Path $sd 'POWERPNT.EXE') -Force
  $inner = "Start-Process -FilePath '" + (Join-Path $sd 'POWERPNT.EXE') + "' -ArgumentList '-n','3600','127.0.0.1' -WindowStyle Hidden"
  $m = Start-Process powershell -ArgumentList '-NoProfile','-Command',$inner -WindowStyle Hidden -PassThru
  [void]$m.WaitForExit(30000); Start-Sleep 2
  return (Get-Process POWERPNT -EA SilentlyContinue | ? { $_.Path -like ($sd + '*') } | Select -First 1)
}
function StartDeadShell {
  # 公司电脑 12-10 实况：POWERPNT 进程已死（0 线程）但句柄未释放，进程表里还在
  $sd = Join-Path $Dir 'stub'; New-Item -ItemType Directory -Force -Path $sd | Out-Null
  Copy-Item (Join-Path $env:SystemRoot 'System32\PING.EXE') (Join-Path $sd 'POWERPNT.EXE') -Force
  $p = Start-Process -FilePath (Join-Path $sd 'POWERPNT.EXE') -ArgumentList '-n','3600','127.0.0.1' -WindowStyle Hidden -PassThru
  Start-Sleep 1; $null = $p.Handle; $p.Kill(); Start-Sleep 1
  return $p
}
function StartUserPpt {
  $other = Join-Path $Dir 'user-other.pptx'; Copy-Item (Join-Path $Dir 'deck.pptx') $other -Force
  $p = Start-Process -FilePath $PptExe -ArgumentList ('"' + $other + '"') -PassThru
  Start-Sleep 15
  return $p
}
function Settle($keep) {
  # 上一轮自检 Quit 掉的 PowerPoint 要 40-60 秒才真正退出；等它走完再开下一轮，超时按测试机清场
  $t = Get-Date; $extra = @()
  while (((Get-Date) - $t).TotalSeconds -lt 90) {
    $extra = @(Get-Process POWERPNT -EA SilentlyContinue | ? { $keep -notcontains $_.Id })
    if ($extra.Count -eq 0) { return }
    Start-Sleep 2
  }
  $sum.lingered += 1
  $extra | Stop-Process -Force -EA SilentlyContinue; Start-Sleep 3
}
function ClearAll {
  Get-Process POWERPNT -EA SilentlyContinue | Stop-Process -Force -EA SilentlyContinue
  $t = Get-Date; while ((Get-Process POWERPNT -EA SilentlyContinue) -and ((Get-Date) - $t).TotalSeconds -lt 30) { Start-Sleep 1 }
}
function RunOne($state, $deck, $round) {
  $rep = Join-Path $Dir 'one.json'; Remove-Item $rep -EA SilentlyContinue
  Settle $script:keep
  $t0 = Get-Date
  $p = Start-Process -FilePath $Exe -ArgumentList @('--preview-selftest', ('"' + $deck + '"'), ('"' + $rep + '"')) -PassThru -WindowStyle Hidden
  $exit = -1
  if ($p.WaitForExit(600000)) { $exit = $p.ExitCode } else { Stop-Process -Id $p.Id -Force -EA SilentlyContinue }
  $r = $null; if (Test-Path $rep) { $r = Get-Content $rep -Raw -Encoding UTF8 | ConvertFrom-Json }
  $bad = @(); $prev = 0; $open = 0
  if ($r) { foreach ($x in $r.results) {
      if (-not $x.ok) { $bad += ($x.scenario + ' p' + $x.page + ': ' + $x.error) }
      if ($x.scenario -eq 'open_at_page') { $open = $x.sec } elseif ($x.sec -gt $prev) { $prev = $x.sec } } }
  else { $bad += 'no report' }
  $ok = ($exit -eq 0) -and ($bad.Count -eq 0)
  $sum.runs += 1; if (-not $ok) { $sum.fails += 1 }
  $sum.rows += [ordered]@{ s = $state; d = [IO.Path]::GetFileName($deck).Substring(0, [Math]::Min(18, [IO.Path]::GetFileName($deck).Length)); r = $round; ok = $ok; prev_s = $prev; open_s = $open; total_s = [int]((Get-Date) - $t0).TotalSeconds; err = (($bad -join ' | ')).Substring(0, [Math]::Min(160, ($bad -join ' | ').Length)) }
  Save
}
try {
  Save
  if (Get-Process POWERPNT -EA SilentlyContinue) { $sum.error = 'PowerPoint already running on green; refusing'; $sum.done = $true; Save; exit 1 }
  $sum.version_installed = [string](Get-Item $Exe).VersionInfo.ProductVersion
  foreach ($state in 'cold','user','stub','user_stub','dead_user') {
    $user = $null; $stub = $null; $dead = $null
    if ($state -eq 'dead_user') { $dead = StartDeadShell }
    if ($state -like '*stub*') { $stub = StartStub; if (-not $stub) { $sum.error = 'stub did not start' } }
    if ($state -like 'user*' -or $state -eq 'dead_user') { $user = StartUserPpt }
    $script:keep = @(Get-Process POWERPNT -EA SilentlyContinue | % { $_.Id })
    for ($i = 1; $i -le $Rounds; $i++) { foreach ($d in $Decks) { RunOne $state $d $i } }
    if ($user) { Stop-Process -Id $user.Id -Force -EA SilentlyContinue; Start-Sleep 3 }
    if ($stub) { Stop-Process -Id $stub.Id -Force -EA SilentlyContinue }
    if ($dead) { $dead.Dispose() }
    # 预览专属实例应在自检收尾后退出：给 90 秒退出时间，仍在的无窗口 PowerPoint 才算残留
    $t = Get-Date
    while ((Get-Process POWERPNT -EA SilentlyContinue | ? { $_.MainWindowHandle -eq 0 -and $_.Path -like 'C:\Program Files*' }) -and ((Get-Date) - $t).TotalSeconds -lt 90) { Start-Sleep 2 }
    Get-Process POWERPNT -EA SilentlyContinue | ? { $_.MainWindowHandle -eq 0 -and $_.Path -like 'C:\Program Files*' } | % { $sum.leftover_hidden_ppt = $_.Id }
    ClearAll
  }
} catch { $sum.error = $_.Exception.Message }
$sum.done = $true
Save
"""


def main(argv: list[str]) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("version")
    ap.add_argument("--rounds", type=int, default=3)
    ap.add_argument("--decks", default=DEFAULT_DECKS)
    a = ap.parse_args(argv[1:])
    ps1 = (PS1.replace("__WORK__", WORK).replace("__VER__", a.version)
           .replace("__ROUNDS__", str(int(a.rounds))).replace("__DECKS__", a.decks))
    # 稿件路径含中文：脚本以 UTF-8 BOM 上传，PowerShell 5 才能正确读
    smoke.WORK = WORK
    smoke._upload(smoke._fixture_deck(), "deck.pptx")
    smoke._upload(("\ufeff" + ps1).encode("utf-8"), "stress.ps1")
    smoke._remote(f"Remove-Item (Join-Path $env:USERPROFILE '{WORK}\\summary.json') -EA SilentlyContinue; 'ok'")
    env = dict(os.environ, GUARDIAN_PEER="green", PYTHONIOENCODING="utf-8")
    subprocess.run([sys.executable, str(smoke.GUARDIAN), "job",
                    f'powershell -NoProfile -ExecutionPolicy Bypass -File "%USERPROFILE%\\{WORK}\\stress.ps1"',
                    "--timeout", "7000"], capture_output=True, timeout=300, creationflags=smoke.FLAGS, env=env)
    deadline = time.monotonic() + 7000
    result: dict = {}
    while time.monotonic() < deadline:
        time.sleep(60)
        try:
            raw = smoke._remote(f"Get-Content (Join-Path $env:USERPROFILE '{WORK}\\progress.json') -Raw -Encoding UTF8")
            m = re.search(r"\{.*\}", raw, re.S)
            result = json.loads(m.group(0)) if m else result
        except Exception:  # noqa: BLE001
            continue
        print(f"progress runs={result.get('runs')} fails={result.get('fails')}", flush=True)
        if result.get("done"):
            break
    # 逐行明细分状态取回（整份一次回传可能被截断）
    rows = []
    for state in ("cold", "user", "stub", "user_stub", "dead_user"):
        try:
            raw = smoke._remote(
                f"(Get-Content (Join-Path $env:USERPROFILE '{WORK}\\summary.json') -Raw -Encoding UTF8 | "
                f"ConvertFrom-Json).rows | ? {{ $_.s -eq '{state}' }} | ConvertTo-Json -Compress")
            m = re.search(r"[\[{].*[\]}]", raw, re.S)
            part = json.loads(m.group(0)) if m else []
            rows += part if isinstance(part, list) else [part]
        except Exception as exc:  # noqa: BLE001
            rows.append({"s": state, "fetch_error": str(exc)[:200]})
    result["rows"] = rows
    out = Path(os.environ.get("TEMP", ".")) / "pptd-green-stress-summary.json"
    out.write_text(json.dumps(result, ensure_ascii=False, indent=1), encoding="utf-8")
    print(json.dumps({k: result.get(k) for k in ("done", "version_installed", "decks", "runs", "fails",
                                                  "error", "leftover_hidden_ppt", "lingered")}, ensure_ascii=False))
    print("full summary:", out)
    ok = result.get("done") and not result.get("fails") and result.get("runs") and not result.get("leftover_hidden_ppt")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv))
