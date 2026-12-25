param(
    [switch]$Uninstall,
    [string]$TaskName = 'ClassicalPptSkillAutoUpdate'
)

$ErrorActionPreference = 'Stop'
$SkillRoot = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$UpdaterPy = Join-Path $PSScriptRoot 'auto_update.py'
$ConfigPath = Join-Path $SkillRoot 'sync_config.json'
$StartupDir = [Environment]::GetFolderPath('Startup')
$VbsPath = Join-Path $StartupDir ($TaskName + '.vbs')

if (-not $Uninstall -and (Test-Path -LiteralPath (Join-Path $SkillRoot '.dev-source'))) {
    Write-Host "[跳过] 开发源码不注册后台更新。"
    exit 0
}

# Stop any existing background updater daemon for this skill
$oldProcs = Get-CimInstance Win32_Process -Filter "Name='pythonw.exe' OR Name='python.exe'" -ErrorAction SilentlyContinue |
    Where-Object { $_.CommandLine -and $_.CommandLine -like '*auto_update.py*' -and $_.CommandLine -like '*--daemon*' -and $_.CommandLine -like "*$UpdaterPy*" }

if ($Uninstall) {
    foreach ($p in $oldProcs) {
        Stop-Process -Id $p.ProcessId -Force -ErrorAction SilentlyContinue
    }
    if (Test-Path $VbsPath) {
        Remove-Item $VbsPath -Force
    }
    Write-Host "[OK] 已关闭后台自动更新守护并移除开机自启项。"
    exit 0
}

$pyCmd = Get-Command python -ErrorAction SilentlyContinue
if (-not $pyCmd) {
    Write-Host "[错误] 未找到 Python，请先安装 Python 3.10+ 并勾选 Add Python to PATH。" -ForegroundColor Red
    exit 1
}
$pythonExe = $pyCmd.Source
$pywCmd = Get-Command pythonw -ErrorAction SilentlyContinue
$runnerExe = if ($pywCmd) { $pywCmd.Source } else { $pythonExe }

$interval = 30
if (Test-Path $ConfigPath) {
    try {
        $cfg = Get-Content $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($cfg.interval_minutes -and [int]$cfg.interval_minutes -ge 5) {
            $interval = [int]$cfg.interval_minutes
        }
    } catch {}
}

Write-Host "=== 1. 立即测试连通托管主机 ==="
& $pythonExe $UpdaterPy --verbose

Write-Host ""
Write-Host "=== 2. 注册零管理员权限开机静默后台自动更新 ==="
foreach ($p in $oldProcs) {
    Stop-Process -Id $p.ProcessId -Force -ErrorAction SilentlyContinue
}

# Write UTF-16LE BOM .vbs so paths with spaces AND Chinese characters always work in WSH
$cmdLine = ('"' + $runnerExe + '" "' + $UpdaterPy + '" --daemon')
$vbsEsc = $cmdLine.Replace('"', '""')
$vbsContent = "CreateObject(""WScript.Shell"").Run ""$vbsEsc"", 0, False`r`n"
[System.IO.File]::WriteAllText($VbsPath, $vbsContent, [System.Text.Encoding]::Unicode)

# Quote $VbsPath explicitly because Start-Process in PS 5.1 does not quote spaces inside paths (e.g. Start Menu)
Start-Process -FilePath 'wscript.exe' -ArgumentList ('//B "' + $VbsPath + '"') -WindowStyle Hidden

Write-Host "[OK] 已开启后台静默自动更新（无需管理员权限）"
Write-Host "     - Skill 目录：$SkillRoot"
Write-Host "     - 开机自启项：$VbsPath"
Write-Host "     - 更新频率：每次登录 + 每 $interval 分钟静默增量拉取（无黑框弹窗）"
Write-Host "     - 主机离线时自动静默跳过；如需改地址直接编辑 sync_config.json"
