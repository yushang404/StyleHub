#Requires -Version 5.1
<#
.SYNOPSIS
    StyleHub 故障诊断脚本：检查 LoadBehavior、Word 禁用项、本地数据目录、残留进程及最近日志。
#>
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = "SilentlyContinue"

Write-Host "==================================================" -ForegroundColor Cyan
Write-Host "  StyleHub 故障诊断报告" -ForegroundColor Cyan
Write-Host "==================================================" -ForegroundColor Cyan

# 1. 注册表状态
$regPath = "HKCU:\Software\Microsoft\Office\Word\Addins\StyleHub"
Write-Host "[1] 注册表加载状态" -ForegroundColor Yellow
if (Test-Path $regPath) {
    $props = Get-ItemProperty $regPath
    Write-Host "    FriendlyName : $($props.FriendlyName)"
    Write-Host "    LoadBehavior : $($props.LoadBehavior) (3=正常启动加载, 2=已禁用/未加载)"
    Write-Host "    Manifest     : $($props.Manifest)"
    if ($props.LoadBehavior -ne 3) {
        Write-Host "    [提示] LoadBehavior 非 3，可在 Word[文件->选项->加载项->COM 加载项]重新勾选，或重新运行 install.ps1。" -ForegroundColor Red
    }
} else {
    Write-Host "    [未安装] 未找到 $regPath" -ForegroundColor Red
}

# 2. 检查 Word 禁用项目 (Resiliency\DisabledItems)
Write-Host "[2] Word 禁用项目检查" -ForegroundColor Yellow
$disabledKey = "HKCU:\Software\Microsoft\Office\16.0\Word\Resiliency\DisabledItems"
if (Test-Path $disabledKey) {
    $items = Get-ItemProperty $disabledKey
    $found = $false
    foreach ($p in $items.PSObject.Properties) {
        if ($p.Value -is [byte[]]) {
            $str = [System.Text.Encoding]::Unicode.GetString($p.Value)
            if ($str -match "StyleHub") {
                $found = $true
                Write-Host "    [警告] 检测到 StyleHub 被 Word 列入禁用项！请在 Word -> 选项 -> 加载项 -> 管理[禁用项目]中重新启用。" -ForegroundColor Red
            }
        }
    }
    if (-not $found) {
        Write-Host "    [正常] 未发现 StyleHub 处于 Word 禁用列表。" -ForegroundColor Green
    }
} else {
    Write-Host "    [正常] 无 DisabledItems 记录。" -ForegroundColor Green
}

# 3. 本地数据目录完整性
Write-Host "[3] 本地数据目录 (%APPDATA%\StyleHub)" -ForegroundColor Yellow
$dataDir = Join-Path $env:APPDATA "StyleHub"
if (Test-Path $dataDir) {
    Write-Host "    目录存在: $dataDir" -ForegroundColor Green
    $idx = Join-Path $dataDir "libraries.json"
    $cfg = Join-Path $dataDir "config.json"
    $tplDir = Join-Path $dataDir "templates"
    Write-Host "    libraries.json: $(if (Test-Path $idx) { '存在' } else { '缺失' })"
    Write-Host "    config.json   : $(if (Test-Path $cfg) { '存在' } else { '缺失' })"
    $dotxCount = if (Test-Path $tplDir) { (Get-ChildItem $tplDir -Filter "*.dotx").Count } else { 0 }
    Write-Host "    DOTX 模板数量 : $dotxCount"
} else {
    Write-Host "    [提示] 数据目录尚未生成（首次在 Word 中成功加载后自动创建）。" -ForegroundColor Yellow
}

# 4. 检查残留 WINWORD.EXE 进程
Write-Host "[4] WINWORD.EXE 进程状态" -ForegroundColor Yellow
$procs = Get-Process -Name "WINWORD" -ErrorAction SilentlyContinue
if ($procs) {
    $procs | Select-Object Id, MainWindowTitle, StartTime | Format-Table -AutoSize
} else {
    Write-Host "    [正常] 当前无运行中或残留的 WINWORD.EXE 进程。" -ForegroundColor Green
}

# 5. 最近 20 条运行日志
Write-Host "[5] 最近运行日志" -ForegroundColor Yellow
$logFile = Join-Path $dataDir "logs\stylehub.log"
if (Test-Path $logFile) {
    Get-Content $logFile -Tail 20
} else {
    Write-Host "    暂无日志文件。"
}
