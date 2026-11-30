#Requires -Version 5.1
<#
.SYNOPSIS
    卸载 StyleHub Word VSTO 插件（仅移除 StyleHub 注册表项、信任项与程序目录，
    绝不影响 MathType、Zotero 及 Normal.dotm）。
#>
param(
    [string]$InstallDir = (Join-Path $env:LOCALAPPDATA "StyleHub\App"),
    [switch]$RemoveUserData
)

[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = "Stop"

$wordProc = @(Get-Process -Name "WINWORD" -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle })
if ($wordProc.Count -gt 0) {
    throw "检测到 Microsoft Word 正在运行，请先保存并关闭 Word 后再卸载。"
}

function Remove-DirectoryWithRetry {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,
        [int]$Attempts = 6
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        return
    }

    $lastError = $null
    for ($attempt = 1; $attempt -le $Attempts; $attempt++) {
        try {
            Remove-Item -LiteralPath $Path -Recurse -Force -ErrorAction Stop
            if (-not (Test-Path -LiteralPath $Path)) {
                return
            }
        }
        catch {
            $lastError = $_.Exception.Message
        }

        if ($attempt -lt $Attempts) {
            Start-Sleep -Milliseconds (400 * $attempt)
        }
    }

    throw "无法删除程序目录: $Path。可能被 Word、VSTO 加载器或其他进程占用，请关闭相关程序后重试。原始错误: $lastError"
}

# 1. 先删除程序目录；失败时保留注册项，避免半卸载。
if (Test-Path -LiteralPath $InstallDir) {
    Remove-DirectoryWithRetry -Path $InstallDir
    Write-Host "已删除程序目录: $InstallDir" -ForegroundColor Green
}
else {
    Write-Host "未检测到程序目录（可能已卸载）。" -ForegroundColor Yellow
}

# 2. 移除 HKCU 中 StyleHub 的加载项注册。
$regPath = "HKCU:\Software\Microsoft\Office\Word\Addins\StyleHub"
if (Test-Path $regPath) {
    Remove-Item -Path $regPath -Recurse -Force
    Write-Host "已移除注册表项: $regPath" -ForegroundColor Green
}
else {
    Write-Host "未检测到 StyleHub 注册表项（可能已卸载）。" -ForegroundColor Yellow
}

# 3. 只移除指向本插件安装目录的 VSTO 包含列表项。
$installedVsto = Join-Path $InstallDir "StyleHub.vsto"
$installedUrl = "file:///" + ($installedVsto -replace "\\", "/")
$inclusionRoot = "HKCU:\Software\Microsoft\VSTO\Security\Inclusion"
if (Test-Path $inclusionRoot) {
    foreach ($key in @(Get-ChildItem $inclusionRoot)) {
        $entryUrl = (Get-ItemProperty $key.PSPath -ErrorAction SilentlyContinue).Url
        if ($entryUrl -and $entryUrl.Equals($installedUrl, [StringComparison]::OrdinalIgnoreCase)) {
            Remove-Item -LiteralPath $key.PSPath -Force
            Write-Host "已移除 VSTO 包含列表项: $($key.PSChildName)" -ForegroundColor Green
        }
    }
}

$dataDir = Join-Path $env:APPDATA "StyleHub"
if ($RemoveUserData) {
    if (Test-Path -LiteralPath $dataDir) {
        Remove-DirectoryWithRetry -Path $dataDir
        Write-Host "已删除用户样式库数据目录: $dataDir" -ForegroundColor Yellow
    }
}
else {
    Write-Host "已保留个人样式库数据目录: $dataDir（如需一并删除请附加 -RemoveUserData 参数）。" -ForegroundColor Cyan
}

Write-Host "StyleHub 卸载完成，未修改其他 Word 加载项或 Normal.dotm。" -ForegroundColor Green
