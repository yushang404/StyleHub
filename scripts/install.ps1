#Requires -Version 5.1
<#
.SYNOPSIS
    安装 StyleHub Word VSTO 插件。

.DESCRIPTION
    只写入当前用户范围：
      - %LOCALAPPDATA%\StyleHub\App          程序目录
      - HKCU\Software\Microsoft\Office\Word\Addins\StyleHub   加载项注册
      - HKCU\Software\Microsoft\VSTO\Security\Inclusion\<GUID> 本加载项信任项
    不修改 Normal.dotm、不修改 MathType / Zotero 等其他加载项、不放宽宏安全级别。
#>
param(
    [string]$InstallDir = (Join-Path $env:LOCALAPPDATA "StyleHub\App")
)

[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = "Stop"

$RepoRoot = Split-Path -Parent $PSScriptRoot
$DistDir = Join-Path $RepoRoot "dist"
$BuildDir = Join-Path $RepoRoot ".build"
$ToolExe = Join-Path $BuildDir "VstoBuild.exe"
$CertificatePath = Join-Path $BuildDir "stylehub-local.pfx"
$CertificatePassword = "StyleHubLocal"

if (-not (Test-Path $DistDir)) {
    throw "未找到 $DistDir。请先运行 .\scripts\build.ps1 -Configuration Release。"
}

foreach ($required in @("StyleHub.vsto", "StyleHub.dll", "StyleHub.dll.manifest",
                       "Microsoft.Office.Tools.Common.v4.0.Utilities.dll")) {
    $path = Join-Path $DistDir $required
    if (-not (Test-Path $path)) {
        throw "发布产物不完整，缺少 $required。请重新运行 .\scripts\build.ps1。"
    }
}

# 只有在用户真的开着 Word 文档时才中止；后台 COM 自动化实例（无主窗口）不影响安装。
$wordProc = Get-Process -Name "WINWORD" -ErrorAction SilentlyContinue
$wordWindow = $wordProc | Where-Object { $_.MainWindowTitle }
if ($wordWindow) {
    throw "检测到 Microsoft Word 正在运行，请先保存文档并完全关闭 Word 后再安装。"
}
if ($wordProc) {
    Write-Host "提示：检测到无窗口的 WINWORD.EXE 自动化实例（非用户文档），本次安装不受影响。" -ForegroundColor Yellow
}

New-Item -ItemType Directory -Path $InstallDir -Force | Out-Null
Copy-Item (Join-Path $DistDir "*") $InstallDir -Recurse -Force

$installedVsto = Join-Path $InstallDir "StyleHub.vsto"
$manifestUri = "file:///" + ($installedVsto -replace "\\", "/") + "|vstolocal"

# VSTO 对本地清单的信任来自“用户包含列表”，这里只为 StyleHub 写一条；
# 公钥必须取自安装后的程序集（见 VstoBuild trust 的实现）。
if (-not (Test-Path $ToolExe) -or -not (Test-Path $CertificatePath)) {
    throw "缺少构建工具或签名证书，请先运行 .\scripts\build.ps1。"
}
& $ToolExe trust -appdir $InstallDir -pfx $CertificatePath -pfxpassword $CertificatePassword
if ($LASTEXITCODE -ne 0) {
    throw "写入 VSTO 包含列表失败（退出码 $LASTEXITCODE）。"
}

# 仅注册当前用户的 StyleHub 项，不影响 MathType / Zotero 等其他插件
$regPath = "HKCU:\Software\Microsoft\Office\Word\Addins\StyleHub"
New-Item -Path $regPath -Force | Out-Null
Set-ItemProperty -Path $regPath -Name "FriendlyName" -Value "StyleHub 样式中心" -Type String
Set-ItemProperty -Path $regPath -Name "Description" -Value "Word 原生全局样式库加载项（离线版）" -Type String
Set-ItemProperty -Path $regPath -Name "LoadBehavior" -Value 3 -Type DWord
Set-ItemProperty -Path $regPath -Name "Manifest" -Value $manifestUri -Type String

Write-Host ""
Write-Host "StyleHub 安装成功！" -ForegroundColor Green
Write-Host "  安装目录: $InstallDir"
Write-Host "  注册表项: $regPath"
Write-Host "  Manifest: $manifestUri"
Write-Host "  数据目录: $(Join-Path $env:APPDATA 'StyleHub') (首次启动 Word 时自动初始化)"
Write-Host ""
Write-Host "现在可以启动 Microsoft Word，检查功能区是否出现[样式中心]选项卡。" -ForegroundColor Cyan
