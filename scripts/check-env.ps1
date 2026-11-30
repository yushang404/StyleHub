#Requires -Version 5.1
<#
.SYNOPSIS
    StyleHub 开发与安装前环境检测脚本（只读检查，不修改任何系统或 Office 设置）
#>
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = "SilentlyContinue"

Write-Host "==================================================" -ForegroundColor Cyan
Write-Host "  StyleHub — Windows Word VSTO 环境检测报告" -ForegroundColor Cyan
Write-Host "==================================================" -ForegroundColor Cyan
Write-Host ""

# 1. 操作系统
$os = Get-CimInstance Win32_OperatingSystem
Write-Host "[1] 操作系统" -ForegroundColor Yellow
Write-Host "    版本: $($os.Caption) ($($os.Version)) | 架构: $($os.OSArchitecture)"

# 2. .NET Framework 4.8 检测
Write-Host "[2] .NET Framework 4.8" -ForegroundColor Yellow
$ndp = Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full"
if ($ndp -and $ndp.Release -ge 528040) {
    Write-Host "    [通过] 已安装 .NET Framework 4.8+ (Release = $($ndp.Release))" -ForegroundColor Green
} else {
    Write-Host "    [缺失] 未检测到 .NET Framework 4.8 (Release = $($ndp.Release))" -ForegroundColor Red
}

# 3. Microsoft Office / Word 版本与位数
Write-Host "[3] Microsoft Office / Word" -ForegroundColor Yellow
$wordExe = $null
$wordPaths = @(
    "HKLM:\SOFTWARE\Microsoft\Office\16.0\Word\InstallRoot",
    "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\16.0\Word\InstallRoot",
    "HKLM:\SOFTWARE\Microsoft\Office\15.0\Word\InstallRoot",
    "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\15.0\Word\InstallRoot"
)
foreach ($p in $wordPaths) {
    $val = (Get-ItemProperty $p).Path
    if ($val -and (Test-Path (Join-Path $val "WINWORD.EXE"))) {
        $wordExe = Join-Path $val "WINWORD.EXE"
        break
    }
}

$c2r = Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration"
if ($c2r -and $c2r.Platform) {
    Write-Host "    安装方式: Click-to-Run | 版本: $($c2r.VersionToReport) | 位数: $($c2r.Platform)" -ForegroundColor Green
}
if ($wordExe) {
    $fv = (Get-Item $wordExe).VersionInfo.FileVersion
    $bitness = if ($wordExe -match "Program Files \(x86\)") { "32 位 (x86)" } else { "64 位 (x64)" }
    Write-Host "    [通过] WINWORD.EXE: $wordExe" -ForegroundColor Green
    Write-Host "    文件版本: $fv | 推测位数: $bitness"
} else {
    Write-Host "    [缺失] 未找到 WINWORD.EXE，请确认已安装桌面版 Microsoft Word。" -ForegroundColor Red
}

# 4. VSTO 2010 Runtime
# 说明：不同 VSTO 版本注册键名不同（v4 / v4R / v4M）。本机为 v4（10.0.60910），
# 仅检查 v4R 会误报缺失，因此按 v4R -> v4 -> CLSID 探测，同时区分位数。
Write-Host "[4] Visual Studio Tools for Office (VSTO) Runtime" -ForegroundColor Yellow
$vstoCandidates = @(
    @{ Path = "HKLM:\SOFTWARE\Microsoft\VSTO Runtime Setup\v4R"; Bitness = "64 位" },
    @{ Path = "HKLM:\SOFTWARE\WOW6432Node\Microsoft\VSTO Runtime Setup\v4R"; Bitness = "32 位" },
    @{ Path = "HKLM:\SOFTWARE\Microsoft\VSTO Runtime Setup\v4"; Bitness = "64 位" },
    @{ Path = "HKLM:\SOFTWARE\WOW6432Node\Microsoft\VSTO Runtime Setup\v4"; Bitness = "32 位" }
)
$vstoFound = @()
foreach ($c in $vstoCandidates) {
    $props = Get-ItemProperty $c.Path
    if ($props -and $props.Version) {
        $vstoFound += [PSCustomObject]@{ Version = $props.Version; Bitness = $c.Bitness; Key = $c.Path }
    }
}
foreach ($v in $vstoFound) {
    Write-Host "    [通过] VSTO Runtime $($v.Version) ($($v.Bitness) 注册视图)" -ForegroundColor Green
}

# 版本键只反映安装包注册视图；实际能否被 Word 加载取决于对应位数的 VSTOLoader.dll 是否注册。
# 依次检查 64 位 / 32 位 CLSID，并按 PE 头确认 Loader 位数，避免[装了 32 位就误判 64 位可用]。
$loaderBitness = @{}
foreach ($view in @(
    @{ Key = "HKLM:\SOFTWARE\Classes\CLSID\{64654B35-A024-4807-89D3-C6FDB5A260C7}\InprocServer32"; Bits = "64 位" },
    @{ Key = "HKLM:\SOFTWARE\Classes\WOW6432Node\CLSID\{64654B35-A024-4807-89D3-C6FDB5A260C7}\InprocServer32"; Bits = "32 位" }
)) {
    $loader = (Get-ItemProperty $view.Key).'(default)'
    if ($loader -and (Test-Path $loader)) {
        $machine = $null
        try {
            $fs = [IO.File]::OpenRead($loader)
            $br = New-Object IO.BinaryReader($fs)
            $fs.Position = 0x3C
            $peOffset = $br.ReadInt32()
            $fs.Position = $peOffset + 4
            $machine = $br.ReadUInt16()
            $br.Close(); $fs.Close()
        } catch { }
        $actual = switch ($machine) { 0x8664 { "64 位" } 0x014C { "32 位" } default { $view.Bits } }
        $loaderBitness[$actual] = $loader
        Write-Host "    [通过] VSTOLoader.dll ($actual): $loader" -ForegroundColor Green
    }
}
if ($vstoFound.Count -eq 0 -and $loaderBitness.Count -eq 0) {
    Write-Host "    [缺失] 未检测到 VSTO 运行时，请安装 vstor_redist.exe。" -ForegroundColor Red
}
if ($c2r -and $c2r.Platform -eq "x64" -and -not $loaderBitness.ContainsKey("64 位")) {
    Write-Host "    [警告] Word 为 64 位，但未检测到 64 位 VSTO 运行时；插件可能无法加载。" -ForegroundColor Red
}

# 5. Visual Studio / MSBuild 与 Office 开发工作负载
Write-Host "[5] Visual Studio / MSBuild 与 Office 开发组件" -ForegroundColor Yellow
$vswhere = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
if (Test-Path $vswhere) {
    $vsPath = & $vswhere -latest -products * -requires Microsoft.Component.MSBuild -property installationPath
    $msbuild = & $vswhere -latest -products * -requires Microsoft.Component.MSBuild -find "MSBuild\**\Bin\MSBuild.exe" | Select-Object -First 1
    # VSTO 项目生成依赖 VSTO Build Tools 目标（Microsoft.VisualStudio.Tools.Office.targets），
    # 该能力由 Office/SharePoint 生成工具提供；完整 IDE 对应 Workload.Office。
    $hasVstoTargets = $false
    foreach ($id in @("Microsoft.VisualStudio.Vsto.BuildTools", "Microsoft.VisualStudio.Workload.Office", "Microsoft.VisualStudio.Workload.OfficeBuildTools")) {
        $hit = & $vswhere -latest -products * -requires $id -property installationPath
        if ($hit) { $hasVstoTargets = $true; Write-Host "    [通过] 已安装组件: $id" -ForegroundColor Green; break }
    }
    if ($vsPath) {
        Write-Host "    Visual Studio: $vsPath" -ForegroundColor Green
        Write-Host "    MSBuild: $msbuild"
    } else {
        Write-Host "    [警告] 未找到包含 MSBuild 的 Visual Studio 实例。" -ForegroundColor Red
    }
    if ($hasVstoTargets) {
        Write-Host "    [通过] VSTO Build Tools 可用 (Office 项目生成目标存在)" -ForegroundColor Green
    } else {
        Write-Host "    [缺失] 未检测到 VSTO Build Tools。请在 Visual Studio Installer 中安装「Office/SharePoint 开发」工作负载（Build Tools 对应 Office/SharePoint 生成工具）。" -ForegroundColor Red
    }
} else {
    Write-Host "    [提示] 未找到 Visual Studio Installer (vswhere.exe)。" -ForegroundColor Yellow
    Write-Host "           可使用仓库内置离线工具链构建：tools\roslyn 编译器 + tools\VstoBuild 清单工具。" -ForegroundColor Yellow
    Write-Host "           如需 VS/MSBuild 原生构建，请安装 Visual Studio 2022 的「Office/SharePoint 开发」工作负载。" -ForegroundColor Yellow
}

# 6. Git 与已有 Word 加载项（只读检查，验证与 MathType / Zotero 共存）
Write-Host "[6] Git 与现有 Word 加载项" -ForegroundColor Yellow
$gitCmd = Get-Command git
if ($gitCmd) {
    Write-Host "    Git: $(& git --version)" -ForegroundColor Green
} else {
    Write-Host "    Git: 未安装" -ForegroundColor Yellow
}

$addinKeys = @(
    "HKCU:\Software\Microsoft\Office\Word\Addins",
    "HKLM:\Software\Microsoft\Office\Word\Addins",
    "HKLM:\Software\WOW6432Node\Microsoft\Office\Word\Addins"
)
Write-Host "    当前已注册的 Word COM/VSTO 加载项:"
foreach ($k in $addinKeys) {
    if (Test-Path $k) {
        Get-ChildItem $k | ForEach-Object {
            $props = Get-ItemProperty $_.PSPath
            Write-Host "      - $($_.PSChildName) (LoadBehavior=$($props.LoadBehavior), 描述=$($props.FriendlyName))"
        }
    }
}

$hasOfflineToolchain = (Test-Path (Join-Path (Split-Path -Parent $PSScriptRoot) "tools\roslyn\csc.exe")) -and
    (Test-Path (Join-Path (Split-Path -Parent $PSScriptRoot) "tools\VstoBuild\Program.cs"))

Write-Host ""
if ($hasOfflineToolchain) {
    Write-Host "检测完成。未安装 Visual Studio 时，build.ps1 会自动使用仓库内置离线工具链。" -ForegroundColor Cyan
} else {
    Write-Host "检测完成。当前未找到离线构建工具链，请安装 Visual Studio Office/SharePoint 工作负载。" -ForegroundColor Yellow
}
