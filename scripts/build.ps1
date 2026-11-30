#Requires -Version 5.1
<#
.SYNOPSIS
    编译 StyleHub Word VSTO 插件，输出到 dist\。

.DESCRIPTION
    编译分两种模式：
      1) 若本机存在带 Office/SharePoint 开发工作负载的 Visual Studio，使用其 MSBuild 编译 VSTO 工程；
      2) 否则使用 .NET Framework 自带的 C# 编译器，配合 VSTO 运行时程序集离线生成
         StyleHub.dll / StyleHub.dll.manifest / StyleHub.vsto。
    两种模式都不使用 NuGet、不联网。离线模式会创建本地自签名证书用于清单签名。
#>
param(
    [ValidateSet("Debug", "Release")]
    [string]$Configuration = "Release",

    [string]$CertificatePath,
    [string]$CertificatePassword = "StyleHubLocal",
    [switch]$ForceOfflineBuild
)

[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = "Stop"

$RepoRoot = Split-Path -Parent $PSScriptRoot
$ProjDir = Join-Path $RepoRoot "StyleHub"
$DistDir = Join-Path $RepoRoot "dist"
$BuildDir = Join-Path $RepoRoot ".build"
$ToolDir = Join-Path $RepoRoot "tools\VstoBuild"
$ToolExe = Join-Path $BuildDir "VstoBuild.exe"
$VsHelp = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"

if (-not $CertificatePath) {
    $CertificatePath = Join-Path $BuildDir "stylehub-local.pfx"
}

$FrameworkDir = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319"
$Csc = Join-Path $FrameworkDir "csc.exe"

function Get-MSBuildPath {
    if (-not (Test-Path $VsHelp)) { return $null }
    foreach ($id in @("Microsoft.VisualStudio.Workload.Office",
                      "Microsoft.VisualStudio.Workload.OfficeBuildTools",
                      "Microsoft.VisualStudio.Vsto.BuildTools")) {
        $vsPath = & $VsHelp -latest -products * -requires $id -sort -property installationPath 2>$null |
            Select-Object -First 1
        if (-not $vsPath) { continue }
        $candidate = Join-Path $vsPath "MSBuild\Current\Bin\amd64\MSBuild.exe"
        if (-not (Test-Path $candidate)) {
            $candidate = Join-Path $vsPath "MSBuild\Current\Bin\MSBuild.exe"
        }
        if (Test-Path $candidate) { return $candidate }
    }
    return $null
}

function Find-GacAssembly {
    param([string]$Name)
    foreach ($root in @("C:\Windows\Microsoft.NET\assembly\GAC_MSIL", "C:\Windows\assembly\GAC_MSIL")) {
        if (-not (Test-Path $root)) { continue }
        $hit = Get-ChildItem $root -Directory -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -eq $Name } |
            ForEach-Object { Get-ChildItem $_.FullName -Recurse -Filter "$Name.dll" -ErrorAction SilentlyContinue } |
            Select-Object -First 1
        if ($hit) { return $hit.FullName }
    }
    return $null
}

function Resolve-UtilitiesAssembly {
    # Microsoft.Office.Tools.Common.v4.0.Utilities 提供 AddInBase 基类。
    # VSTO Runtime 不把它放进 GAC，只能随插件一起部署（VS 生成的项目同样如此）。
    $override = $env:STYLEHUB_VSTO_UTILITIES
    if ($override -and (Test-Path $override)) { return $override }

    $roots = @(
        "C:\Program Files\Microsoft Office\root\Office16\ADDINS",
        "C:\Program Files (x86)\Microsoft Office\root\Office16\ADDINS",
        (Join-Path ${env:ProgramFiles(x86)} "MSBuild\Microsoft\VisualStudio\v17.0\OfficeTools"),
        (Join-Path ${env:ProgramFiles(x86)} "Microsoft Visual Studio\2022")
    )
    foreach ($root in $roots) {
        if (-not $root -or -not (Test-Path $root)) { continue }
        $hit = Get-ChildItem $root -Recurse -Filter "Microsoft.Office.Tools.Common.v4.0.Utilities.dll" -ErrorAction SilentlyContinue |
            Select-Object -First 1
        if ($hit) { return $hit.FullName }
    }

    throw ("未找到 Microsoft.Office.Tools.Common.v4.0.Utilities.dll（VSTO 的 AddInBase 基类）。" +
        "请安装 Visual Studio 的 Office/SharePoint 开发工作负载，" +
        "或把已有官方 VSTO 加载项中该 DLL 的路径赋给环境变量 STYLEHUB_VSTO_UTILITIES 后重试。")
}

function Resolve-CSharpCompiler {
    # 旧版 Framework csc 的强名称签名在 Windows 11 上会报 CS1548（8013141e），
    # 因此优先使用随仓库附带的 Roslyn 编译器（tools\roslyn，来源 Microsoft.Net.Compilers.Toolset）。
    # 全程离线，不触发任何 NuGet 还原。
    $vendored = Join-Path $RepoRoot "tools\roslyn\csc.exe"
    if (Test-Path $vendored) {
        return [PSCustomObject]@{ Path = $vendored; LangVersion = "7.3" }
    }

    $candidates = @(
        @{ Path = (Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\Roslyn\csc.exe"); LangVersion = "7.3" },
        @{ Path = (Join-Path ${env:ProgramFiles} "Microsoft Visual Studio\2022\BuildTools\MSBuild\Current\Bin\Roslyn\csc.exe"); LangVersion = "7.3" },
        @{ Path = (Join-Path ${env:ProgramFiles} "Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\Roslyn\csc.exe"); LangVersion = "7.3" },
        @{ Path = $Csc; LangVersion = "5" }
    )
    foreach ($candidate in $candidates) {
        if ($candidate.Path -and (Test-Path $candidate.Path)) {
            return [PSCustomObject]$candidate
        }
    }
    throw "未找到可用的 C# 编译器。"
}

function Invoke-VstoBuildTool {
    param([string[]]$Arguments)

    # 按源码哈希判断是否需要重建，避免沿用旧版本的可执行文件。
    $toolSources = Get-ChildItem $ToolDir -Filter *.cs | ForEach-Object { $_.FullName }
    $stampFile = Join-Path $BuildDir "vstobuild.stamp"
    $stamp = ($toolSources | ForEach-Object {
        if (Test-Path $_) { (Get-FileHash $_ -Algorithm SHA256).Hash } else { "missing" }
    }) -join ";"
    $needBuild = $true
    if ((Test-Path $ToolExe) -and (Test-Path $stampFile)) {
        $needBuild = ((Get-Content $stampFile -Raw).Trim() -ne $stamp)
    }

    if ($needBuild) {
        $toolRsp = Join-Path $BuildDir "vstobuild.rsp"
        $toolLines = @(
            "/nologo",
            "/target:exe",
            "/platform:anycpu",
            "/main:StyleHub.Tools.VstoBuild.Program",
            "/out:`"$ToolExe`"",
            "/r:System.dll",
            "/r:System.Core.dll",
            "/r:System.Security.dll",
            "/r:System.Xml.dll",
            "/r:System.Security.dll",
            "/r:`"$(Join-Path $FrameworkDir 'Microsoft.Build.Framework.dll')`"",
            "/r:`"$(Join-Path $FrameworkDir 'Microsoft.Build.Tasks.v4.0.dll')`""
        )
        foreach ($source in $toolSources) {
            $toolLines += "`"$source`""
        }
        [System.IO.File]::WriteAllLines($toolRsp, $toolLines, (New-Object System.Text.UTF8Encoding($true)))
        & $Csc "@$toolRsp"
        if ($LASTEXITCODE -ne 0) { throw "生成 VSTO 构建工具失败（csc 退出码 $LASTEXITCODE）。" }
        Set-Content -Path $stampFile -Value $stamp -Encoding UTF8
    }

    & $ToolExe @Arguments
    if ($LASTEXITCODE -ne 0) { throw "VSTO 构建工具执行失败（退出码 $LASTEXITCODE）。" }
}

Write-Host "==================================================" -ForegroundColor Cyan
Write-Host "  StyleHub 构建 ($Configuration)" -ForegroundColor Cyan
Write-Host "==================================================" -ForegroundColor Cyan

New-Item -ItemType Directory -Path $BuildDir -Force | Out-Null

$msbuild = if ($ForceOfflineBuild) { $null } else { Get-MSBuildPath }

if ($msbuild) {
    Write-Host "使用 Visual Studio MSBuild: $msbuild" -ForegroundColor Cyan
    & $msbuild (Join-Path $RepoRoot "StyleHub.sln") /t:Rebuild /p:Configuration=$Configuration /p:Platform="Any CPU" /m /v:minimal
    if ($LASTEXITCODE -ne 0) { throw "MSBuild 编译失败，退出码：$LASTEXITCODE" }
    $binDir = Join-Path $ProjDir "bin\$Configuration"
}
else {
    Write-Host "未检测到 VS Office 工作负载，改用 .NET Framework 自带编译器（离线模式）。" -ForegroundColor Yellow
    if (-not (Test-Path $Csc)) { throw "未找到 .NET Framework 4.x C# 编译器：$Csc" }

    $binDir = Join-Path $BuildDir "offline\$Configuration"
    New-Item -ItemType Directory -Path $binDir -Force | Out-Null

    $utilities = Resolve-UtilitiesAssembly
    Copy-Item $utilities $binDir -Force
    $configFile = Join-Path $ProjDir "App.config"
    if (Test-Path $configFile) {
        Copy-Item $configFile (Join-Path $binDir "StyleHub.dll.config") -Force
    }

    $references = @(
        (Join-Path $FrameworkDir "mscorlib.dll"),
        (Join-Path $FrameworkDir "System.dll"),
        (Join-Path $FrameworkDir "System.Core.dll"),
        (Join-Path $FrameworkDir "System.Data.dll"),
        (Join-Path $FrameworkDir "System.Drawing.dll"),
        (Join-Path $FrameworkDir "System.Windows.Forms.dll"),
        (Join-Path $FrameworkDir "System.Xml.dll"),
        (Join-Path $FrameworkDir "System.Xml.Linq.dll"),
        (Join-Path $FrameworkDir "System.Runtime.Serialization.dll"),
        (Join-Path $FrameworkDir "System.IO.Compression.dll"),
        (Join-Path $FrameworkDir "System.IO.Compression.FileSystem.dll"),
        (Join-Path $FrameworkDir "Microsoft.CSharp.dll")
    )

    foreach ($name in @("Microsoft.Office.Interop.Word", "Office")) {
        $hit = Find-GacAssembly $name
        if (-not $hit) { throw "缺少 Office 主互操作程序集：$name.dll" }
        $references += $hit
    }

    foreach ($name in @("Microsoft.Office.Tools.Word",
                        "Microsoft.Office.Tools.Common",
                        "Microsoft.Office.Tools",
                        "Microsoft.Office.Tools.v4.0.Framework",
                        "Microsoft.VisualStudio.Tools.Applications.Runtime")) {
        $hit = Find-GacAssembly $name
        if (-not $hit) { throw "缺少 VSTO 运行时程序集：$name.dll（请安装 VSTO Runtime 2010）。" }
        $references += $hit
    }
    $references += $utilities

    $sources = Get-ChildItem $ProjDir -Recurse -Filter *.cs |
        Where-Object { $_.FullName -notmatch "\\obj\\|\\bin\\" } |
        ForEach-Object { $_.FullName }

    $compileArgs = New-Object System.Collections.Generic.List[string]
    $compileArgs.Add("/nologo")
    $compileArgs.Add("/target:library")
    $compileArgs.Add("/platform:anycpu")
    $compileArgs.Add("/nostdlib+")
    $compiler = Resolve-CSharpCompiler
    $compileArgs.Add("/langversion:" + $compiler.LangVersion)
    $compileArgs.Add("/out:`"$(Join-Path $binDir 'StyleHub.dll')`"")
    $strongNameKey = Join-Path $BuildDir "stylehub.snk"
    Invoke-VstoBuildTool -Arguments @("key", "-snk", $strongNameKey)
    $compileArgs.Add("/keyfile:`"$strongNameKey`"")
    foreach ($reference in ($references | Select-Object -Unique)) {
        $compileArgs.Add("/reference:`"$reference`"")
    }
    foreach ($source in $sources) {
        $compileArgs.Add("`"$source`"")
    }
    $compileArgs.Add("/resource:`"$(Join-Path $ProjDir 'UI\StyleHubRibbon.xml')`",StyleHub.UI.StyleHubRibbon.xml")

    $compileRsp = Join-Path $BuildDir "compile.rsp"
    $compileArgs | Set-Content $compileRsp -Encoding UTF8
    Write-Host "编译源码（$($compiler.Path)）..." -ForegroundColor Cyan
    & $compiler.Path "@$compileRsp"
    if ($LASTEXITCODE -ne 0) { throw "C# 编译失败，退出码：$LASTEXITCODE" }

    Write-Host "生成 VSTO 清单并签名..." -ForegroundColor Cyan
    Invoke-VstoBuildTool -Arguments @(
        "manifest",
        "-appdir", $binDir,
        "-pfx", $CertificatePath,
        "-pfxpassword", $CertificatePassword,
        "-keyname", "StyleHub",
        "-ribbontype", "StyleHub.UI.StyleHubRibbon, StyleHub, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null"
    )
}

if (-not (Test-Path $binDir)) { throw "未找到编译输出目录：$binDir" }

if (Test-Path $DistDir) { Remove-Item $DistDir -Recurse -Force }
New-Item -ItemType Directory -Path $DistDir -Force | Out-Null
Copy-Item (Join-Path $binDir "*") $DistDir -Recurse -Force

foreach ($required in @("StyleHub.dll", "StyleHub.dll.manifest", "StyleHub.vsto",
                       "Microsoft.Office.Tools.Common.v4.0.Utilities.dll")) {
    if (-not (Test-Path (Join-Path $DistDir $required))) {
        throw "构建产物缺失：$required"
    }
}

Write-Host ""
Write-Host "编译成功，输出目录：$DistDir" -ForegroundColor Green
Get-ChildItem $DistDir | Select-Object Name, Length, LastWriteTime | Format-Table -AutoSize
Write-Host "下一步：确认 Word 已保存并关闭后运行 .\scripts\install.ps1" -ForegroundColor Cyan
