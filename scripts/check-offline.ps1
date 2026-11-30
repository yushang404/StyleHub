#Requires -Version 5.1
<#
.SYNOPSIS
    静态检查仓库是否仍然满足离线与不污染原则（只读，不修改任何文件）。

.DESCRIPTION
    检查四项硬性约束，任何一项失败都以退出码 1 结束，可直接用于 CI 或提交前自检：
      1) 源码中不出现网络 API 调用；
      2) 项目不引用 NuGet 包（无 PackageReference / packages.config / *.nupkg）；
      3) 代码不通过 COM 的 NormalTemplate 改写 Normal.dotm；
      4) 没有把证书私钥、密钥文件纳入版本控制。

    检查对象优先取 `git ls-files`（即真正会被发布的内容）；没有 Git 时退化为文件系统遍历。
    在 Windows PowerShell 5.1 与 PowerShell 7（Windows / macOS / Linux）上均可运行。
#>
param(
    [string]$RepoRoot = (Split-Path -Parent $PSScriptRoot)
)

[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = "Stop"

$SelfPath = $MyInvocation.MyCommand.Path
if (-not $SelfPath) { $SelfPath = $PSCommandPath }
$RepoRoot = (Resolve-Path -LiteralPath $RepoRoot).Path

$SourceExtensions = @(".cs", ".ps1", ".csproj", ".props", ".targets", ".psm1")
$IgnoredDirs = @("/.git/", "/dist/", "/bin/", "/obj/", "/release/", "/work/", "/.build/", "/tools/roslyn/")

function Get-TargetFiles {
    $gitDir = Join-Path $RepoRoot ".git"
    if (-not (Test-Path -LiteralPath $gitDir)) {
        Get-ChildItem -LiteralPath $RepoRoot -Recurse -File -ErrorAction SilentlyContinue |
            Where-Object {
                $normalized = "/" + ($_.FullName.Substring($RepoRoot.Length).TrimStart('\') -replace '\\', '/')
                -not ($IgnoredDirs | Where-Object { $normalized.StartsWith($_) })
            }
        return
    }

    Push-Location -LiteralPath $RepoRoot
    $previous = $ErrorActionPreference
    try {
        $ErrorActionPreference = "Continue"
        $tracked = & git ls-files 2>$null
        if ($LASTEXITCODE -eq 0 -and $tracked) {
            foreach ($rel in $tracked) {
                $full = Join-Path $RepoRoot ($rel -replace '/', '\')
                if (Test-Path -LiteralPath $full -PathType Leaf) {
                    Get-Item -LiteralPath $full
                }
            }
            return
        }
    }
    finally {
        $ErrorActionPreference = $previous
        Pop-Location
    }
}

$allFiles = @(Get-TargetFiles)
$sourceFiles = @($allFiles | Where-Object { $SourceExtensions -contains $_.Extension })

$problems = New-Object System.Collections.Generic.List[string]
$passed = New-Object System.Collections.Generic.List[string]

function Add-Hits {
    param(
        [string]$Title,
        [object[]]$Hits
    )
    if ($Hits.Count -eq 0) { return $false }
    $problems.Add("$Title（$($Hits.Count) 处）：")
    foreach ($hit in $Hits) {
        $rel = $hit.Path.Substring($RepoRoot.Length).TrimStart('\', '/')
        $problems.Add("  ${rel}:$($hit.LineNumber): $($hit.Line.Trim())")
    }
    return $true
}

Write-Host "==================================================" -ForegroundColor Cyan
Write-Host "  StyleHub - offline / no-pollution policy check" -ForegroundColor Cyan
Write-Host "==================================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "RepoRoot : $RepoRoot"
Write-Host "Files    : $($allFiles.Count) (source: $($sourceFiles.Count))"
Write-Host ""

# 1) 网络 API
$networkPattern = 'new\s+HttpClient|HttpWebRequest|WebClient|System\.Net\.Sockets|Dns\.GetHost|Invoke-RestMethod|Invoke-WebRequest|Start-BitsTransfer'
$networkHits = @($sourceFiles |
    Where-Object { $_.FullName -ne $SelfPath } |
    Select-String -Pattern $networkPattern -ErrorAction SilentlyContinue |
    Where-Object { $_.Line -notmatch '^\s*(//|///|#|\*|<!--)' })
if (-not (Add-Hits -Title "网络 API 调用" -Hits $networkHits)) {
    $passed.Add("[通过] 无网络 API 调用")
}

# 2) NuGet 依赖
$nugetFiles = @($allFiles | Where-Object { $_.Name -in @("packages.config", "project.assets.json") -or $_.Extension -eq ".nupkg" })
$packageRefs = @($sourceFiles |
    Where-Object { $_.Extension -in @(".csproj", ".props", ".targets") } |
    Select-String -Pattern '<PackageReference' -ErrorAction SilentlyContinue)
if ($nugetFiles.Count -eq 0 -and $packageRefs.Count -eq 0) {
    $passed.Add("[通过] 零 NuGet 依赖")
}
else {
    foreach ($file in $nugetFiles) { $problems.Add("  NuGet 文件：$($file.FullName)") }
    [void](Add-Hits -Title "PackageReference 引用" -Hits $packageRefs)
}

# 3) NormalTemplate（COM 改写 Normal.dotm 的唯一途径）
$normalHits = @($sourceFiles |
    Where-Object { $_.FullName -ne $SelfPath } |
    Select-String -Pattern 'NormalTemplate' -ErrorAction SilentlyContinue |
    Where-Object {
        $_.Line -notmatch '^\s*(//|///|#|\*|<!--)'
    })
if (-not (Add-Hits -Title "代码引用 NormalTemplate" -Hits $normalHits)) {
    $passed.Add("[通过] 不触碰 NormalTemplate / Normal.dotm")
}

# 4) 私钥与证书
$secretFiles = @($allFiles | Where-Object { $_.Extension -in @(".pfx", ".snk", ".pem", ".key") })
$secretHits = @($sourceFiles |
    Where-Object { $_.FullName -ne $SelfPath } |
    Select-String -Pattern 'BEGIN (RSA|OPENSSH|EC|PRIVATE) ' -ErrorAction SilentlyContinue)
if ($secretFiles.Count -eq 0 -and $secretHits.Count -eq 0) {
    $passed.Add("[通过] 无私钥 / 证书文件")
}
else {
    foreach ($file in $secretFiles) { $problems.Add("  私钥文件：$($file.FullName)") }
    [void](Add-Hits -Title "内嵌私钥" -Hits $secretHits)
}

Write-Host ""
foreach ($line in $passed) { Write-Host $line -ForegroundColor Green }

if ($problems.Count -gt 0) {
    Write-Host ""
    foreach ($line in $problems) { Write-Host $line -ForegroundColor Red }
    Write-Host ""
    Write-Host "离线策略检查失败。" -ForegroundColor Red
    exit 1
}

Write-Host ""
Write-Host "离线策略检查全部通过。" -ForegroundColor Green
exit 0
