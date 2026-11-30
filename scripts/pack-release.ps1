#Requires -Version 5.1
<#
.SYNOPSIS
    生成干净的分发包（仅包含 dist\、scripts\、README.md 与 docs\，自动排除 .build\ 私钥、obj\、bin\ 与 .git\）。
.PARAMETER PruneRoslynLanguages
    可选开关：清理 tools\roslyn\ 下除 zh-Hans 外的小语种目录以减小本地仓库体积。
#>
param(
    [switch]$PruneRoslynLanguages
)

[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = "Stop"

$RepoRoot = Split-Path -Parent $PSScriptRoot
$DistDir = Join-Path $RepoRoot "dist"
if (-not (Test-Path (Join-Path $DistDir "StyleHub.vsto"))) {
    throw "未找到 dist\StyleHub.vsto，请先运行 .\scripts\build.ps1 -Configuration Release。"
}

if ($PruneRoslynLanguages) {
    $roslynDir = Join-Path $RepoRoot "tools\roslyn"
    $removeLangs = @("cs", "de", "es", "fr", "it", "ja", "ko", "pl", "pt-BR", "ru", "tr", "zh-Hant")
    foreach ($lang in $removeLangs) {
        $p = Join-Path $roslynDir $lang
        if (Test-Path $p) {
            Remove-Item $p -Recurse -Force
            Write-Host "已清理冗余语言目录: tools\roslyn\$lang" -ForegroundColor Yellow
        }
    }
}

$ReleaseDir = Join-Path $RepoRoot "release"
New-Item -ItemType Directory -Path $ReleaseDir -Force | Out-Null
$ZipPath = Join-Path $ReleaseDir ("StyleHub_Release_" + (Get-Date -Format "yyyyMMdd_HHmm") + ".zip")
$StageDir = Join-Path $env:TEMP ("StyleHub_Stage_" + [Guid]::NewGuid().ToString("N"))

try {
    New-Item -ItemType Directory -Path $StageDir -Force | Out-Null
    Copy-Item $DistDir (Join-Path $StageDir "dist") -Recurse -Force
    Copy-Item (Join-Path $RepoRoot "scripts") (Join-Path $StageDir "scripts") -Recurse -Force
    if (Test-Path (Join-Path $RepoRoot "README.md")) {
        Copy-Item (Join-Path $RepoRoot "README.md") $StageDir -Force
    }
    if (Test-Path (Join-Path $RepoRoot "CHANGELOG_V1.1.md")) {
        Copy-Item (Join-Path $RepoRoot "CHANGELOG_V1.1.md") $StageDir -Force
    }
    foreach ($extra in @("LICENSE", "CONTRIBUTING.md")) {
        $source = Join-Path $RepoRoot $extra
        if (Test-Path $source) {
            Copy-Item $source $StageDir -Force
        }
    }
    if (Test-Path (Join-Path $RepoRoot "docs")) {
        Copy-Item (Join-Path $RepoRoot "docs") (Join-Path $StageDir "docs") -Recurse -Force
    }

    if (Test-Path $ZipPath) { Remove-Item $ZipPath -Force }
    Compress-Archive -Path (Join-Path $StageDir "*") -DestinationPath $ZipPath -CompressionLevel Optimal
    Write-Host "干净发布包已生成：$ZipPath" -ForegroundColor Green
    Write-Host "（已自动排除 .build 私钥、obj/bin 缓存与 .git 历史）" -ForegroundColor Cyan
}
finally {
    if (Test-Path $StageDir) {
        Remove-Item $StageDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}
