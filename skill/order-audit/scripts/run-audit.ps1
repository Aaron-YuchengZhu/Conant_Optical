# Unified command entry for two audit routes:
#   Legacy   : audit.ps1 + build-report.ps1
#   Standard : standard-audit.ps1
#   Compare  : run both and write a side-by-side comparison summary
param(
    [ValidateSet('legacy', 'old', 'standard', 'compare')]
    [string]$Mode = 'legacy',
    [string]$Root,
    [string]$Manifest,
    [string]$Mapping,
    [string]$U8Mapping,
    [string]$CustomerCode,
    [string]$StandardTable,
    [string]$PI,
    [string]$OutDir,
    [switch]$NoReport,
    [switch]$StrictPowerLayout,
    [switch]$AssumePairToPiece,
    [switch]$KeepExampleRow,
    [double]$NameSimilarityThreshold = 0.72
)

$ErrorActionPreference = 'Stop'
$Mode = switch ($Mode.ToLowerInvariant()) {
    'old' { 'legacy' }
    default { $Mode.ToLowerInvariant() }
}

$stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
if (-not $OutDir) {
    $OutDir = Join-Path (Join-Path (Get-Location) '运行结果') ("{0}_{1}" -f $Mode, $stamp)
}
$OutDir = [System.IO.Path]::GetFullPath($OutDir)
if (-not (Test-Path -LiteralPath $OutDir)) { New-Item -ItemType Directory -Path $OutDir -Force | Out-Null }

$auditScript = Join-Path $PSScriptRoot 'audit.ps1'
$reportScript = Join-Path $PSScriptRoot 'build-report.ps1'
$standardScript = Join-Path $PSScriptRoot 'standard-audit.ps1'

function Resolve-RequiredPath([string]$Path, [string]$Name) {
    if (-not $Path) { throw "缺少参数 -$Name" }
    if (-not (Test-Path -LiteralPath $Path)) { throw "$Name 不存在：$Path" }
    (Resolve-Path -LiteralPath $Path).Path
}

function Invoke-LegacyRoute([string]$TargetRoot) {
    $legacyDir = Join-Path $OutDir 'legacy'
    New-Item -ItemType Directory -Path $legacyDir -Force | Out-Null
    $json = Join-Path $legacyDir 'audit_results.json'
    $callArgs = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $auditScript, '-Root', $TargetRoot, '-Out', $json)
    if ($Manifest) { $callArgs += @('-Manifest', (Resolve-Path -LiteralPath $Manifest).Path) }
    if ($Mapping) { $callArgs += @('-Mapping', (Resolve-Path -LiteralPath $Mapping).Path) }
    if ($U8Mapping) { $callArgs += @('-U8Mapping', (Resolve-Path -LiteralPath $U8Mapping).Path) }
    if ($CustomerCode) { $callArgs += @('-CustomerCode', $CustomerCode) }
    if ($StrictPowerLayout) { $callArgs += '-StrictPowerLayout' }

    & pwsh @callArgs
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $json)) {
        throw "老路线执行失败，退出码 $LASTEXITCODE"
    }

    $report = $null
    if (-not $NoReport) {
        $report = Join-Path $legacyDir '核对报告.xlsx'
        & pwsh -NoProfile -ExecutionPolicy Bypass -File $reportScript -Data $json -Out $report
        if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $report)) {
            throw "老路线报告生成失败，退出码 $LASTEXITCODE"
        }
    }
    [pscustomobject]@{ Json = $json; Report = $report; Dir = $legacyDir }
}

function Invoke-StandardRoute([string]$TablePath, [string]$PiPath) {
    $standardDir = Join-Path $OutDir 'standard'
    New-Item -ItemType Directory -Path $standardDir -Force | Out-Null
    $json = Join-Path $standardDir 'standard_audit.json'
    $callArgs = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $standardScript, '-StandardTable', $TablePath, '-Out', $json, '-NameSimilarityThreshold', "$NameSimilarityThreshold")
    if ($PiPath) { $callArgs += @('-PI', $PiPath) }
    if ($AssumePairToPiece) { $callArgs += '-AssumePairToPiece' }
    if ($KeepExampleRow) { $callArgs += '-KeepExampleRow' }

    & pwsh @callArgs
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $json)) {
        throw "标准表路线执行失败，退出码 $LASTEXITCODE"
    }
    [pscustomobject]@{ Json = $json; Summary = [System.IO.Path]::ChangeExtension($json, '.md'); Dir = $standardDir }
}

function Read-LegacyStats([string]$Path) {
    $d = Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json
    $orders = @($d.Orders)
    $issues = @($d.Issues)
    [pscustomobject]@{
        RunId = $d.Meta.RunId
        Version = $d.Meta.ScriptVersion
        Orders = $orders.Count
        Issues = $issues.Count
        Pending = @($d.Pending | Where-Object { $_ }).Count
        QtyMismatch = @($orders | Where-Object { $_.QtyVerdict -eq '不一致' }).Count
        PriceMismatch = @($orders | Where-Object { $_.PriceVerdict -eq '不一致' }).Count
        NameUnmapped = @($orders | Where-Object { $_.NameVerdict -notin @('已映射', '未核对') }).Count
        IssueTypes = @($issues | ForEach-Object { $_.Type } | Group-Object | ForEach-Object { "$($_.Name)($($_.Count))" }) -join '、'
    }
}

function Read-StandardStats([string]$Path) {
    $d = Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json
    [pscustomobject]@{
        RunId = $d.Meta.RunId
        Version = $d.Meta.ScriptVersion
        Verdict = $d.Summary.Verdict
        StandardRows = $d.Summary.StandardRows
        Groups = $d.Summary.StandardGroups
        PiLines = $d.Summary.PiLines
        Matched = $d.Summary.MatchedGroups
        QtyMismatch = $d.Summary.QuantityMismatches
        Pending = $d.Summary.PendingItems
        HardIssues = $d.Summary.HardIssues
        PiArithmetic = $d.Summary.PiLineArithmetic
    }
}

$rootPath = if ($Root) { Resolve-RequiredPath $Root 'Root' } else { $null }
$tablePath = if ($StandardTable) { Resolve-RequiredPath $StandardTable 'StandardTable' } else { $null }
$piPath = if ($PI) { Resolve-RequiredPath $PI 'PI' } else { $null }

$legacyRun = $null
$standardRun = $null
switch ($Mode) {
    'legacy' {
        if (-not $rootPath) { throw 'Legacy 模式至少需要 -Root' }
        $legacyRun = Invoke-LegacyRoute $rootPath
    }
    'standard' {
        if (-not $tablePath) { throw 'Standard 模式需要 -StandardTable' }
        $standardRun = Invoke-StandardRoute $tablePath $piPath
    }
    'compare' {
        if (-not $rootPath) { throw 'Compare 模式需要老路线输入：-Root [-Manifest]' }
        if (-not $tablePath) { throw 'Compare 模式需要标准表输入：-StandardTable' }
        $legacyRun = Invoke-LegacyRoute $rootPath
        $standardRun = Invoke-StandardRoute $tablePath $piPath
    }
}

$info = [pscustomobject]@{
    Mode = $Mode
    GeneratedAt = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
    OutDir = $OutDir
    Legacy = $legacyRun
    Standard = $standardRun
}

if ($Mode -eq 'compare') {
    $legacyStats = Read-LegacyStats $legacyRun.Json
    $standardStats = Read-StandardStats $standardRun.Json
    $info | Add-Member -NotePropertyName LegacyStats -NotePropertyValue $legacyStats
    $info | Add-Member -NotePropertyName StandardStats -NotePropertyValue $standardStats
    $compareJson = Join-Path $OutDir 'comparison.json'
    $info | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $compareJson -Encoding UTF8

    $lines = @(
        '# 老路线 vs 标准表路线',
        '',
        "- 生成时间：$($info.GeneratedAt)",
        "- 老路线 RunId：``$($legacyStats.RunId)``（版本 $($legacyStats.Version)）",
        "- 标准表 RunId：``$($standardStats.RunId)``（版本 $($standardStats.Version)）",
        '',
        '| 指标 | 老路线 | 标准表路线 |',
        '|---|---:|---:|',
        "| 订单/标准行 | $($legacyStats.Orders) | $($standardStats.StandardRows) |",
        "| 产品组 | - | $($standardStats.Groups) |",
        "| PI 商品行 | 见逐单 JSON | $($standardStats.PiLines) |",
        "| 已匹配产品组 | - | $($standardStats.Matched) |",
        "| 数量不一致 | $($legacyStats.QtyMismatch) | $($standardStats.QtyMismatch) |",
        "| 价格/发票算术不一致 | $($legacyStats.PriceMismatch) | $(if ($standardStats.PiArithmetic -eq '不一致') { 1 } else { 0 }) |",
        "| 待确认/待甄别 | $($legacyStats.Pending) | $($standardStats.Pending) |",
        "| 问题总数 | $($legacyStats.Issues) | $($standardStats.HardIssues + $standardStats.Pending) |",
        '',
        '## 老路线问题类型',
        '',
        $(if ($legacyStats.IssueTypes) { "- $($legacyStats.IssueTypes)" } else { '- 无' }),
        '',
        '## 标准表结论',
        '',
        "- 总结论：**$($standardStats.Verdict)**",
        '',
        '## 结果文件',
        '',
        "- 老路线 JSON：``$($legacyRun.Json)``",
        "- 老路线报告：``$($legacyRun.Report)``",
        "- 标准表 JSON：``$($standardRun.Json)``",
        "- 标准表摘要：``$($standardRun.Summary)``",
        '',
        '> 两种路线输入口径不同：老路线核对 PO + 二维表 + PI；标准表路线核对已填写的标准表 D 页 + PI。数量/问题数不能直接视为同一分母。'
    )
    $compareMd = Join-Path $OutDir 'comparison.md'
    [System.IO.File]::WriteAllText($compareMd, (($lines -join [Environment]::NewLine) + [Environment]::NewLine), [System.Text.UTF8Encoding]::new($false))
    Write-Output "Comparison: $compareMd"
} else {
    $info | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath (Join-Path $OutDir 'run_info.json') -Encoding UTF8
}

Write-Output "Mode: $Mode"
Write-Output "Output: $OutDir"
