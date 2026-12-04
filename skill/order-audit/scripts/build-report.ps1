# 把 audit.ps1 产出的 r.json 渲染成 1 页核对报告（不依赖 Excel COM）
# 页面：核对报告。开头运行情况（跑了多少单/有问题多少单/信息需复核多少单），下面问题清单。
# 问题按业务员核对流程：先直径归类 → 再看光度正负 → 再二维表填位 → 数量金额。
param(
    [Parameter(Mandatory = $true)][string]$Data,
    [Parameter(Mandatory = $true)][string]$Out
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem

if (-not (Test-Path $Data)) { throw "results.json not found: $Data" }
$d = Get-Content $Data -Raw -Encoding UTF8 | ConvertFrom-Json
$enc = New-Object System.Text.UTF8Encoding($false)

function Esc([string]$s) {
    if ($null -eq $s) { return '' }
    $s -replace '&','&amp;' -replace '<','&lt;' -replace '>','&gt;' -replace '"','&quot;'
}
function ColLetter([int]$n) {
    $s = ''
    while ($n -gt 0) { $m = ($n - 1) % 26; $s = [char](65 + $m) + $s; $n = [int](($n - $m - 1) / 26) }
    $s
}
function F2($v) { if ($null -eq $v -or "$v" -eq '') { return '—' }; return ([math]::Round([double]$v, 2)).ToString('0.00') }

# ---- 把 issue 归到业务员核对流程的某一环节 ----
function FlowOf($x) {
    $t = "$($x.Type)"; $det = "$($x.Detail)"; $sum = "$($x.Summary)"
    if ($t -eq '光度镜像区放反' -or $t -eq '光度列符号异常' -or $t -eq '小计与明细光度错位') { return '② 光度正负' }
    if ($t -eq '二维表品名' -or $t -eq '品名复核' -or $t -eq '品名') {
        if ($det -match '直径' -or $sum -match '直径') { return '① 直径归类' }
        return '⑥ 品名'
    }
    if ($t -eq '数量') {
        if ($det -match '小计与明细不等|双光矩阵|小计') { return '③ 二维表填位' }
        return '④ 数量金额'
    }
    if ($t -eq '价格') { return '④ 数量金额' }
    if ($t -eq '文件缺失' -or $t -eq '品名未核对') { return '⑤ 需补充再跑' }
    return '⑦ 其他'
}

# ---- 从 issue 原文抽出「应为 / 实际」两个数 ----
function Pick($text, $label) {
    if ($text -match ($label + '「([^」]*)」')) { return $Matches[1] }
    return ''
}

# 业务口径五列：订单编号 / 检测环节 / 问题描述（说人话）/ 原单表述 / 二维表表述（或应表述为）
function Describe($x) {
    $det = "$($x.Detail)"; $sum = "$($x.Summary)"; $t = "$($x.Type)"
    $poName  = Pick $det 'PO 原件'
    $mapName = Pick $det '对照表映射'
    $invName = Pick $det '发票'
    $twoName = Pick $det '二维表'
    $human = ''; $orig = ''; $two = ''

    if ($t -eq '二维表品名') {
        $field = ''; $was = ''; $now = ''
        if ($det -match '(直径|膜层|折射率)「([^」]*)」→「([^」]*)」') {
            $field = $Matches[1]; $was = $Matches[2]; $now = $Matches[3]
        }
        if ($field) { $human = "二维表把品名的${field}写成了「$now」，原来应是「$was」，两边对不上" }
        else { $human = '二维表品名和原始品名对不上' }
        $orig = if ($mapName) { $mapName } elseif ($poName) { $poName } else { '—' }
        if ($twoName) {
            $two = if ($field -and $mapName) { "现写「${twoName}」，应表述为「${mapName}」" } else { $twoName }
        } elseif ($mapName) { $two = "应表述为「$mapName」" } else { $two = '—' }
    }
    elseif ($t -eq '品名复核' -or $t -eq '品名') {
        if ($t -eq '品名') { $human = '发票品名跟对照表只是近似，需人工确认是不是同一个产品' }
        else { $human = $sum }
        $orig = if ($poName) { $poName } elseif ($mapName) { $mapName } elseif ($invName) { $invName } else { '—' }
        $two = if ($twoName) { $twoName } elseif ($mapName) { "应表述为「$mapName」" } else { '—' }
    }
    elseif ($t -eq '数量') {
        if ($det -match '小计\s*([\d.]+)、明细合计\s*([\d.]+)') {
            $a = [double]$Matches[1]; $b = [double]$Matches[2]
            $human = "小计写 $a，明细加起来是 $b，对不上（差 $([math]::Abs($b-$a))）"
            $orig = "小计 $a"; $two = "明细合计 $b（应表述为 $b）"
        } elseif ($det -match '数量标签\s*([\d.]+)\s*/\s*明细合计\s*([\d.]+)') {
            $human = "数量标签写 $($Matches[1])，明细合计只有 $($Matches[2])，对不上"
            $orig = "数量标签 $($Matches[1])"; $two = "明细合计 $($Matches[2])（应表述为 $($Matches[2])）"
        } elseif ($det -match 'PO\s*([\d.]+)、二维表\s*([\d.]+)') {
            $human = "原始 PO 是 $($Matches[1])，二维表写 $($Matches[2])，数量对不上"
            $orig = "PO $($Matches[1])"; $two = "二维表 $($Matches[2])（应表述为 $($Matches[1])）"
        } elseif ($det -match '发票总额\s*([\d.]+)\s*≠\s*行合计\s*([\d.]+)') {
            $human = "发票总额 $($Matches[1]) 跟按行算出来的 $($Matches[2]) 对不上"
            $orig = "票面 $($Matches[1])"; $two = "行合计 $($Matches[2])（应表述为 $($Matches[2])）"
        } else { $human = $sum; $orig = '—'; $two = '—' }
    }
    elseif ($t -eq '价格') {
        if ($det -match '发票总额\s*([\d.]+)\s*≠\s*行合计\s*([\d.]+)') {
            $human = "发票金额 $($Matches[1]) 跟按单价数量算出来的 $($Matches[2]) 对不上"
            $orig = "票面 $($Matches[1])"; $two = "按行重算 $($Matches[2])（应表述为 $($Matches[2])）"
        } else { $human = $sum; $orig = '—'; $two = '—' }
    }
    elseif ($t -in @('光度镜像区放反', '光度列符号异常', '小计与明细光度错位')) {
        $human = $sum
        $orig = if ($mapName) { $mapName } elseif ($poName) { $poName } else { '—' }
        $two = if ($twoName) { $twoName } else { '—' }
    }
    else { $human = $sum; $orig = '—'; $two = '—' }
    return @{ Human = $human; Orig = $orig; Two = $two }
}

function ShortLoc_LEGACY_UNUSED($x) {
    $det = "$($x.Detail)"; $sum = "$($x.Summary)"; $t = "$($x.Type)"
    # 光度镜像放反：已明确给出应填位置
    if ($t -eq '光度镜像区放反') {
        if ($det -match '有\s*([\d.]+)\s*片（([^）]+)），应填\s*(\S+)') {
            return @("按 PO 光度符号应填 $($Matches[3])", "实填 $($Matches[2])（$($Matches[1]) 片）")
        }
        return @('按 PO 光度符号填到正确一侧', $det)
    }
    # 小计与明细不等：明细合计是业务员实际填的数，应以此为准
    if ($det -match '小计\s*([\d.]+)、明细合计\s*([\d.]+)') {
        return @("小计应为 $($Matches[2])（明细合计）", "实为 $($Matches[1])（差 $([math]::Abs([double]$Matches[2]-[double]$Matches[1]))）")
    }
    # 数量标签 vs 明细合计
    if ($det -match '数量标签\s*([\d.]+)\s*/\s*明细合计\s*([\d.]+)') {
        return @("合计应为 $($Matches[2])（明细合计）", "实为 $($Matches[1])（数量标签）")
    }
    # 来源 PO vs 二维表合计
    if ($det -match '来源PO\s*([\d.]+)、二维表\s*([\d.]+)') {
        return @("应为 $($Matches[1])（PO）", "实为 $($Matches[2])（二维表）")
    }
    # PI 金额：行合计是应付，票面总额是实开
    if ($det -match '发票总额\s*([\d.]+)\s*≠\s*行合计\s*([\d.]+)') {
        return @("应为 $(F2 $Matches[2])（行合计）", "实为 $(F2 $Matches[1])（票面总额）")
    }
    if ($det -match '票面\s*([\d.]+)') { return @("应为 $(F2 $Matches[1])（按行重算）", $det) }
    # 直径/品名差异
    if ($det -match '直径「([^」]+)」→「([^」]+)」') { return @("直径应为 $($Matches[1])", "实为 $($Matches[2])") }
    if ($det -match '折射率「([^」]+)」→「([^」]+)」') { return @("折射率应为 $($Matches[1])", "实为 $($Matches[2])") }
    if ($det -match '膜层「([^」]+)」→「([^」]+)」') { return @("膜层应为 $($Matches[1])", "实为 $($Matches[2])") }
    # 品名四方不一致
    if ($det -match '对照表映射「([^」]*)」') {
        $should = $Matches[1]; $actual = ''; $src = ''
        if ($det -match '二维表「([^」]*)」') { $actual = $Matches[1]; $src = '二维表' }
        elseif ($det -match '发票「([^」]*)」') { $actual = $Matches[1]; $src = '发票' }
        elseif ($det -match 'PO 原件「([^」]*)」') { $actual = $Matches[1]; $src = 'PO' }
        if ($actual) { return @("应为「$should」（对照表）", "实为「$actual」（$src）") }
    }
    # 品名近似
    if ($det -match '「([^」]+)」（[^）]*Invoice[^）]*）≈ 对照表.*第\s*(\d+)\s*行「([^」]+)」') {
        return @("应为「$($Matches[3])」（对照表第 $($Matches[2]) 行）", "实为「$($Matches[1])」（发票）")
    }
    return @('—', $sum)
}

# ---- 位置：哪个表 / 哪个 sheet / 单元格，去掉冗余订单号与冗长文件名 ----
function ShortLoc($x) {
    $loc = "$($x.Location)"
    if (-not $loc -or $loc -eq '—' -or $loc.Trim() -eq '/') {
        if ($x.File) { return "$($x.File) / $($x.Sheet) / $($x.Row)" }
        return '—'
    }
    $parts = @($loc -split '；')
    $out = @()
    foreach ($p in $parts) {
        $p = $p.Trim()
        if (-not $p) { continue }
        # 先把整块文件名（含订单号）缩写，再清残留订单号——顺序反了会把 PI-MXZ-... 削成 PI-
        $p = $p -replace '对照表《客户信息汇总（中英文对照）\.xlsx》', '对照表'
        $p = $p -replace 'PI-MXZ-[A-Z]{1,4}-\d{6,7}\.xlsx', 'PI发票'
        $p = $p -replace 'MXZ-[A-Z]{1,4}-\d{6,7}\s*FOR\s+[^/；]*?-CONANT(?:\s+(?:minus|plus))?\.xls', 'PO'
        $p = $p -replace '合并二维表（780）\.xls', '合并二维表'
        $p = $p -replace 'MXZ-[A-Z]{1,4}-\d{6,7}\s*', ''
        $p = $p -replace '工作表「', 'sheet「'
        $p = $p -replace '\s*→\s*', ' / '
        $p = $p -replace '\s*/\s*', ' / '
        $segs = @($p -split ' / ')
        # 去掉相邻重复段（如 PO / PO / E5），再截断过长 sheet 名
        $clean = @()
        foreach ($s in $segs) {
            $s = $s.Trim()
            if (-not $s) { continue }
            if ($clean.Count -and $clean[$clean.Count - 1] -eq $s) { continue }
            $clean += $s
        }
        for ($i = 0; $i -lt $clean.Count; $i++) {
            if ($clean[$i].Length -gt 26) { $clean[$i] = $clean[$i].Substring(0, 24) + '…' }
        }
        $out += ($clean -join ' / ')
    }
    return ($out -join "`n")
}

# ---- 显示宽度与行高（中文按 2 宽估算） ----
function DispW([string]$s) {
    $w = 0
    foreach ($ch in $s.ToCharArray()) { if ([int][char]$ch -gt 255) { $w += 2 } else { $w += 1 } }
    return $w
}
# 不再估算行高：Excel/WPS 打开时按 wrapText 自动撑开（不写 ht/customHeight 即可）。
# 旧版写死 ht 会把行高锁住，内容再多也不换行——这正是「高度没自适应」的根因。

$orders = @($d.Orders)
$issues = @($d.Issues)
$pending = @($d.Pending | Where-Object { $_ })
$orderCount = $orders.Count

# ---- 订单分桶（互斥）：有问题 > 需人工复核（含需补充） > 通过 ----
$issuesByOrder = @{}
foreach ($x in $issues) {
    if (-not $issuesByOrder.ContainsKey($x.Order)) { $issuesByOrder[$x.Order] = @() }
    $issuesByOrder[$x.Order] += $x
}
$hardTypes = @('数量', '价格', '光度镜像区放反', '光度列符号异常', '小计与明细光度错位', '二维表品名')
$problemOrders = @(); $supplyOrders = @(); $reviewOrders = @()
foreach ($o in $orders) {
    $xs = @($issuesByOrder[$o.Order])
    if (@($xs | Where-Object { $hardTypes -contains $_.Type }).Count) { $problemOrders += $o.Order; continue }
    $whySupply = @()
    if (@($xs | Where-Object { $_.Type -eq '文件缺失' }).Count) { $whySupply += '缺单据' }
    if (@($xs | Where-Object { $_.Type -eq '品名未核对' }).Count) { $whySupply += '缺品名对照表' }
    if ($o.PriceVerdict -eq '无法核价' -or ($o.PriceVerdict -eq '未核对' -and -not @($xs | Where-Object { $_.Type -eq '文件缺失' }).Count)) { $whySupply += '缺 PI / 票面缺 Total' }
    if ($whySupply.Count) { $supplyOrders += $o.Order; continue }
    $bits = @()
    if ($o.NameVerdict -in @('近似映射', '不一致')) { $bits += "品名$($o.NameVerdict)" }
    if (@($pending | Where-Object { $_.Order -eq $o.Order }).Count) { $bits += '待甄别' }
    if (@($xs | Where-Object { $_.Type -in @('品名复核', '品名') }).Count) { $bits += '品名待确认' }
    if ($bits.Count) { $reviewOrders += $o.Order }
}
$problemCount = @($problemOrders).Count
$supplyCount = @($supplyOrders).Count
$reviewCount = @($reviewOrders).Count + $supplyCount
$reviewLabel = if ($supplyCount) { "需人工复核 $reviewCount 单（其中需补充再跑 $supplyCount 单）" } else { "需人工复核 $reviewCount 单" }

# ---- 环节与错误类型说明：与 Python 中间表共用 references/error-types.json ----
$legendFile = Join-Path $PSScriptRoot '..\references\error-types.json'
$legendRows = @()
if (Test-Path -LiteralPath $legendFile) {
    $legendRows = @(Get-Content -LiteralPath $legendFile -Raw -Encoding UTF8 | ConvertFrom-Json)
}

# ================= 单页内容 =================
# 上半部分只有两行信息（各占一行高），表头移到下方问题清单开头并冻结
$headRows = @()
$headRows += ,@{ Cells = @("运行情况：共 $orderCount 单　|　有问题 $problemCount 单　|　$reviewLabel"); Style = 13; FixedH = 22 }
$headRows += ,@{ Cells = @('说明：需人工复核＝模糊映射/规则不一定对错/缺单据，需人工决断；确定错误计入「有问题」。'); Style = 5; FixedH = 20 }

$dataRows = @()
$flowList = @('① 直径归类','② 光度正负','③ 二维表填位','④ 数量金额','⑤ 需补充再跑','⑥ 品名','⑦ 其他')
foreach ($o in $orders) {
    $xs = @($issuesByOrder[$o.Order])
    if (-not $xs.Count) { continue }
    $xs = @($xs | Sort-Object @{ Expression = { $f = FlowOf $_; $idx = [array]::IndexOf($flowList, $f); if ($idx -lt 0) { 99 } else { $idx } } })
    foreach ($x in $xs) {
        $d = Describe $x
        $dataRows += ,@{ Cells = @($o.Order, (FlowOf $x), "$($d.Human)", "$($d.Orig)", "$($d.Two)", (ShortLoc $x)) }
    }
}
if (-not $dataRows.Count) {
    $dataRows += ,@{ Cells = @('（全部通过，无问题）', '', '', '', '', '') }
}

$sheet = @{ Name = '核对报告'; HeadRows = $headRows; Rows = $dataRows
    Headers = @('订单号', '问题环节', '问题', '原单显示', '应显示', '问题文件名')
    Widths = @(22, 18, 40, 42, 42, 30); ColStyles = @(5, 5, 5, 5, 5, 5) }
$legendSheet = @{ Name = '环节与错误类型说明'; Headers = @('类别', '名称', '含义 / 涉及问题'); Rows = $legendRows }

# ---------------- 写 XLSX ----------------
$tmp = Join-Path ([System.IO.Path]::GetTempPath()) ('hko_rpt_' + [guid]::NewGuid().ToString('N'))
foreach ($p in @('_rels', 'xl', 'xl\_rels', 'xl\worksheets')) { New-Item -ItemType Directory -Force -Path (Join-Path $tmp $p) | Out-Null }
function Write-Xml([string]$path, [string]$text) { [System.IO.File]::WriteAllText($path, $text, $enc) }

$sh = $sheet
$widths = $sh.Widths
$lastCol = ColLetter $widths.Count
$sb = New-Object System.Text.StringBuilder
[void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
[void]$sb.Append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
# 表头行号：R1 标题 + 上半信息行 + 表头行
$titleRow = 1
$headerRow = $titleRow + $sh.HeadRows.Count + 1
$startDataRow = $headerRow + 1
# 冻结在表头处：滚动时上半信息滚走，表头留在顶部
[void]$sb.Append("<sheetViews><sheetView workbookViewId=""0""><pane ySplit=""$headerRow"" topLeftCell=""A$startDataRow"" activePane=""bottomLeft"" state=""frozen""/></sheetView></sheetViews>")
[void]$sb.Append('<sheetFormatPr defaultRowHeight="18"/><cols>')
for ($c = 0; $c -lt $widths.Count; $c++) {
    [void]$sb.Append("<col min=""$($c+1)"" max=""$($c+1)"" width=""$($widths[$c])"" customWidth=""1""/>")
}
[void]$sb.Append('</cols><sheetData>')

$merges = @()
$rowNum = 0
# R1 标题
$title = $(if ($d.Meta.ReportTitle) { $d.Meta.ReportTitle } else { '订单三方核对报告' })
$rowNum++
[void]$sb.Append("<row r=""1"" ht=""30"" customHeight=""1""><c r=""A1"" s=""8"" t=""inlineStr""><is><t>" + (Esc $title) + '</t></is></c></row>')
$merges += 'A1:' + $lastCol + '1'

# 上半部分信息行：固定单行高，字体统一黑色（样式 2），合并整行
foreach ($hr in $sh.HeadRows) {
    $rowNum++
    $h = if ($hr.FixedH) { $hr.FixedH } else { 20 }
    [void]$sb.Append("<row r=""$rowNum"" ht=""$h"" customHeight=""1"">")
    $v = $hr.Cells[0]
    $ref = 'A' + $rowNum
    # 信息行统一黑色（样式 5：黑字、自动换行、顶端对齐）
    [void]$sb.Append("<c r=""$ref"" s=""5"" t=""inlineStr""><is><t xml:space=""preserve"">" + (Esc ([string]$v)) + '</t></is></c>')
    $merges += ('A' + $rowNum + ':' + $lastCol + $rowNum)
    [void]$sb.Append('</row>')
}

# 表头行（紧贴问题清单上方）
$rowNum++
[void]$sb.Append("<row r=""$rowNum"" ht=""30"" customHeight=""1"">")
for ($c = 0; $c -lt $sh.Headers.Count; $c++) {
    $ref = (ColLetter ($c + 1)) + $rowNum
    [void]$sb.Append("<c r=""$ref"" s=""1"" t=""inlineStr""><is><t>" + (Esc $sh.Headers[$c]) + '</t></is></c>')
}
[void]$sb.Append('</row>')

# 问题清单数据行：行高按内容自适应
foreach ($r in $sh.Rows) {
    $rowNum++
    $cells = $r.Cells
    # 不写 ht/customHeight —— 行高交给 Excel/WPS 按 wrapText 内容自动撑开
    [void]$sb.Append("<row r=""$rowNum"">")
    for ($c = 0; $c -lt $cells.Count; $c++) {
        $v = $cells[$c]; $cs = 5  # 所有数据统一黑色（样式 5）
        $ref = (ColLetter ($c + 1)) + $rowNum
        if ($null -eq $v -or "$v" -eq '') { [void]$sb.Append("<c r=""$ref"" s=""$cs""/>"); continue }
        [void]$sb.Append("<c r=""$ref"" s=""$cs"" t=""inlineStr""><is><t xml:space=""preserve"">" + (Esc ([string]$v)) + '</t></is></c>')
    }
    [void]$sb.Append('</row>')
}
$lastDataRow = $rowNum
[void]$sb.Append('</sheetData>')
if ($lastDataRow -gt $headerRow) {
    [void]$sb.Append("<autoFilter ref=""A$headerRow`:$lastCol$lastDataRow""/>")
}
if ($merges.Count) {
    [void]$sb.Append("<mergeCells count=""$($merges.Count)"">")
    foreach ($m in $merges) { [void]$sb.Append("<mergeCell ref=""$m""/>") }
    [void]$sb.Append('</mergeCells>')
}
[void]$sb.Append('</worksheet>')
Write-Xml (Join-Path $tmp 'xl\worksheets\sheet1.xml') $sb.ToString()

# ---- sheet2: 环节与错误类型说明（与 Python 中间表同源） ----
$sb2 = New-Object System.Text.StringBuilder
[void]$sb2.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
[void]$sb2.Append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>')
[void]$sb2.Append('<col min="1" max="1" width="12" customWidth="1"/><col min="2" max="2" width="20" customWidth="1"/><col min="3" max="3" width="90" customWidth="1"/></cols><sheetData>')
$lr = 0
$lr++
[void]$sb2.Append("<row r=""$lr"" ht=""24"" customHeight=""1"">")
for ($c = 0; $c -lt $legendSheet.Headers.Count; $c++) {
    [void]$sb2.Append("<c r=""$((ColLetter ($c+1))+$lr)"" s=""1"" t=""inlineStr""><is><t>" + (Esc $legendSheet.Headers[$c]) + '</t></is></c>')
}
[void]$sb2.Append('</row>')
foreach ($row in $legendSheet.Rows) {
    $lr++
    [void]$sb2.Append("<row r=""$lr"">")
    $cells = @($row[0], $row[1], $row[2])
    for ($c = 0; $c -lt $cells.Count; $c++) {
        $v = $cells[$c]
        if ($null -eq $v -or "$v" -eq '') { [void]$sb2.Append("<c r=""$((ColLetter ($c+1))+$lr)"" s=""5""/>"); continue }
        [void]$sb2.Append("<c r=""$((ColLetter ($c+1))+$lr)"" s=""5"" t=""inlineStr""><is><t xml:space=""preserve"">" + (Esc ([string]$v)) + '</t></is></c>')
    }
    [void]$sb2.Append('</row>')
}
[void]$sb2.Append('</sheetData></worksheet>')
Write-Xml (Join-Path $tmp 'xl\\worksheets\\sheet2.xml') $sb2.ToString()

$ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
$ct += '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
$ct += '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'
Write-Xml (Join-Path $tmp '[Content_Types].xml') $ct
Write-Xml (Join-Path $tmp '_rels\.rels') '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'

$wb = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
$wb += "<sheet name=""$(Esc $sheet.Name)"" sheetId=""1"" r:id=""rId1""/>"
$wb += "<sheet name=""$(Esc $legendSheet.Name)"" sheetId=""2"" r:id=""rId3""/></sheets></workbook>"
Write-Xml (Join-Path $tmp 'xl\workbook.xml') $wb

$rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
$rels += '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
$rels += '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
$rels += '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>'
Write-Xml (Join-Path $tmp 'xl\_rels\workbook.xml.rels') $rels

$styles = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="2"><numFmt numFmtId="164" formatCode="0.00"/><numFmt numFmtId="165" formatCode="#,##0.00"/></numFmts>
<fonts count="5"><font><sz val="10"/><name val="微软雅黑"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="微软雅黑"/></font><font><b/><sz val="16"/><color rgb="FFFFFFFF"/><name val="微软雅黑"/></font><font><b/><sz val="10"/><name val="微软雅黑"/></font><font><b/><sz val="10"/><color rgb="FFC00000"/><name val="微软雅黑"/></font></fonts>
<fills count="8"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F4E79"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFDE9E9"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFDDEBF7"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE2EFDA"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color rgb="FFBFBFBF"/></left><right style="thin"><color rgb="FFBFBFBF"/></right><top style="thin"><color rgb="FFBFBFBF"/></top><bottom style="thin"><color rgb="FFBFBFBF"/></bottom><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="17">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
<xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="1" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="0" fontId="3" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="2" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
<xf numFmtId="0" fontId="4" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top"/></xf>
<xf numFmtId="0" fontId="4" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="3" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="165" fontId="3" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
<xf numFmtId="0" fontId="3" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="6" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="7" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="3" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
</cellXfs>
</styleSheet>
'@
Write-Xml (Join-Path $tmp 'xl\styles.xml') $styles

$outDir = Split-Path $Out -Parent
if ($outDir -and -not (Test-Path $outDir)) { New-Item -ItemType Directory -Force -Path $outDir | Out-Null }
if (Test-Path $Out) { Remove-Item $Out -Force }
[System.IO.Compression.ZipFile]::CreateFromDirectory($tmp, $Out)
Remove-Item $tmp -Recurse -Force

Write-Output "Saved: $Out"
