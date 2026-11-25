# 把 audit.ps1 产出的 results.json 渲染成 4 个工作表的核对报告（不依赖 Excel COM）
# 页面：综合汇报 / 异常清单 / 逐单结论 / 证据明细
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
function Num($v) { if ($null -eq $v -or "$v" -eq '') { return $null }; $v }
function ShortType([string]$t) {
    switch ($t) {
        '品名复核' { '品名对不上' }
        '二维表品名' { '二维表品名被改' }
        '品名' { '品名对不上' }
        '品名未核对' { '缺品名对照表' }
        '数量' { '数量对不上' }
        '价格' { '发票金额对不上' }
        '文件变动' { '文件被改动' }
        '文件缺失' { '缺少单据' }
        '单据重复' { '单据重复' }
        '基准表被改动' { '对照表被改动' }
        default { $t }
    }
}
function ActionFor([string]$type) {
    switch -Wildcard ($type) {
        '文件缺失' { '补缺失单据后重跑' }
        '品名复核' { '确认对照表/PO/发票/二维表哪一处写错，改完重跑' }
        '二维表品名' { '确认二维表同 sheet 品名是否被改，确认后重跑' }
        '品名' { '确认品名写法或补对照表后重跑' }
        '品名未核对' { '补品名对照表或 U8 客户码后重跑' }
        '数量' { '按上面列的格子核对哪个数对，改完整理后重跑' }
        '价格' { '核对发票行金额与总额，改票后重跑' }
        '文件变动' { '确认改动是否预期（内容变了才报）' }
        '基准表被改动' { '对照表被改，本次品名结论不可信，请确认' }
        '单据重复' { '确认用哪一张发票' }
        default { '请人工确认' }
    }
}

$orders = @($d.Orders)
$issues = @($d.Issues)
$pending = @($d.Pending | Where-Object { $_ })
$orderCount = $orders.Count
$okName = @($orders | Where-Object { $_.NameVerdict -eq '已映射' }).Count
$okQty = @($orders | Where-Object { $_.QtyVerdict -eq '一致' }).Count
function PriceOk($o) { return ($o.PriceVerdict -in @('一致', '未核对')) }
$okPrice = @($orders | Where-Object { PriceOk $_ }).Count
$total = [math]::Round([double]$d.Meta.TotalAmount, 2)
$custText = if ($d.Meta.Customers) { $d.Meta.Customers } else { '—' }

$issuesByOrder = @{}
foreach ($x in $issues) {
    if (-not $issuesByOrder.ContainsKey($x.Order)) { $issuesByOrder[$x.Order] = @() }
    $issuesByOrder[$x.Order] += $x
}
$badOrderList = @($issues | ForEach-Object { $_.Order } | Select-Object -Unique)
$pendingOrderList = @($pending | ForEach-Object { $_.Order } | Select-Object -Unique)
$pendingOnlyList = @($pendingOrderList | Where-Object { $badOrderList -notcontains $_ })
$okOrderList = @($orders | Where-Object { $badOrderList -notcontains $_.Order -and $pendingOnlyList -notcontains $_.Order })

# ---------------- 一、综合汇报 ----------------
# 目标：≤26 行。一单一行的「需要你处理」，待确认项合并成一行，导航压成一行。
$sumRows = @()
$sumRows += ,@{ Cells = @('共 ' + $orderCount + ' 单：' + $okOrderList.Count + ' 单通过 / ' + $badOrderList.Count + ' 单需处理 / ' + $pendingOnlyList.Count + ' 单待甄别'); Level = 0 }
$sumRows += ,@{ Cells = @("RunId：$($d.Meta.RunId)　版本 $($d.Meta.ScriptVersion)　生成 $($d.Meta.GeneratedAt)　输入 $($d.Meta.InputCount) 个文件　PI 合计 $total"); Level = 0 }
$sumRows += ,@{ Cells = @("数据来源：$($d.Meta.Root)　｜　对照表：$($d.Meta.MappingFile)"); Level = 0 }
$sumRows += ,@{ Cells = @("文件基准：$($d.Meta.BaselineNote)"); Level = 0 }
if ($d.Meta.OrderPatternNote) { $sumRows += ,@{ Cells = @($d.Meta.OrderPatternNote); Level = 2 } }

$sumRows += ,@{ Cells = @('一、需要你处理（' + $badOrderList.Count + ' 单）'); Level = 3 }
$sumRows += ,@{ Cells = @('订单号', '问题', '一句话结论 / 你要做什么'); Level = 3 }
foreach ($o in $badOrderList) {
    $xs = @($issuesByOrder[$o])
    $types = (@($xs | ForEach-Object { ShortType $_.Type }) | Select-Object -Unique) -join '、'
    $first = $xs[0]
    $one = if ($first.Summary) { $first.Summary } else { ("$($first.Detail)" -split '：')[0] }
    $more = if ($xs.Count -gt 1) { "（另有 $($xs.Count - 1) 项，见异常清单）" } else { '' }
    $sumRows += ,@{ Cells = @($o, $types, "$one$more → $(ActionFor $first.Type)"); Level = 1 }
}

$sumRows += ,@{ Cells = @('二、缺件 / 未核对'); Level = 3 }
$missRows = @()
foreach ($x in $issues) {
    if ($x.Type -ne '文件缺失') { continue }
    $missRows += ,@{ Cells = @($x.Order, $x.Summary, '补齐后重跑'); Level = 2 }
}
foreach ($o in $orders) {
    if ($o.PriceVerdict -eq '未核对' -and $o.NameVerdict -ne '未核对') {
        $missRows += ,@{ Cells = @($o.Order, '本单无 PI（业务确认，不计入缺失）', '价格未核对，数量/品名已照常核对'); Level = 2 }
    }
}
if (-not $missRows.Count) { $missRows += ,@{ Cells = @('（无）', '', ''); Level = 0 } }
$sumRows += $missRows

$sumRows += ,@{ Cells = @('三、请补充材料（不补无法核对）'); Level = 3 }
$needRows = @()
foreach ($o in $orders) {
    if ($o.NameVerdict -eq '未核对') { $needRows += ,@{ Cells = @($o.Order, '缺品名对照表 / U8 客户码', '补对照表或补录 U8 后重跑'); Level = 2 } }
}
if (-not $needRows.Count) { $needRows += ,@{ Cells = @('（无）', '', ''); Level = 0 } }
$sumRows += $needRows

$sumRows += ,@{ Cells = @('四、请人工复核（有证据但需你确认）'); Level = 3 }
$reviewBits = @()
foreach ($o in $orders) {
    if ($o.NameVerdict -in @('近似映射', '不一致')) { $reviewBits += "$($o.Order)（品名$($o.NameVerdict)）" }
}
foreach ($p in $pending) { $reviewBits += "$($p.Order)（待甄别）" }
if ($reviewBits.Count) {
    $sumRows += ,@{ Cells = @('共 ' + @($reviewBits | Select-Object -Unique).Count + ' 单', (@($reviewBits | Select-Object -Unique) -join '、'), '证据见「证据明细」；确认无误回「确认无误」，需改请说明'); Level = 2 }
} else {
    $sumRows += ,@{ Cells = @('（无）', '', ''); Level = 0 }
}

$sumRows += ,@{ Cells = @('五、明细在哪一页'); Level = 3 }
$sumRows += ,@{ Cells = @('异常清单 / 逐单结论 / 证据明细', '每条问题一句话+位置+动作；每单三维度结论；判定依据', '待确认项确认后再对外开票，不要直接改数'); Level = 0 }
# ---------------- 二、异常清单 ----------------
$issueRows = @()
foreach ($x in $issues) {
    $issueRows += ,@{ Cells = @($x.Order, (ShortType $x.Type), $x.Summary, $x.Location, (ActionFor $x.Type)); Bad = $true }
}

# ---------------- 三、逐单结论 ----------------
$verdictRows = @()
foreach ($r in $orders) {
    $priceTxt = if ($r.PriceVerdict -eq '未核对') { '未核对（本单无 PI）' } else { $r.PriceVerdict }
    $note = @($r.NameNote, $r.QtyLead, $r.PriceNote) | Where-Object { $_ } | ForEach-Object { ("$_").Trim('；') }
    $verdictRows += ,@{ Cells = @($r.Order, (Num $r.POQty), (Num $r.MergeQty), (Num $r.PIQty), $r.NameVerdict, $r.QtyVerdict, $priceTxt, ($note -join '；')); Bad = ($r.NameVerdict -ne '已映射' -or $r.QtyVerdict -ne '一致' -or -not (PriceOk $r)) }
}

# ---------------- 四、证据明细 ----------------
$evRows = @()
foreach ($r in $orders) {
    # 品名：四方对照 + 判定 + 证据
    $nameEv = @()
    if ($r.POProduct) { $nameEv += "PO「$($r.POProduct)」" }
    if ($r.CompanyByPo) { $nameEv += "对照表(PO侧)「$($r.CompanyByPo)」" }
    if ($r.PIDesc) { $nameEv += "发票「$($r.PIDesc)」" }
    if ($r.CompanyByPi) { $nameEv += "对照表(PI侧)「$($r.CompanyByPi)」" }
    if ($r.MergeNames) { $nameEv += "二维表「$($r.MergeNames)」" }
    $nameLine = "判定 $($r.NameVerdict)" + $(if ($r.NameLoc) { "；位置 $($r.NameLoc)" } else { '' }) + $(if ($nameEv.Count) { '；' + ($nameEv -join '；') } else { '' }) + $(if ($r.NameEvidence) { "；证据 $($r.NameEvidence)" } else { '' })
    $evRows += ,@{ Cells = @($r.Order, '品名', $nameLine); Bad = ($r.NameVerdict -ne '已映射') }

    # 数量：结论 + 逐格证据（完整清单都在这里）
    $qtyLine = "判定 $($r.QtyVerdict)；来源 PO $(Num $r.POQty) / 二维表 $(Num $r.MergeQty) / PI $(Num $r.PIQty)" + $(if ($r.AuxSheets) { "；去重：$($r.AuxSheets)" } else { '' }) + $(if ($r.QtyEvidence) { "；证据：$($r.QtyEvidence)" } else { '' }) + $(if ($r.QtyNote) { "；说明：$($r.QtyNote)" } else { '' })
    $evRows += ,@{ Cells = @($r.Order, '数量', $qtyLine); Bad = ($r.QtyVerdict -ne '一致') }

    # 价格：行金额复算
    $priceLine = if ($r.PriceVerdict -eq '未核对') { '本单无 PI，价格未核对' } else {
        "判定 $($r.PriceVerdict)；行核对 $($r.LineCheck)；总额核对 $($r.TotalCheck)；各行金额合计 $(Num $r.PILineTotal) / 发票总额 $(Num $r.PIInvoiceTotal)；明细 $($r.PILines)" + $(if ($r.PriceNote) { "；说明：$($r.PriceNote)" } else { '' })
    }
    $evRows += ,@{ Cells = @($r.Order, '价格', $priceLine); Bad = (-not (PriceOk $r)) }
}
foreach ($f in @($d.Files)) {
    $evRows += ,@{ Cells = @($f.Order, '文件', "$($f.Type)：$($f.File)（$($f.SizeKB) KB）"); Bad = $false }
}
foreach ($nf in @($d.Meta.NewFileList)) {
    if ($nf) { $evRows += ,@{ Cells = @('（全局）', '文件', "新增（未在基准内，不计异常）：$nf"); Bad = $false } }
}

# ---------------- 写 XLSX ----------------
$sheets = @(
    @{ Name = '综合汇报'; Rows = $sumRows; Widths = @(26, 44, 84); ColStyles = @(2, 2, 5); NoHeader = $true; Title = $(if ($d.Meta.ReportTitle) { $d.Meta.ReportTitle } else { '订单三方核对报告' }) + ' · 综合汇报' },
    @{ Name = '异常清单'; Rows = $issueRows
        Headers = @('订单号', '问题', '一句话结论', '具体位置', '你要做什么')
        Widths = @(20, 16, 60, 62, 46); ColStyles = @(2, 2, 5, 5, 5); RowHeight = 52 },
    @{ Name = '逐单结论'; Rows = $verdictRows
        Headers = @('订单号', 'PO数量', '二维表合计', 'PI数量', '品名', '数量', '价格', '说明')
        Widths = @(20, 10, 13, 10, 13, 13, 20, 80); ColStyles = @(2, 6, 6, 6, 2, 2, 2, 5); RowHeight = 46 },
    @{ Name = '证据明细'; Rows = $evRows
        Headers = @('订单号', '类别', '内容（结论 + 位置 + 证据）')
        Widths = @(20, 10, 150); ColStyles = @(2, 2, 5); RowHeight = 60 }
)

$tmp = Join-Path ([System.IO.Path]::GetTempPath()) ('hko_rpt_' + [guid]::NewGuid().ToString('N'))
foreach ($p in @('_rels', 'xl', 'xl\_rels', 'xl\worksheets')) { New-Item -ItemType Directory -Force -Path (Join-Path $tmp $p) | Out-Null }
function Write-Xml([string]$path, [string]$text) { [System.IO.File]::WriteAllText($path, $text, $enc) }

for ($si = 0; $si -lt $sheets.Count; $si++) {
    $sh = $sheets[$si]
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    [void]$sb.Append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
    $freeze = if ($sh.NoHeader) { '' } else { '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>' }
    [void]$sb.Append("<sheetViews><sheetView workbookViewId=""0"">$freeze</sheetView></sheetViews>")
    [void]$sb.Append('<sheetFormatPr defaultRowHeight="18"/><cols>')
    for ($c = 0; $c -lt $sh.Widths.Count; $c++) {
        [void]$sb.Append("<col min=""$($c+1)"" max=""$($c+1)"" width=""$($sh.Widths[$c])"" customWidth=""1""/>")
    }
    [void]$sb.Append('</cols><sheetData>')
    $rowNum = 0
    if ($sh.Title) {
        [void]$sb.Append('<row r="1" ht="34" customHeight="1"><c r="A1" s="8" t="inlineStr"><is><t>' + (Esc $sh.Title) + '</t></is></c></row>')
        $rowNum = 1
    }
    if ($sh.Headers) {
        $rowNum++
        [void]$sb.Append("<row r=""$rowNum"" ht=""34"" customHeight=""1"">")
        for ($c = 0; $c -lt $sh.Headers.Count; $c++) {
            $ref = (ColLetter ($c + 1)) + $rowNum
            [void]$sb.Append("<c r=""$ref"" s=""1"" t=""inlineStr""><is><t>" + (Esc $sh.Headers[$c]) + '</t></is></c>')
        }
        [void]$sb.Append('</row>')
    }
    $startData = $rowNum + 1
    for ($r = 0; $r -lt $sh.Rows.Count; $r++) {
        $row = $sh.Rows[$r]; $rn = $startData + $r; $vals = $row.Cells
        $styleBase = @(); foreach ($s in $sh.ColStyles) { $styleBase += $s }
        # Level：1=需处理(红) 2=待复核/缺件(黄) 3=节标题(绿)
        if ($row.Level -eq 1) { $styleBase = @(9, 9, 10) }
        elseif ($row.Level -eq 2) { $styleBase = @(14, 14, 14) }
        elseif ($row.Level -eq 3) { $styleBase = @(13, 13, 13) }
        elseif ($row.Bad) { for ($c = 0; $c -lt $styleBase.Count; $c++) { $styleBase[$c] = if ($styleBase[$c] -eq 5) { 10 } else { 9 } } }
        $htAttr = if ($sh.RowHeight) { " ht=""$($sh.RowHeight)"" customHeight=""1""" } else { '' }
        [void]$sb.Append("<row r=""$rn""$htAttr>")
        for ($c = 0; $c -lt $vals.Count; $c++) {
            $v = $vals[$c]; $st = if ($c -lt $styleBase.Count) { $styleBase[$c] } else { 2 }; $ref = (ColLetter ($c + 1)) + $rn
            if ($null -eq $v -or "$v" -eq '') { [void]$sb.Append("<c r=""$ref"" s=""$st""/>"); continue }
            if ($v -is [int] -or $v -is [long] -or $v -is [double] -or $v -is [decimal]) {
                [void]$sb.Append("<c r=""$ref"" s=""$st""><v>$v</v></c>")
            } else {
                [void]$sb.Append("<c r=""$ref"" s=""$st"" t=""inlineStr""><is><t xml:space=""preserve"">" + (Esc ([string]$v)) + '</t></is></c>')
            }
        }
        [void]$sb.Append('</row>')
    }
    $lastDataRow = $startData + $sh.Rows.Count - 1
    [void]$sb.Append('</sheetData>')
    if ($sh.Headers -and $sh.Rows.Count -gt 0) {
        $lastCol = ColLetter $sh.Headers.Count
        [void]$sb.Append("<autoFilter ref=""A1:$($lastCol)$($startData + $sh.Rows.Count - 1)""/>")
    }
    if ($sh.Title) { [void]$sb.Append('<mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>') }
    [void]$sb.Append('</worksheet>')
    Write-Xml (Join-Path $tmp "xl\worksheets\sheet$($si+1).xml") $sb.ToString()
}

$ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
for ($si = 1; $si -le $sheets.Count; $si++) { $ct += "<Override PartName=""/xl/worksheets/sheet$si.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>" }
$ct += '</Types>'
Write-Xml (Join-Path $tmp '[Content_Types].xml') $ct
Write-Xml (Join-Path $tmp '_rels\.rels') '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'

$wb = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
for ($si = 0; $si -lt $sheets.Count; $si++) { $wb += "<sheet name=""$(Esc $sheets[$si].Name)"" sheetId=""$($si+1)"" r:id=""rId$($si+1)""/>" }
$wb += '</sheets></workbook>'
Write-Xml (Join-Path $tmp 'xl\workbook.xml') $wb

$rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
for ($si = 1; $si -le $sheets.Count; $si++) { $rels += "<Relationship Id=""rId$si"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet$si.xml""/>" }
$rels += "<Relationship Id=""rId$($sheets.Count+1)"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"" Target=""styles.xml""/></Relationships>"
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
<xf numFmtId="0" fontId="0" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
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
Write-Output "Sheets=$($sheets.Count) Orders=$orderCount Issues=$($issues.Count) Files=$(@($d.Files).Count) Total=$total"
