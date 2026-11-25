# 把 audit.ps1 产出的 results.json 渲染成 7 个工作表的核对报告（不依赖 Excel COM）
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
        '数量' { '数量对不上' }
        '价格' { '发票金额对不上' }
        '文件变动' { '文件被改动' }
        '文件缺失' { '缺少单据' }
        '单据重复' { '单据重复' }
        '基准表被改动' { '对照表被改动' }
        default { $t }
    }
}

# ---------------- 组行 ----------------
$piRows = @(); $mapRows = @(); $flagRows = @()
$i = 0
foreach ($r in $d.Orders) {
    $i++
    $bad = ($r.NameVerdict -ne '已映射') -or ($r.QtyVerdict -ne '一致') -or ($r.PriceVerdict -ne '一致')
    $note = @($r.NameNote, $r.QtyNote, $r.PriceNote) | Where-Object { $_ } | ForEach-Object { $_.Trim('；') }
    # PI 明细展示为 数量×单价，便于人工复算
    $lineText = (@("$($r.PILines)" -split '\s*;\s*') | Where-Object { $_ } | ForEach-Object {
        $p = $_ -split '\|'
        if ($p.Count -ge 3) { "$($p[1])×" + ([double]$p[2]).ToString('0.00') } else { $_ }
    }) -join ' ; '
    $piRows += ,@{
        Cells = @($i, $r.Order, $r.OrderDate, $r.Delivery, $r.POProduct, $r.PIDesc, $r.CompanyByPi, $r.MergeNames,
            (Num $r.POQty), (Num $r.MergeQty), (Num $r.PIQty), $lineText,
            (Num $r.PILineTotal), (Num $r.PIInvoiceTotal), $r.LineCheck, $r.TotalCheck,
            $r.NameVerdict, $r.QtyVerdict, ($note -join '；'))
        Bad = $bad
    }
    $mapRows += ,@{
        Cells = @($i, $r.Order, $r.POProduct, $r.PIDesc, $r.CompanyByPo, $r.CompanyByPi, $r.MergeNames,
            $r.NameVerdict, $r.NameStatus, $r.NameLoc, $r.NameNote)
        Bad = ($r.NameVerdict -ne '已映射')
    }
}

$issueRows = @(); $k = 0
foreach ($x in $d.Issues) {
    $k++
    $issueRows += ,@{ Cells = @($x.Order, (ShortType $x.Type), $x.Location, $x.Detail, ($x.Suggest -replace '^待人工确认：','')); Bad = $true }
}

$pendingRows = @()
foreach ($p in @($d.Pending)) {
    if (-not $p) { continue }
    $pendingRows += ,@{ Cells = @($p.Order, $p.Summary, $p.Location, $p.Detail, $p.Suggest); Bad = $false }
}

$typeOrder = @{ 'PI' = 1; 'PO' = 2; '内部任务单' = 3; '其他' = 4 }
$fileRows = @(); $k = 0
foreach ($f in ($d.Files | Sort-Object Order, { $typeOrder[$_.Type] })) {
    $k++
    $fileRows += ,@{ Cells = @($k, $f.Order, $f.Type, $f.File, (Num $f.SizeKB)); Bad = $false }
}

$p1Rows = @(); $k = 0
foreach ($p in $d.MappingP1) {
    $k++
    $p1Rows += ,@{ Cells = @($k, $p.Customer, $p.Company, $p.Remark, $p.PairRaw, $p.PieceRaw, $p.Package); Bad = $false }
}
$p2Rows = @(); $k = 0
foreach ($p in $d.MappingP2) {
    $k++
    $p2Rows += ,@{ Cells = @($k, $p.Invoice, $p.Company); Bad = $false }
}

$orderCount = @($d.Orders).Count
$okName = @($d.Orders | Where-Object { $_.NameVerdict -eq '已映射' }).Count
$okQty = @($d.Orders | Where-Object { $_.QtyVerdict -eq '一致' }).Count
$okPrice = @($d.Orders | Where-Object { $_.PriceVerdict -eq '一致' }).Count
$total = [math]::Round([double]$d.Meta.TotalAmount, 2)
$custText = if ($d.Meta.Customers) { $d.Meta.Customers } else { '—' }

$infoRows = @(
    ,@{ Cells = @('数据来源', $d.Meta.Root); Bad = $false }
    ,@{ Cells = @('对照表', $d.Meta.MappingFile); Bad = $false }
    ,@{ Cells = @('客户 / 客户代码', $custText); Bad = $false }
    ,@{ Cells = @('订单号规则', $d.Meta.OrderPattern); Bad = $false }
    ,@{ Cells = @('生成时间', $d.Meta.GeneratedAt); Bad = $false }
    ,@{ Cells = @('运行指纹 (RunId)', "$($d.Meta.RunId)  /  脚本版本 $($d.Meta.ScriptVersion)  /  输入文件 $($d.Meta.InputCount) 个"); Bad = $false }
    ,@{ Cells = @('订单数', $orderCount); Bad = $false }
    ,@{ Cells = @('品名核对', "已映射 $okName / $orderCount"); Bad = ($okName -ne $orderCount) }
    ,@{ Cells = @('数量核对', "一致 $okQty / $orderCount"); Bad = ($okQty -ne $orderCount) }
    ,@{ Cells = @('价格核对', "一致 $okPrice / $orderCount"); Bad = ($okPrice -ne $orderCount) }
    ,@{ Cells = @('PI 合计金额', $total); Bad = $false }
    ,@{ Cells = @('文件基准', "$($d.Meta.BaselineNote)  基准文件：$($d.Meta.BaselinePath)"); Bad = $false }
    ,@{ Cells = @('工作表', 'PI核对 / 品名映射 / 异常清单 / 待甄别 / 文件索引 / 对照表_客户来单 / 对照表_发票品名'); Bad = $false }
    ,@{ Cells = @('注意', '待确认与不一致项需人工确认后再对外开票，不要直接改数'); Bad = $true }
)

# ---------------- 写 XLSX ----------------
$sheets = @(
    @{ Name = '说明'; Rows = $infoRows; Widths = @(18, 110); ColStyles = @(7, 2); NoHeader = $true; Title = $(if ($d.Meta.ReportTitle) { $d.Meta.ReportTitle } else { '订单三方核对报告' }) },
    @{ Name = 'PI核对'; Rows = $piRows
        Headers = @('序号', '订单号', 'PO下单日期', '发货日期', '客户PO品名', '发票(PI)品名', '公司品名(PI侧)', '内部任务单品名', 'PO数量(片)', '二维表合计(片)', 'PI数量(片)', 'PI明细(数量×单价)', '各行金额合计', '发票总金额', '行金额核对', '总额核对', '品名核对', '数量核对', '说明')
        Widths = @(5, 17, 12, 12, 34, 46, 38, 34, 10, 12, 10, 26, 13, 13, 11, 10, 11, 10, 60)
        ColStyles = @(6, 2, 2, 2, 2, 2, 2, 2, 6, 6, 6, 2, 4, 4, 2, 2, 2, 2, 5); RowHeight = 58
        TotalRow = @('合计', '', '', '', '', '', '', '', (@($d.Orders | ForEach-Object { [int]$_.POQty }) | Measure-Object -Sum).Sum, (@($d.Orders | ForEach-Object { [int]$_.MergeQty }) | Measure-Object -Sum).Sum, (@($d.Orders | ForEach-Object { [int]$_.PIQty }) | Measure-Object -Sum).Sum, '', [math]::Round((@($d.Orders | ForEach-Object { [double]$_.PILineTotal } | Measure-Object -Sum).Sum),2), $total, '', '', '', '', '') },
    @{ Name = '品名映射'; Rows = $mapRows
        Headers = @('序号', '订单号', '客户PO品名', '发票(PI)品名', '公司品名(PO侧)', '公司品名(PI侧)', '内部任务单品名', '映射状态', '处理状态', '具体位置', '备注')
        Widths = @(5, 17, 34, 46, 38, 38, 34, 12, 12, 60, 60)
        ColStyles = @(6, 2, 2, 2, 2, 2, 2, 2, 2, 5, 5); RowHeight = 58 },
    @{ Name = '异常清单'; Rows = $issueRows
        Headers = @('订单号', '问题类型', '具体位置', '具体错误明细', '需人工确认')
        Widths = @(20, 16, 55, 92, 55); ColStyles = @(2, 2, 5, 5, 5); RowHeight = 60 },
    @{ Name = '待甄别'; Rows = $pendingRows
        Headers = @('订单号', '现象', '具体位置', '明细', '建议')
        Widths = @(20, 34, 55, 70, 45); ColStyles = @(2, 2, 5, 5, 5); RowHeight = 42 },
    @{ Name = '文件索引'; Rows = $fileRows
        Headers = @('序号', '订单号', '文件类型', '文件名', '大小(KB)')
        Widths = @(6, 20, 14, 86, 10); ColStyles = @(6, 2, 2, 2, 3) },
    @{ Name = '对照表_客户来单'; Rows = $p1Rows
        Headers = @('序号', '客户来单品名', '公司品名', 'remark', '单价/副', '单价/片', '包装')
        Widths = @(6, 55, 50, 60, 12, 12, 42); ColStyles = @(6, 2, 2, 5, 3, 3, 2); RowHeight = 42 },
    @{ Name = '对照表_发票品名'; Rows = $p2Rows
        Headers = @('序号', '发票品名', '对应中文品种')
        Widths = @(6, 82, 50); ColStyles = @(6, 2, 2) }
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
        if ($row.Bad) { for ($c = 0; $c -lt $styleBase.Count; $c++) { $styleBase[$c] = if ($styleBase[$c] -eq 5) { 10 } else { 9 } } }
        $htAttr = if ($sh.RowHeight) { " ht=""$($sh.RowHeight)"" customHeight=""1""" } else { '' }
        [void]$sb.Append("<row r=""$rn""$htAttr>")
        for ($c = 0; $c -lt $vals.Count; $c++) {
            $v = $vals[$c]; $st = $styleBase[$c]; $ref = (ColLetter ($c + 1)) + $rn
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
    if ($sh.TotalRow) {
        $lastDataRow++
        $vals = $sh.TotalRow
        [void]$sb.Append("<row r=""$lastDataRow"" ht=""22"" customHeight=""1"">")
        for ($c = 0; $c -lt $vals.Count; $c++) {
            $v = $vals[$c]; $ref = (ColLetter ($c + 1)) + $lastDataRow
            $st = if ($c -eq 12 -or $c -eq 13) { 12 } else { 11 }
            if ($null -eq $v -or "$v" -eq '') { [void]$sb.Append("<c r=""$ref"" s=""$st""/>") }
            elseif ($v -is [int] -or $v -is [double]) { [void]$sb.Append("<c r=""$ref"" s=""$st""><v>$v</v></c>") }
            else { [void]$sb.Append("<c r=""$ref"" s=""$st"" t=""inlineStr""><is><t>" + (Esc ([string]$v)) + '</t></is></c>') }
        }
        [void]$sb.Append('</row>')
    }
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
<fills count="6"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F4E79"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFDE9E9"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFDDEBF7"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color rgb="FFBFBFBF"/></left><right style="thin"><color rgb="FFBFBFBF"/></right><top style="thin"><color rgb="FFBFBFBF"/></top><bottom style="thin"><color rgb="FFBFBFBF"/></bottom><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="13">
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
Write-Output "Sheets=$($sheets.Count) Orders=$orderCount Issues=$(@($d.Issues).Count) Files=$(@($d.Files).Count) Total=$total"
