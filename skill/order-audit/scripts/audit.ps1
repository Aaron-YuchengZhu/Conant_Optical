# Order audit: mapping + PO + internal task sheet + PI
param(
    [Parameter(Mandatory = $true)][string]$Root,
    [string]$Mapping,
    [string]$U8Mapping,
    [string]$CustomerCode,
    [string]$Manifest,
    [string]$Out,
    [string]$OrderPattern,
    [string]$Profile = 'hko',
    [string]$ProfilesDir,
    [switch]$Recurse,
    [switch]$SkipMergeQty,
    [string]$Baseline,
    [switch]$AcceptBaseline,
    [switch]$AcceptMappingBaseline,
    [switch]$StrictPowerLayout,
    [string]$MapDiag                # 诊断：把每单的品名匹配证据（含候选/签名/相似度）写成 JSON，供人工复核
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem

# ---------- 客户档案：不同公司缩写不同，词表/表头/角色规则外置到 profiles/*.json ----------
function ConvertTo-ProfileTable($o) {
    if ($null -eq $o) { return $null }
    if ($o -is [System.Collections.IDictionary]) {
        $h = @{}; foreach ($k in $o.Keys) { $h[$k] = ConvertTo-ProfileTable $o[$k] }; return $h
    }
    if ($o -is [System.Management.Automation.PSCustomObject]) {
        $h = @{}; foreach ($p in $o.PSObject.Properties) { $h[$p.Name] = ConvertTo-ProfileTable $p.Value }; return $h
    }
    if ($o -is [System.Collections.IEnumerable] -and -not ($o -is [string])) { return ,@($o | ForEach-Object { ConvertTo-ProfileTable $_ }) }
    return $o
}
function Merge-ProfileTable($base, $over) {
    foreach ($k in @($over.Keys)) {
        if ($base[$k] -is [hashtable] -and $over[$k] -is [hashtable]) { Merge-ProfileTable $base[$k] $over[$k] | Out-Null }
        else { $base[$k] = $over[$k] }
    }
    $base
}
$script:ProfileDir = if ($ProfilesDir) { $ProfilesDir } else { Join-Path $PSScriptRoot '..\profiles' }
$genericPath = Join-Path $script:ProfileDir 'generic.json'
if (-not (Test-Path $genericPath)) { throw "Profile not found: $genericPath" }
$custProfile = ConvertTo-ProfileTable (Get-Content $genericPath -Raw -Encoding UTF8 | ConvertFrom-Json)
$specPath = if (Test-Path $Profile) { $Profile } else { Join-Path $script:ProfileDir "$Profile.json" }
if (Test-Path $specPath) {
    $spec = ConvertTo-ProfileTable (Get-Content $specPath -Raw -Encoding UTF8 | ConvertFrom-Json)
    Merge-ProfileTable $custProfile $spec | Out-Null
} elseif ($Profile -ne 'hko') {
    throw "Profile not found: $Profile (looked in $script:ProfileDir)"
}
$script:ActiveProfileName = if ($spec -and $spec.name) { [string]$spec.name } elseif ($Profile -eq 'hko') { 'hko' } else { [string]$Profile }
if (-not $OrderPattern) { $OrderPattern = $custProfile.orderPattern }
# 只有调用方显式传了 -OrderPattern 才提醒「本次仅检查了哪些段」，否则默认口径会误导用户
$OrderPatternExplicit = $PSBoundParameters.ContainsKey('OrderPattern')

# 预编译客户词表：同义词 → 统一代码（不同公司的缩写最终归一成同一套字段）
function Compile-PatternList($entries) {
    foreach ($e in @($entries)) {
        $pat = if ($e.patterns) { (@($e.patterns) | ForEach-Object { "(?:$_)" }) -join '|' } elseif ($e.regex) { $e.regex } else { [regex]::Escape($e.code) }
        [pscustomobject]@{ Code = $e.code; Pattern = $pat }
    }
}
$StylePats = @(Compile-PatternList $custProfile.product.style)
$CoatPats = @(Compile-PatternList $custProfile.product.coating)
$MatPats = @(Compile-PatternList $custProfile.product.material)
$DiaMarkers = @($custProfile.product.diameterMarkers)
$IgnoreWords = @($custProfile.product.ignoreWords)

# 表头/关键词模糊命中（各客户写法不同，列表见 profile）
function Test-HeaderLike([string]$v, $list) {
    foreach ($k in @($list)) { if ($k -and $v -like "*$k*") { return $true } }
    $false
}

if (-not $Out) { $Out = Join-Path $Root 'audit_results.json' }
# 输出目录不存在时自动创建（业务常把结果放到新目录）
$outParent = Split-Path $Out -Parent
if ($outParent -and -not (Test-Path $outParent)) { New-Item -ItemType Directory -Force -Path $outParent | Out-Null }

# ---------- xlsx reader ----------
function ColToNum([string]$ref) {
    $letters = ($ref -replace '[0-9]',''); $n = 0
    foreach ($ch in $letters.ToCharArray()) { $n = $n * 26 + ([int][char]$ch - 64) }
    $n
}
function ColToLetter([int]$n) {
    $s = ''
    while ($n -gt 0) { $m = ($n - 1) % 26; $s = [char](65 + $m) + $s; $n = [int](($n - $m - 1) / 26) }
    $s
}
function Get-XlsxRows([string]$file) {
    # FileShare.ReadWrite：允许读取被 Excel/其他进程占用的文件
    $fs = [System.IO.File]::Open($file, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read)
    try {
        $shared = New-Object System.Collections.ArrayList
        $ss = $zip.Entries | Where-Object { $_.FullName -eq 'xl/sharedStrings.xml' }
        if ($ss) {
            $sr = New-Object System.IO.StreamReader($ss.Open(), [System.Text.Encoding]::UTF8)
            [xml]$sx = $sr.ReadToEnd(); $sr.Close()
            foreach ($si in $sx.sst.si) {
                $ts = $si.SelectNodes(".//*[local-name()='t']")
                if ($ts.Count -gt 0) { [void]$shared.Add((($ts | ForEach-Object { $_.InnerText }) -join '')) }
                else { [void]$shared.Add('') }
            }
        }
        $se = $zip.Entries | Where-Object { $_.FullName -match '^xl/worksheets/sheet1\.xml$' }
        $sr = New-Object System.IO.StreamReader($se.Open(), [System.Text.Encoding]::UTF8)
        [xml]$wx = $sr.ReadToEnd(); $sr.Close()
        foreach ($row in $wx.worksheet.sheetData.row) {
            $cells = @{}
            foreach ($c in $row.c) {
                if (-not $c.r) { continue }
                $col = ColToNum $c.r; $v = $null
                if ($c.t -eq 's') {
                    if (-not $c.v) { continue }
                    $i = [int]$c.v; if ($i -lt $shared.Count) { $v = $shared[$i] }
                }
                elseif ($c.t -eq 'inlineStr') { $v = $c.is.t }
                else { $v = $c.v }
                if ($null -ne $v -and "$v".Trim() -ne '') { $cells[$col] = "$v".Trim() }
            }
            if ($cells.Count) { [pscustomobject]@{ Row = [int]$row.r; Cells = $cells } }
        }
    } finally { $zip.Dispose() }
}

# ---------- excel com (for .xls) ----------
# 取 xlsx 第一个工作表名（仅用于定位文案，如「对照表 → 工作表 香港HKO」）
function Get-FirstSheetName([string]$file) {
    try {
        $fs = [System.IO.File]::Open($file, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read)
        try {
            $e = $zip.Entries | Where-Object { $_.FullName -eq 'xl/workbook.xml' }
            if (-not $e) { return '' }
            $sr = New-Object System.IO.StreamReader($e.Open(), [System.Text.Encoding]::UTF8)
            [xml]$wx = $sr.ReadToEnd(); $sr.Close()
            $sh = @($wx.workbook.sheets.sheet)[0]
            if ($sh) { return "$($sh.name)" }
        } finally { $zip.Dispose() }
    } catch {}
    ''
}
# ---------- 对照表：读取全部工作表（.xlsx 走 zip，.xls 走 COM） ----------
function Norm-Hdr([string]$s) { ($s -replace '[\s《》（）()\[\]【】/／\\、,，.．:：\-_]', '').ToLowerInvariant() }
# 表头匹配：返回该单元格命中的最佳角色 @{ Role; Idx; Exact }
# 优先级：精确匹配(Norm-Hdr 相等) > 包含匹配；同优先级下关键词在词表中越靠前(Idx 越小)越优先；
#   再平则按角色顺序 invoice < customer < company。
# 用途：①同一行多列同角色时取更具体的列（WP：客户来单品名 col2 优先于 翻单系统品名 col1）
#       ②按行打分选表头行时，精确命中得分更高，避免笔记行（含「发票」等字的长句）被误判为表头
function Get-HeaderMatch([string]$cell, $cust, $inv, $comp) {
    if (-not $cell) { return $null }
    $n = Norm-Hdr $cell
    if (-not $n) { return $null }
    $ca = @($cust); $ia = @($inv); $oa = @($comp)
    $bestRole = $null; $bestIdx = 9999; $bestExact = $false
    $roleRank = @{ invoice = 0; customer = 1; company = 2 }
    foreach ($role in @('invoice', 'customer', 'company')) {
        $list = if ($role -eq 'invoice') { $ia } elseif ($role -eq 'customer') { $ca } else { $oa }
        for ($i = 0; $i -lt $list.Count; $i++) {
            $k = $list[$i]; if (-not $k) { continue }
            $kk = Norm-Hdr $k; if (-not $kk) { continue }
            $exact = ($n -eq $kk)
            if (-not $exact -and -not ($n -like "*$kk*")) { continue }
            $curRank = if ($null -eq $bestRole) { 99 } else { $roleRank[$bestRole] }
            $take = $false
            if ($null -eq $bestRole) { $take = $true }
            elseif ($exact -and -not $bestExact) { $take = $true }
            elseif ($exact -eq $bestExact -and $i -lt $bestIdx) { $take = $true }
            elseif ($exact -eq $bestExact -and $i -eq $bestIdx -and $roleRank[$role] -lt $curRank) { $take = $true }
            if ($take) { $bestRole = $role; $bestIdx = $i; $bestExact = $exact }
        }
    }
    if ($null -eq $bestRole) { return $null }
    return [pscustomobject]@{ Role = $bestRole; Idx = $bestIdx; Exact = $bestExact }
}
function Get-XlsxAllSheets([string]$file) {
    $fs = [System.IO.File]::Open($file, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read)
    try {
        $shared = New-Object System.Collections.ArrayList
        $ss = $zip.Entries | Where-Object { $_.FullName -eq 'xl/sharedStrings.xml' }
        if ($ss) {
            $sr = New-Object System.IO.StreamReader($ss.Open(), [System.Text.Encoding]::UTF8)
            [xml]$sx = $sr.ReadToEnd(); $sr.Close()
            foreach ($si in $sx.sst.si) {
                $ts = $si.SelectNodes(".//*[local-name()='t']")
                if ($ts.Count -gt 0) { [void]$shared.Add((($ts | ForEach-Object { $_.InnerText }) -join '')) } else { [void]$shared.Add('') }
            }
        }
        $wbE = $zip.Entries | Where-Object { $_.FullName -eq 'xl/workbook.xml' }
        $relsE = $zip.Entries | Where-Object { $_.FullName -eq 'xl/_rels/workbook.xml.rels' }
        $relMap = @{}
        if ($relsE) {
            $sr = New-Object System.IO.StreamReader($relsE.Open(), [System.Text.Encoding]::UTF8)
            [xml]$rx = $sr.ReadToEnd(); $sr.Close()
            foreach ($rel in $rx.Relationships.Relationship) { $relMap[$rel.Id] = $rel.Target }
        }
        $sheetRefs = @()
        if ($wbE) {
            $sr = New-Object System.IO.StreamReader($wbE.Open(), [System.Text.Encoding]::UTF8)
            [xml]$wx = $sr.ReadToEnd(); $sr.Close()
            foreach ($sh in $wx.workbook.sheets.sheet) {
                $rid = $sh.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
                $target = $relMap[$rid]
                if (-not $target) { continue }
                if ($target -notlike 'xl/*') { $target = 'xl/' + $target.TrimStart('/') }
                $sheetRefs += [pscustomobject]@{ Name = "$($sh.name)"; Target = $target }
            }
        }
        $out = @()
        foreach ($sh in $sheetRefs) {
            $entry = $zip.Entries | Where-Object { $_.FullName -eq $sh.Target } | Select-Object -First 1
            if (-not $entry) { continue }
            $sr = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
            [xml]$wx = $sr.ReadToEnd(); $sr.Close()
            $rows = @()
            if ($wx.worksheet.sheetData) {
                foreach ($row in $wx.worksheet.sheetData.row) {
                    $cells = @{}
                    foreach ($c in $row.c) {
                        if (-not $c.r) { continue }
                        $col = ColToNum $c.r; $v = $null
                        if ($c.t -eq 's') { if (-not $c.v) { continue }; $i = [int]$c.v; if ($i -lt $shared.Count) { $v = $shared[$i] } }
                        elseif ($c.t -eq 'inlineStr') { $v = $c.is.t }
                        else { $v = $c.v }
                        if ($null -ne $v -and "$v".Trim() -ne '') { $cells[$col] = "$v".Trim() }
                    }
                    if ($cells.Count) { $rows += [pscustomobject]@{ Row = [int]$row.r; Cells = $cells } }
                }
            }
            $out += [pscustomobject]@{ Name = $sh.Name; Rows = $rows }
        }
        return $out
    } finally { $zip.Dispose() }
}
function Get-XlsAllSheets([string]$file) {
    $wb = Open-Wb $file
    try {
        $out = @()
        foreach ($ws in $wb.Worksheets) {
            $ur = $ws.UsedRange; $rc = $ur.Rows.Count; $cc = $ur.Columns.Count
            $rows = @()
            if ($rc -ge 1 -and $cc -ge 1) {
                $vals = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($rc, $cc)).Value2
                for ($r = 1; $r -le $rc; $r++) {
                    $cells = @{}
                    for ($c = 1; $c -le $cc; $c++) {
                        $v = if ($rc -eq 1 -and $cc -eq 1) { $vals } else { $vals[$r, $c] }
                        if ($null -ne $v -and "$v".Trim() -ne '') { $cells[$c] = "$v".Trim() }
                    }
                    if ($cells.Count) { $rows += [pscustomobject]@{ Row = $r; Cells = $cells } }
                }
            }
            $out += [pscustomobject]@{ Name = $ws.Name; Rows = $rows }
        }
        return $out
    } finally { $wb.Close($false) }
}
if (-not ('MessageFilter' -as [type])) {
Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
[ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IOleMessageFilter {
    [PreserveSig] int HandleInComingCall(int dwCallType, IntPtr hTaskCaller, int dwTickCount, IntPtr lpInterfaceInfo);
    [PreserveSig] int RetryRejectedCall(IntPtr hTaskCallee, int dwTickCount, int dwRejectType);
    [PreserveSig] int MessagePending(IntPtr hTaskCallee, int dwTickCount, int dwPendingType);
}
public class MessageFilter : IOleMessageFilter {
    [DllImport("Ole32.dll")] private static extern int CoRegisterMessageFilter(IOleMessageFilter f, out IOleMessageFilter o);
    public static void Register() { IOleMessageFilter o; CoRegisterMessageFilter(new MessageFilter(), out o); }
    int IOleMessageFilter.HandleInComingCall(int t, IntPtr h, int c, IntPtr i) { return 0; }
    int IOleMessageFilter.RetryRejectedCall(IntPtr h, int c, int t) { return (t == 2) ? 99 : -1; }
    int IOleMessageFilter.MessagePending(IntPtr h, int c, int t) { return 2; }
}
"@
}
[MessageFilter]::Register()
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.Interactive = $false; $xl.ScreenUpdating = $false
try { $xl.EnableEvents = $false } catch {}
try { $xl.AskToUpdateLinks = $false } catch {}
try { $xl.EnableAnimations = $false } catch {}

# ---- CSV 原生读取（PO 常见形态：EDI 导出 / 客户 CSV，不再要求业务手工转 Excel）----
# 编码：BOM（UTF-16LE / UTF-8）优先；无 BOM 时先按严格 UTF-8 试，失败退 GB18030(936)
function Read-CsvText([string]$path) {
    $bytes = [System.IO.File]::ReadAllBytes($path)
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) { return [System.Text.Encoding]::Unicode.GetString($bytes, 2, $bytes.Length - 2) }
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) { return [System.Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3) }
    $strict = New-Object System.Text.UTF8Encoding($false, $true)
    try { return $strict.GetString($bytes) } catch {}
    try { return [System.Text.Encoding]::GetEncoding(936).GetString($bytes) } catch { return [System.Text.Encoding]::UTF8.GetString($bytes) }
}
# 按分隔符切字段，支持双引号包裹、引号内 "" 转义（返回字段数组，调用方用 @() 收）
function Split-CsvFields([string]$line, [string]$delim) {
    $out = New-Object System.Collections.Generic.List[string]
    if ($null -eq $line) { return @('') }
    $sb = New-Object System.Text.StringBuilder
    $inQ = $false
    for ($i = 0; $i -lt $line.Length; $i++) {
        $ch = $line[$i]
        if ($inQ) {
            if ($ch -eq '"') {
                if ($i + 1 -lt $line.Length -and $line[$i + 1] -eq '"') { [void]$sb.Append('"'); $i++ }
                else { $inQ = $false }
            } else { [void]$sb.Append($ch) }
        } else {
            if ($ch -eq '"') { $inQ = $true }
            elseif ("$ch" -eq $delim) { $out.Add($sb.ToString()); [void]$sb.Clear() }
            else { [void]$sb.Append($ch) }
        }
    }
    $out.Add($sb.ToString())
    return $out.ToArray()
}
# 分隔符嗅探：按「非空字段数」打分，避免被行尾的 ,,,,,, 骗走（VSA 的 EDI 就是 ; 分隔 + 尾部逗号）
function Get-CsvDelimiter([string[]]$lines) {
    $best = ','; $bestScore = -1
    foreach ($d in @(';', "`t", ',', '|')) {
        $score = 0
        foreach ($ln in @($lines | Select-Object -First 3)) {
            $f = @(Split-CsvFields $ln $d)
            if ($f.Count -ge 2) { $score += @($f | Where-Object { "$_".Trim() -ne '' }).Count }
        }
        if ($score -gt $bestScore) { $bestScore = $score; $best = $d }
    }
    $best
}
# 读出整张表：返回「行数组」的数组，每行按最大列数补齐成等长字符串数组
function Read-CsvMatrix([string]$path) {
    $text = Read-CsvText $path
    $lines = @($text -split "\r\n|\n|\r" | Where-Object { $_.Trim() -ne '' })
    if (-not $lines.Count) { return ,@() }
    $d = Get-CsvDelimiter $lines
    $rows = @()
    foreach ($ln in $lines) { $rows += ,@(Split-CsvFields $ln $d) }
    $maxc = 0
    foreach ($r in $rows) { if ($r.Count -gt $maxc) { $maxc = $r.Count } }
    $out = @()
    foreach ($r in $rows) {
        $row = @()
        for ($i = 0; $i -lt $maxc; $i++) { $row += $(if ($i -lt $r.Count) { "$($r[$i])".Trim() } else { '' }) }
        $out += ,$row
    }
    $out
}
function Open-Wb([string]$path) {
    for ($i = 0; $i -lt 12; $i++) {
        try { return $xl.Workbooks.Open($path, 0, $true, [Type]::Missing, [Type]::Missing, [Type]::Missing, $true) } catch { Start-Sleep -Milliseconds 900 }
    }
    throw "Cannot open $path"
}
# 一次性读整块区域后按索引取值（比逐格 COM 调用快一个数量级）
function Get-BulkValue($vals, [int]$r, [int]$c, [bool]$scalar) {
    if ($null -eq $vals) { return $null }
    if ($scalar) { return $vals }
    $vals[$r, $c]
}
function Get-SheetMatrix($ws, [int]$maxRows = 40) {
    $ur = $ws.UsedRange; $rows = [Math]::Min($ur.Rows.Count, $maxRows); $cols = $ur.Columns.Count
    if ($rows -lt 1 -or $cols -lt 1) { return ,@() }
    $vals = $ws.Range($ws.Cells.Item(1,1), $ws.Cells.Item($rows,$cols)).Value2
    if ($rows -eq 1 -and $cols -eq 1) { return ,@(@($vals)) }
    $out = @()
    for ($r = 1; $r -le $rows; $r++) {
        $row = @()
        for ($c = 1; $c -le $cols; $c++) { $v = $vals[$r,$c]; $row += $(if ($null -eq $v) { '' } else { "$v".Trim() }) }
        $out += ,$row
    }
    $out
}
function Get-AfterLabel([object[]]$row, [string]$label) {
    $target = $label.TrimEnd(':', '：').Trim()
    $idx = -1
    for ($i = 0; $i -lt $row.Count; $i++) {
        if (("$($row[$i])".TrimEnd(':', '：').Trim()) -eq $target) { $idx = $i }
    }
    if ($idx -lt 0) { return $null }
    for ($i = $idx + 1; $i -lt $row.Count; $i++) { if ($row[$i] -and ("$($row[$i])".Trim()) -ne $target) { return $row[$i] } }
    $null
}
function Get-AfterAnyLabel([object[]]$row, [string[]]$labels) {
    foreach ($l in $labels) { $v = Get-AfterLabel $row $l; if ($v) { return $v } }
    $null
}
# 同 Get-AfterAnyLabel，但同时返回值的列号（1-based），用于定位「文件/工作表/单元格」
function Get-AfterAnyLabelCol([object[]]$row, [string[]]$labels) {
    foreach ($l in $labels) {
        $target = $l.TrimEnd(':', '：').Trim()
        $idx = -1
        for ($i = 0; $i -lt $row.Count; $i++) {
            if (("$($row[$i])".TrimEnd(':', '：').Trim()) -eq $target) { $idx = $i }
        }
        if ($idx -lt 0) { continue }
        for ($i = $idx + 1; $i -lt $row.Count; $i++) {
            if ($row[$i] -and ("$($row[$i])".Trim()) -ne $target) { return [pscustomobject]@{ Value = $row[$i]; Col = ($i + 1) } }
        }
    }
    $null
}
# 从 PO 的 SPH/CYL 矩阵推极性：minus（全≤0）/ plus（全≥0）/ mixed（混合）/ unknown（无矩阵）
# 业务规则（2026-12 文档 bug-misplaced-qty-K23-K29.md）：PO 是唯一真相源，符号取自 PO，
# 不要相信二维表镜像表头两侧都印负号；minus 片数应填镜像矩阵左臂，plus 填右臂。
function Get-PoPolarity($mx) {
    $markerR = -1; $markerC = -1
    if ($null -eq $mx) { return 'unknown' }
    for ($r = 0; $r -lt $mx.Count -and $markerR -lt 0; $r++) {
        if ($null -eq $mx[$r]) { continue }
        for ($c = 0; $c -lt $mx[$r].Count; $c++) {
            if ("$($mx[$r][$c])".Trim() -match '^(SPH|CYL)\s*/\s*(SPH|CYL)$') { $markerR = $r; $markerC = $c; break }
        }
    }
    if ($markerR -lt 0) { return 'unknown' }
    $sph = @(); $cyl = @()
    # 行头（marker 所在列往下）与列头（marker 所在行往右）
    for ($r = $markerR + 1; $r -lt $mx.Count; $r++) {
        if ($null -eq $mx[$r] -or $markerC -ge $mx[$r].Count) { continue }
        $v = "$($mx[$r][$markerC])".Trim()
        if ($v -match '^[+-]?\d+(\.\d+)?$') { $sph += [double]$v }
    }
    for ($c = $markerC + 1; $c -lt $mx[$markerR].Count; $c++) {
        $v = "$($mx[$markerR][$c])".Trim()
        if ($v -match '^[+-]?\d+(\.\d+)?$') { $cyl += [double]$v }
    }
    $nonZero = @((@($sph) + @($cyl)) | Where-Object { [math]::Abs($_) -gt 0.0001 })
    if (-not $nonZero.Count) { return 'unknown' }
    $hasNeg = @($nonZero | Where-Object { $_ -lt 0 }).Count -gt 0
    $hasPos = @($nonZero | Where-Object { $_ -gt 0 }).Count -gt 0
    if ($hasNeg -and -not $hasPos) { return 'minus' }
    if ($hasPos -and -not $hasNeg) { return 'plus' }
    return 'mixed'
}

# 从有度片任务单 sheet 取真实片数：SUB/小计行 + 数量标签 + 矩阵逐列求和 三重校验
# 关键：矩阵扫描只统计 SUB 行里有正整数的那些列（避免把 SPH 值、备注等非片数数字加进去）
function Get-SheetQty($ws) {
    $ur = $ws.UsedRange; $totalRows = $ur.Rows.Count; $rows = [Math]::Min($totalRows, 2000); $cols = $ur.Columns.Count
    if ($rows -lt 1 -or $cols -lt 1) { return [pscustomobject]@{ Matrix = $null; Label = $null; Sub = $null; Qty = $null; Mismatch = $false; ColDiffs=''; LabelConflict=$false; BadCells=@(); RowCapped=$false; PowerHeaderIssue=''; PowerHeaderLocation=''; PowerHeaderEvidence=''; SubtotalPowerIssue=''; SubtotalPowerLocation=''; SubtotalPowerEvidence=''; MirrorCenter=0; MirrorLeftQty=0; MirrorRightQty=0; MirrorLeftCells=@(); MirrorRightCells=@() } }
    $vals = $ws.Range($ws.Cells.Item(1,1), $ws.Cells.Item($rows,$cols)).Value2
    $labelQtys = @(); $labelQty = $null; $subQty = $null
    $matrixFound = $false; $headerRow = -1; $subRow = -1
    $stopPattern = '小计|合计|SUB|TOTAL|总计'
    # 表头里所有度数单元格所在的列 → 这些列里的正整数才是片数
    # 用表头定义列范围，而不是用 SUB 有值的列：这样"往 SUB 为 0/空 的格子里填片数"也能被抓到
    $qtyCols = @{}
    $subCols = @{}
    $hdrLabel = @{}   # 列号 → 表头度数（光度），用于把差异直接说成人话
    $dualMode = $false; $hdrAdd = @{}          # 双光矩阵：列号 → ADD 值（+0.75 这类）
    $cellQty = @{}; $cellLoc = @{}             # 双光矩阵：'BASE|ADD' → 片数 / 单元格位置
    $baseRows = @{}; $addCols = @{}            # 双光矩阵：BASE → 行号，ADD → 列字母
    $powerHeaderIssue = ''; $powerHeaderLocation = ''; $powerHeaderEvidence = ''
    $subtotalPowerIssue = ''; $subtotalPowerLocation = ''; $subtotalPowerEvidence = ''

    # 第一遍：找 header（≥3 个负度数）、SUB 行、数量标签
    for ($r = 1; $r -le $rows; $r++) {
        $cells = @()
        for ($c = 1; $c -le $cols; $c++) {
            $v = $vals[$r,$c]
            if ($null -eq $v -or "$v".Trim() -eq '') { $cells += '' }
            else { $cells += "$v".Trim() }
        }
        $joined = $cells -join '|'
        if (-not $matrixFound) {
            $negDegs = @(); $degCols = @(); $dualMarkCol = -1
            for ($c = 0; $c -lt $cells.Count; $c++) {
                if ($cells[$c] -match '^(BASE\s*/\s*ADD|ADD\s*/\s*BASE|BASE\s*ADD|ADD\s*BASE)$') { $dualMarkCol = $c }
                if ($cells[$c] -match '^-\d+(\.\d+)?$') { $negDegs += $c }
                if ($cells[$c] -match '^-?\d+(\.\d+)?$') { $degCols += ($c + 1) }
            }
            if ($dualMarkCol -ge 0 -and -not $matrixFound) {
                # 双光（BASE/ADD）矩阵：列头是 ADD（+0.75 … +4.00），行头是 BASE（200/400/600/800）
                # 老逻辑只认「≥3 个负度数」，这类表整张会被跳过，导致漏报，所以单独识别
                $shiftCols = @()
                for ($c = $dualMarkCol + 1; $c -lt $cells.Count; $c++) {
                    if ($cells[$c] -match '^\+?\d+(\.\d+)?$') {
                        $n = [double]$cells[$c]
                        if ($n -gt 0.5 -and $n -lt 30) { $shiftCols += $c }
                    }
                }
                if ($shiftCols.Count -ge 2) {
                    $headerRow = $r; $matrixFound = $true; $dualMode = $true
                    foreach ($c in $shiftCols) {
                        $qtyCols[$c + 1] = $true; $hdrLabel[$c + 1] = $cells[$c]
                        $hdrAdd[$c + 1] = ([double]$cells[$c]).ToString('0.00')
                    }
                }
            } elseif ($negDegs.Count -ge 3 -and -not $matrixFound) {
                $headerRow = $r; $matrixFound = $true
                foreach ($c in $degCols) { $qtyCols[$c] = $true; $hdrLabel[$c] = $cells[$c - 1] }
            }
        }
        if ($joined -match $stopPattern -and $subRow -lt 0) {
            $subRow = $r
            for ($c = 1; $c -le $cols; $c++) {
                $v = $vals[$r,$c]
                if ($null -eq $v) { continue }
                if ("$v" -match '^\s*[+]?\d+(\.\d+)?\s*$') { $n = [double]"$v"; if ($n -gt 0 -and $n -le 5000) { $subCols[$c] = $n } }
            }
        }
        if ($joined -match '数量|片数') {
            $v = Get-AfterAnyLabel $cells @('数量：','数量:','片数：')
            if ($v) { $qm = [regex]::Match("$v", '[+]?\d+(\.\d+)?'); if ($qm.Success) { $labelQtys += [double]$qm.Value } }
        }
    }

    # 同一 sheet 里可能有多处“数量：”标签，全部收集后互相校验
    $labelQtys = @($labelQtys | Sort-Object -Unique)
    if ($labelQtys.Count) { $labelQty = $labelQtys[0] }
    $labelConflict = ($labelQtys.Count -gt 1)

    # SUB 合计：只统计表头度数范围内的列（避免把 SUB 行的"总计列"重复计入）
    if ($subRow -gt 0) {
        $s = 0
        if ($qtyCols.Count) { foreach ($c in $qtyCols.Keys) { if ($subCols.ContainsKey($c)) { $s += $subCols[$c] } } }
        else { $s = ($subCols.Values | Measure-Object -Sum).Sum }
        if ($s -gt 0) { $subQty = $s }
    }

    # 第二遍：矩阵区逐列求和（表头度数范围内的列，含 SUB 为 0/空的列）
    $matrixColSum = @{}
    $matrixCells = @{}
    $matrixRows = @{}
    $badCells = @()
    $matrixEnd = if ($subRow -gt $headerRow) { $subRow - 1 } else { $rows }
    if ($matrixFound -and $headerRow -gt 0) {
        for ($r = $headerRow + 1; $r -le $matrixEnd; $r++) {
            $cells = @()
            for ($c = 1; $c -le $cols; $c++) {
                $v = $vals[$r,$c]; if ($null -eq $v -or "$v".Trim() -eq '') { $cells += '' } else { $cells += "$v".Trim() }
            }
            $nonEmpty = @($cells | Where-Object { $_ })
            if ($nonEmpty.Count -eq 0) { continue }
            # 整行都是度数标签（-0.25, 1.00 等）→ 跳过
            $isDegOnly = @($nonEmpty | Where-Object { $_ -match '^-?\d+\.\d{2}$' }).Count -eq $nonEmpty.Count
            if ($isDegOnly) { continue }
            $rowBase = $null
            if ($dualMode) {
                # 双光表：行头 BASE（200/400/600/800）才是有意义的行，其它行（跟单/备注）跳过
                for ($c = 1; $c -le [Math]::Min(3, $cols); $c++) {
                    $cv = "$($vals[$r,$c])".Trim()
                    if ($cv -match '^(\d{2,3})(\.0+)?$') { $bn = [int]$Matches[1]; if ($bn -ge 50 -and $bn -le 1000) { $rowBase = $bn; break } }
                }
                if ($null -eq $rowBase) { continue }
            }
            foreach ($c in $qtyCols.Keys) {
                $v = $vals[$r,$c]
                if ($null -eq $v -or "$v".Trim() -eq '') { continue }
                if ("$v" -match '^\s*[+]?\d+(\.\d+)?\s*$') {
                    $n = [double]"$v"
                    if ($n -gt 0 -and $n -le 1000) {
                        if ($dualMode) {
                            $addV = if ($hdrAdd.ContainsKey($c)) { $hdrAdd[$c] } else { '' }
                            $key = "$rowBase|$addV"
                            if (-not $cellQty.ContainsKey($key)) { $cellQty[$key] = 0; $cellLoc[$key] = @() }
                            $cellQty[$key] += $n
                            $cellLoc[$key] += "$(ColToLetter $c)$r"
                            if (-not $baseRows.ContainsKey("$rowBase")) { $baseRows["$rowBase"] = $r }
                            if ($addV -and -not $addCols.ContainsKey($addV)) { $addCols[$addV] = ColToLetter $c }
                        } else {
                            if (-not $matrixColSum.ContainsKey($c)) { $matrixColSum[$c] = 0; $matrixCells[$c] = @(); $matrixRows[$c] = @() }
                            $matrixColSum[$c] += $n
                            $matrixCells[$c] += "$(ColToLetter $c)$r=$n"
                            $matrixRows[$c] += $r
                        }
                    }
                } elseif ("$v" -match '\d') {
                    # 10.5 / -5 / 1,200 / 10pcs 这类无法当片数解析的值：不静默忽略
                    if ($badCells.Count -lt 8) { $badCells += "R$r$(ColToLetter $c)「$("$v".Trim())」" }
                }
            }
        }
    }
    $matrixSum = if ($dualMode -and $cellQty.Count) { ($cellQty.Values | Measure-Object -Sum).Sum }
                 elseif ($matrixFound -and $matrixColSum.Count) { ($matrixColSum.Values | Measure-Object -Sum).Sum } else { 0 }

    # 镜像矩阵检测：表头出现文本中心标记（如 (-/+)）时，左右两臂是同一组光度的镜像，
    # 右臂不单独设小计，成对列应合并成一个光度桶后再和小计核对（业务 2026-12 反馈 2611620）。
    # 只认表头文本标记，不依赖单元格颜色。sheet2 用 0.00 / SPH/CYL 单轴表头，不会被识别为镜像。
    $mirrorCenterCol = -1
    if ($matrixFound -and $headerRow -gt 0) {
        for ($c = 1; $c -le $cols; $c++) {
            $h = "$($vals[$headerRow,$c])".Trim()
            if ($h -match '^\(\s*[-+]\s*/\s*[-+]\s*\)$') { $mirrorCenterCol = $c; break }
        }
    }
    $mirrorPairs = @()
    if ($mirrorCenterCol -gt 0) {
        $leftCols  = @($qtyCols.Keys | Where-Object { [int]$_ -lt $mirrorCenterCol } | Sort-Object { [int]$_ })
        $rightCols = @($qtyCols.Keys | Where-Object { [int]$_ -gt $mirrorCenterCol } | Sort-Object { [int]$_ } -Descending)
        $nPairs = [Math]::Min($leftCols.Count, $rightCols.Count)
        for ($i = 0; $i -lt $nPairs; $i++) {
            $mirrorPairs += [pscustomobject]@{ Left = [int]$leftCols[$i]; Right = [int]$rightCols[$i] }
        }
    }
    # 左右臂明细数量与单元格（只统计度数表头定义的矩阵列，天然排除矩阵外辅助数字格）
    $mirrorLeftQty = 0; $mirrorRightQty = 0
    $mirrorLeftCells = @(); $mirrorRightCells = @()
    if ($mirrorCenterCol -gt 0) {
        foreach ($c in $leftCols) {
            if ($matrixColSum.ContainsKey($c)) { $mirrorLeftQty += [double]$matrixColSum[$c] }
            foreach ($t in @($matrixCells[$c])) { $mirrorLeftCells += $t }
        }
        foreach ($c in $rightCols) {
            if ($matrixColSum.ContainsKey($c)) { $mirrorRightQty += [double]$matrixColSum[$c] }
            foreach ($t in @($matrixCells[$c])) {
                $mirrorRightCells += [pscustomobject]@{ Col = [int]$c; Text = "$t" }
            }
        }
    }

    # 小计/明细跨列错位（仅在非镜像表上判定）：作为光度表头异常的强证据。
    $subOnly = @(); $detailOnly = @(); $crossColumnShift = $false
    if (-not $dualMode -and $mirrorCenterCol -le 0 -and $subRow -gt 0) {
        foreach ($c in ($qtyCols.Keys | Sort-Object { [int]$_ })) {
            $sv = if ($subCols.ContainsKey($c)) { [double]$subCols[$c] } else { 0 }
            $ms = if ($matrixColSum.ContainsKey($c)) { [double]$matrixColSum[$c] } else { 0 }
            if ($sv -gt 0 -and $ms -le 0.0001) { $subOnly += [int]$c }
            elseif ($ms -gt 0 -and $sv -le 0.0001) { $detailOnly += [int]$c }
        }
        $crossColumnShift = [bool]($subOnly.Count -and $detailOnly.Count)
    }

    # 光度表头语义校验：标准矩阵应呈「负 → 0 → 正」连续梯度。
    # 只做独立提示，不参与数量求和，也不自动改业务数据。
    # 镜像矩阵（中心 (-/+) 标记）是合法的负片模板，左右两臂本就同为负，跳过符号梯度校验。
    if (-not $dualMode -and $mirrorCenterCol -le 0 -and $matrixFound -and $qtyCols.Count -ge 4) {
        $degCells = @()
        foreach ($c in ($qtyCols.Keys | Sort-Object { [int]$_ })) {
            $h = if ($hdrLabel.ContainsKey($c)) { "$($hdrLabel[$c])".Trim() } else { '' }
            if ($h -match '^[+-]?\d+(\.\d+)?$') {
                $degCells += [pscustomobject]@{ Col = [int]$c; Label = $h; Value = [double]$h }
            }
        }
        if ($degCells.Count -ge 4) {
            $reason = ''
            $legacyMirrorSuppressed = $false
            $zeroIndex = -1
            for ($i = 0; $i -lt $degCells.Count; $i++) {
                if ([math]::Abs($degCells[$i].Value) -lt 0.0001) { $zeroIndex = $i; break }
            }
            if ($zeroIndex -ge 0) {
                $left = if ($zeroIndex -gt 0) { @($degCells[0..($zeroIndex - 1)]) } else { @() }
                $right = if ($zeroIndex -lt ($degCells.Count - 1)) { @($degCells[($zeroIndex + 1)..($degCells.Count - 1)]) } else { @() }
                if ($right.Count -ge 2 -and @($right | Where-Object { $_.Value -gt 0.0001 }).Count -eq 0) {
                    $reason = "零值右侧应有正光度，当前 $($right.Count) 列均不是正数"
                } elseif ($left.Count -ge 2 -and @($left | Where-Object { $_.Value -lt -0.0001 }).Count -eq 0) {
                    $reason = "零值左侧应有负光度，当前 $($left.Count) 列均不是负数"
                }
                # HKO 历史模板把右半区保留为白色镜像列，左半区黄色列才是实际录入区；
                # 若两侧颜色不同，说明仍是原模板结构，不应把镜像负号误报为改动。
                if ($reason -and $script:ActiveProfileName -eq 'hko' -and -not $crossColumnShift) {
                    try {
                        $leftColor = if ($left.Count) { $ws.Cells.Item($headerRow, $left[0].Col).Interior.Color } else { $null }
                        $rightColor = if ($right.Count) { $ws.Cells.Item($headerRow, $right[0].Col).Interior.Color } else { $null }
                        if ($null -ne $leftColor -and $null -ne $rightColor -and $leftColor -ne $rightColor) {
                            $reason = ''
                            $legacyMirrorSuppressed = $true
                        }
                    } catch {}
                }
            }
            if (-not $reason -and -not $legacyMirrorSuppressed) {
                $runBefore = $null
                for ($i = 1; $i -lt $degCells.Count; $i++) {
                    if ($degCells[$i].Value -lt ($degCells[$i - 1].Value - 0.0001)) {
                        $reason = "光度表头不是由负到正的连续梯度（$($degCells[$i - 1].Label) → $($degCells[$i].Label)）"
                        break
                    }
                }
            }
            if (-not $reason) {
                $negativeCount = @($degCells | Where-Object { $_.Value -lt -0.0001 }).Count
                $positiveCount = @($degCells | Where-Object { $_.Value -gt 0.0001 }).Count
                if ($zeroIndex -lt 0 -and $negativeCount -ge 2 -and $positiveCount -eq 0) {
                    $absGroups = @($degCells | ForEach-Object { [math]::Abs($_.Value) } | Group-Object | Where-Object { $_.Count -gt 1 })
                    if ($absGroups.Count -ge 2) { $reason = '两侧光度同向且存在成对重复档位，缺少 0 和正侧' }
                }
                if ($reason -and $script:ActiveProfileName -eq 'hko' -and -not $crossColumnShift) {
                    try {
                        $leftColor = $ws.Cells.Item($headerRow, $degCells[0].Col).Interior.Color
                        $rightColor = $ws.Cells.Item($headerRow, $degCells[$degCells.Count - 1].Col).Interior.Color
                        if ($null -ne $leftColor -and $null -ne $rightColor -and $leftColor -ne $rightColor) { $reason = '' }
                    } catch {}
                }
            }
            # HKO 历史模板存在白色空白镜像区和黄色实际录入区，仅凭双臂表头同向无法区分正常模板与挪位。
            # 默认只在「小计/明细跨列错位」时升级为 issue；需要审计所有表头时显式传 -StrictPowerLayout。
            if ($reason -and $script:ActiveProfileName -eq 'hko' -and -not $crossColumnShift -and -not $StrictPowerLayout) {
                $reason = ''
            }
            if ($reason) {
                $first = $degCells[0]; $last = $degCells[$degCells.Count - 1]
                $cellsTxt = (@($degCells | ForEach-Object { "$(ColToLetter $_.Col)$headerRow=$($_.Label)" }) -join '、')
                $powerHeaderIssue = "光度列符号异常：$reason"
                $powerHeaderLocation = "$($ws.Name) / $(ColToLetter $first.Col)${headerRow}:$(ColToLetter $last.Col)${headerRow}"
                $powerHeaderEvidence = $cellsTxt
            }
        }

        # 小计列与明细列是否发生跨列挪位：同一列有“小计无明细”，另一列有“明细无小计”。
        # 小计列与明细列是否发生跨列挪位：同一列有“小计无明细”，另一列有“明细无小计”。
        if ($crossColumnShift) {
                $subColsTxt = (@($subOnly | ForEach-Object { "$(ColToLetter $_)" })) -join '/'
                $detailColsTxt = (@($detailOnly | ForEach-Object { "$(ColToLetter $_)" }) -join '/')
                $subLabels = (@($subOnly | ForEach-Object {
                    $h = if ($hdrLabel.ContainsKey($_)) { "$($hdrLabel[$_])".Trim() } else { '' }
                    "$(ColToLetter $_)（$h）"
                })) -join '、'
                $detailLabels = (@($detailOnly | ForEach-Object {
                    $h = if ($hdrLabel.ContainsKey($_)) { "$($hdrLabel[$_])".Trim() } else { '' }
                    "$(ColToLetter $_)（$h）"
                }) -join '、')
                $subtotalPowerIssue = "小计与明细光度错位：小计有值但明细为空 $subColsTxt；明细有值但小计为空 $detailColsTxt"
                $subtotalPowerLocation = "$($ws.Name) / 小计 $subColsTxt$subRow；明细 $detailColsTxt$($headerRow + 1):$([Math]::Max($headerRow + 1, $subRow - 1))"
                $subtotalPowerEvidence = "小计列：$subLabels；明细列：$detailLabels"
        }
    }

    # 逐列对比：表头度数范围内，每列 SUB 值 vs 矩阵求和（SUB 缺省按 0）
    # 双光矩阵没有「每列小计」这一说，逐格比对放到跨文件阶段做（BASE×ADD 单元格 vs PO）
    $colMismatch = $false
    if (-not $dualMode -and $matrixFound -and $qtyCols.Count -and $subRow -gt 0) {
        if ($mirrorCenterCol -gt 0 -and $mirrorPairs.Count) {
            # 镜像表：成对列合并成一个光度桶——小计取成对列之和，明细也取成对列之和。
            # 2611620：I（小计170/明细105）与 K（小计0/明细65）成对 → 桶 170 vs 170，一致。
            foreach ($p in $mirrorPairs) {
                $ms = 0; $sv = 0
                foreach ($c in @($p.Left, $p.Right)) {
                    $ms += if ($matrixColSum.ContainsKey($c)) { [double]$matrixColSum[$c] } else { 0 }
                    $sv += if ($subCols.ContainsKey($c)) { [double]$subCols[$c] } else { 0 }
                }
                if ([math]::Abs($ms - $sv) -gt 0.0001) { $colMismatch = $true; break }
            }
        } else {
            foreach ($c in $qtyCols.Keys) {
                $ms = if ($matrixColSum.ContainsKey($c)) { $matrixColSum[$c] } else { 0 }
                $sv = if ($subCols.ContainsKey($c)) { $subCols[$c] } else { 0 }
                if ([math]::Abs($ms - $sv) -gt 0.0001) { $colMismatch = $true; break }
            }
        }
    }

    # 决定 sheet 的真实片数：SUB 优先，其次 label，最后 matrixSum
    $eff = if ($subQty -ne $null -and $subQty -gt 0) { $subQty }
           elseif ($labelQty -ne $null -and $labelQty -gt 0) { $labelQty }
           elseif ($matrixFound -and $matrixSum -gt 0) { $matrixSum }
           else { $null }
    # 任何两个值不等 → 说明有人改了数据但没同步
    $vals = @()
    if ($subQty -ne $null) { $vals += $subQty }
    foreach ($lq in $labelQtys) { $vals += $lq }
    if ($matrixFound -and $matrixSum -gt 0) { $vals += $matrixSum }
    $sumMismatch = ($vals.Count -ge 2 -and (@($vals | Sort-Object -Unique).Count -gt 1))
    $mismatch = $colMismatch -or $sumMismatch

    # 返回逐列差异供上层报告：明细说清"哪一列(光度) / 小计多少 / 明细多少 / 哪些格子 / 差多少"
    $colDiffs = @(); $colDiffLocs = @(); $colDiffBriefs = @()
    if ($colMismatch) {
        if ($mirrorCenterCol -gt 0 -and $mirrorPairs.Count) {
            # 镜像表按成对列报差异：把两侧光度相同的一对列当成同一桶
            foreach ($p in $mirrorPairs) {
                $ms = 0; $sv = 0
                foreach ($c in @($p.Left, $p.Right)) {
                    $ms += if ($matrixColSum.ContainsKey($c)) { [double]$matrixColSum[$c] } else { 0 }
                    $sv += if ($subCols.ContainsKey($c)) { [double]$subCols[$c] } else { 0 }
                }
                if ([math]::Abs($ms - $sv) -le 0.0001) { continue }
                $lc = ColToLetter $p.Left; $rc = ColToLetter $p.Right
                $hdrL = if ($hdrLabel.ContainsKey($p.Left)) { "$($hdrLabel[$p.Left])".Trim() } else { '' }
                $pairTxt = "$lc/$rc 列" + $(if ($hdrL) { "（光度 $hdrL 镜像对）" } else { "（镜像对）" })
                $cellsTxt = @()
                foreach ($c in @($p.Left, $p.Right)) {
                    foreach ($t in @($matrixCells[$c])) { $cellsTxt += $t }
                }
                $shown = @($cellsTxt | Select-Object -First 8)
                $cellsDesc = if (-not $shown.Count) { '明细格无片数' } else { ($shown -join '、') + $(if ($cellsTxt.Count -gt 8) { " 等 $($cellsTxt.Count) 格" } else { '' }) }
                $d = $ms - $sv
                $dir = if ($d -gt 0) { "明细多 $d" } else { "明细少 $([math]::Abs($d))" }
                $colDiffs += "$pairTxt：小计 $sv，明细合计 $ms（$cellsDesc），$dir"
                $colDiffLocs += "$pairTxt（小计主要在 $lc$subRow，明细 $lc/$rc 两臂）"
                $colDiffBriefs += "$pairTxt，小计 $sv、明细合计 $ms，差 $([math]::Abs($d))"
            }
        } else {
            foreach ($c in ($qtyCols.Keys | Sort-Object)) {
                $ms = if ($matrixColSum.ContainsKey($c)) { $matrixColSum[$c] } else { 0 }
                $sv = if ($subCols.ContainsKey($c)) { $subCols[$c] } else { 0 }
                if ($ms -eq $sv) { continue }
                $letter = ColToLetter $c
                $hdr = if ($hdrLabel.ContainsKey($c)) { "$($hdrLabel[$c])".Trim() } else { '' }
                $hdrTxt = if ($hdr) { "（光度 $hdr）" } else { '' }
                $cellsAll = if ($matrixCells.ContainsKey($c)) { @($matrixCells[$c]) } else { @() }
                $shown = @($cellsAll | Select-Object -First 8)
                $cellsTxt = if (-not $shown.Count) { '明细格无片数' } else { ($shown -join '、') + $(if ($cellsAll.Count -gt 8) { " 等 $($cellsAll.Count) 格" } else { '' }) }
                $rng = ''
                if ($matrixRows.ContainsKey($c) -and @($matrixRows[$c]).Count) {
                    $rs = @($matrixRows[$c])
                    $rng = if ($rs[0] -eq $rs[$rs.Count - 1]) { "$letter$($rs[0])" } else { "$letter$($rs[0]):$letter$($rs[$rs.Count - 1])" }
                }
                $d = $ms - $sv
                $dir = if ($d -gt 0) { "明细多 $d" } else { "明细少 $([math]::Abs($d))" }
                $colDiffs += "$letter 列$hdrTxt：小计 $letter$subRow 填 $sv，明细合计 $ms（$cellsTxt），$dir"
                $colDiffLocs += "$letter 列$hdrTxt（小计格 $letter$subRow$(if ($rng) { "，明细 $rng" })）"
                $colDiffBriefs += "$letter 列$hdrTxt，小计 $sv、明细合计 $ms，差 $([math]::Abs($d))"
            }
        }
    }
    # 合计层面的不一致（无逐列差异时）：把标签/小计/明细合计三个值都摆出来
    $sumParts = @()
    if ($subQty -ne $null) { $sumParts += "小计 $subQty" }
    foreach ($lq in $labelQtys) { $sumParts += "数量标签 $lq" }
    if ($matrixFound -and $matrixSum -gt 0) { $sumParts += "明细合计 $matrixSum" }
    $sumDiffText = if ($sumMismatch -and $sumParts.Count -ge 2) { '合计对不上：' + ($sumParts -join ' / ') } else { '' }
    [pscustomobject]@{
        Matrix = if ($matrixFound) { $matrixSum } else { $null }
        Label = $labelQty
        Sub = $subQty
        Qty = $eff
        Mismatch = $mismatch
        ColDiffs = ($colDiffs -join '；')
        ColDiffLocs = ($colDiffLocs -join '；')
        ColDiffBriefs = $colDiffBriefs
        SumDiffText = $sumDiffText
        LabelConflict = $labelConflict
        Labels = $labelQtys
        BadCells = $badCells
        RowCapped = ($totalRows -gt 2000)
        Dual = $dualMode
        CellQty = $(if ($dualMode) { $cellQty } else { $null })
        CellLoc = $(if ($dualMode) { $cellLoc } else { $null })
        BaseRows = $(if ($dualMode) { $baseRows } else { $null })
        AddCols = $(if ($dualMode) { $addCols } else { $null })
        PowerHeaderIssue = $powerHeaderIssue
        PowerHeaderLocation = $powerHeaderLocation
        PowerHeaderEvidence = $powerHeaderEvidence
        SubtotalPowerIssue = $subtotalPowerIssue
        SubtotalPowerLocation = $subtotalPowerLocation
        SubtotalPowerEvidence = $subtotalPowerEvidence
        MirrorCenter = $mirrorCenterCol
        MirrorLeftQty = $mirrorLeftQty
        MirrorRightQty = $mirrorRightQty
        MirrorLeftCells = $mirrorLeftCells
        MirrorRightCells = $mirrorRightCells
    }
}

try {
    # ---------- 整理清单（可选）：显式指定每单的 PI/PO/二维表/对照表，绕过文件名与内容猜测 ----------
    # JSON 形如 [{"Order":"OPT-102","PI":"Optimum-102 PI.xls","PO":"DPL OPT-102.xls","Merge":"OPT-102 合并二维表（780）.xls","Mapping":"品名对照.xlsx"}]
    $manifestEntries = @()
    if ($Manifest) {
        if (-not (Test-Path $Manifest)) { throw "Manifest not found: $Manifest" }
        $mj = Get-Content $Manifest -Raw -Encoding UTF8 | ConvertFrom-Json
        # 注意：PowerShell 对数组做成员枚举，$mj.orders 会变成订单号字符串数组，必须先判断是否已是数组
        $manifestEntries = if ($mj -is [System.Array]) { @($mj) } elseif ($mj.orders) { @($mj.orders) } else { @($mj) }
        foreach ($me in $manifestEntries) {
            if ($me.Mapping -and -not $Mapping) {
                $Mapping = if ([System.IO.Path]::IsPathRooted($me.Mapping)) { $me.Mapping } else { Join-Path $Root $me.Mapping }
            }
        }
    }
    # ---------- mapping（按表头签名识别，文件名只作加速） ----------
    if (-not $Mapping) {
        $cands = @(Get-ChildItem $Root -Filter '*.xlsx' -File -Recurse:$Recurse | Where-Object {
            $_.Name -notlike '~$*' -and -not ($_.Name -match $custProfile.roles.PI -or $_.Name -match $custProfile.roles.Merge -or $_.Name -match $custProfile.roles.PO)
        })
        $kwPat = (@($custProfile.mapping.fileKeywords) | ForEach-Object { [regex]::Escape($_) }) -join '|'
        $byName = $cands | Where-Object { $kwPat -and $_.Name -match $kwPat } | Select-Object -First 1
        if ($byName) { $Mapping = $byName.FullName }
        else {
            foreach ($c in $cands) {
                try {
                    $rows = Get-XlsxRows $c.FullName
                    $has1 = @($rows | Where-Object { @($_.Cells.Values | Where-Object { Test-HeaderLike "$_" $custProfile.mapping.section1Headers }).Count -gt 0 }).Count -gt 0
                    $has2 = @($rows | Where-Object { @($_.Cells.Values | Where-Object { Test-HeaderLike "$_" $custProfile.mapping.section2Headers }).Count -gt 0 }).Count -gt 0
                    if ($has1 -and $has2) { $Mapping = $c.FullName; break }
                } catch {}
            }
        }
    }
    # 没有对照表 / 对照表不认识时降级：品名不核，数量与价格照核，并明确标注原因（不再整单报错退出）
    $mappingAvailable = $true
    $mappingNote = ''
    $p1 = @(); $p2 = @(); $mapSheet = ''
    if (-not $Mapping) {
        $mappingAvailable = $false
        $mappingNote = '本目录未提供品名对照表，品名未核对（仅核对数量与价格）'
    } else {
        try {
            $ext = [System.IO.Path]::GetExtension($Mapping).ToLowerInvariant()
            if ($ext -eq '.xls') { $allSheets = @(Get-XlsAllSheets $Mapping) }
            else { $allSheets = @(Get-XlsxAllSheets $Mapping) }
        } catch {
            $mappingAvailable = $false
            $mappingNote = "对照表《$(Split-Path $Mapping -Leaf)》无法解析，品名未核对（仅核对数量与价格）"
        }
    }
    if ($mappingAvailable) {
        $custHdrs = @($custProfile.mapping.section1Headers)
        $invHdrs  = @($custProfile.mapping.section2Headers)
        $compHdrs = @($custProfile.mapping.companyHeaders)
        $compMarkers = @($custProfile.mapping.companyDataMarkers)
        foreach ($sh in $allSheets) {
            # 找表头行：前 25 行内打分选最优行。得分 = 角色数*100 + 精确命中*10 + 包含命中，
            # 精确命中权重高于包含命中 → 笔记行（含「发票」等字的长句）不会盖过真正的表头行。
            # 候选门槛：有 customer 或 invoice 任一即可（UNT 等单列表头），company 列可后接 marker 兜底。
            # 同角色多列时取更具体的列（WP：客户来单品名 col2 优先于 翻单系统品名 col1）。
            $hdrRow = 0; $custCol = 0; $invCol = 0; $compCol = 0
            $bestScore = -1; $bestRow = $null; $bCust = $null; $bInv = $null; $bComp = $null
            foreach ($r in @($sh.Rows)) {
                if ($r.Row -gt 25) { break }
                $best = @{ customer = $null; invoice = $null; company = $null }
                $exactCount = 0; $subCount = 0
                foreach ($k in $r.Cells.Keys) {
                    $m = Get-HeaderMatch "$($r.Cells[$k])" $custHdrs $invHdrs $compHdrs
                    if (-not $m) { continue }
                    if ($m.Exact) { $exactCount++ } else { $subCount++ }
                    $cur = $best[$m.Role]
                    if ($null -eq $cur -or $m.Exact -gt $cur.Exact -or ($m.Exact -eq $cur.Exact -and $m.Idx -lt $cur.Idx) -or ($m.Exact -eq $cur.Exact -and $m.Idx -eq $cur.Idx -and [int]$k -lt $cur.Col)) {
                        $best[$m.Role] = [pscustomobject]@{ Col = [int]$k; Idx = $m.Idx; Exact = $m.Exact }
                    }
                }
                if ($best.customer -or $best.invoice) {
                    $nRoles = (@($best.Values | Where-Object { $_ })).Count
                    $score = $nRoles * 100 + $exactCount * 10 + $subCount
                    if ($score -gt $bestScore) {
                        $bestScore = $score; $bestRow = $r
                        $bCust = $best.customer; $bInv = $best.invoice; $bComp = $best.company
                    }
                }
            }
            if (-not $bestRow) { continue }   # 此 sheet 无识别表头，跳过
            $hdrRow = [int]$bestRow.Row
            if ($bCust) { $custCol = $bCust.Col }
            if ($bInv)  { $invCol  = $bInv.Col }
            if ($bComp) { $compCol = $bComp.Col }
            # company 列兜底：表头无公司列时，按数据内容（￠/基片/模块…）统计命中最多的列
            if (-not $compCol) {
                $hit = @{}
                foreach ($r in @($sh.Rows)) {
                    if ($r.Row -le $hdrRow) { continue }
                    foreach ($k in $r.Cells.Keys) {
                        $v = "$($r.Cells[$k])"
                        foreach ($mk in $compMarkers) { if ($mk -and $v -like "*$mk*") { $hit[[int]$k] = ($hit[[int]$k] + 1); break } }
                    }
                }
                if ($hit.Count) { $compCol = [int](($hit.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 1).Name) }
            }
            if (-not $compCol) { continue }   # 仍无公司列，跳过此 sheet
            if (-not $mapSheet) { $mapSheet = $sh.Name }
            $compColL = ColToLetter $compCol
            foreach ($r in @($sh.Rows)) {
                if ($r.Row -le $hdrRow) { continue }
                $comp = $r.Cells[$compCol]; if (-not $comp) { continue }
                $compVal = "$comp".Trim()
                $custVal = if ($custCol) { "$($r.Cells[$custCol])".Trim() } else { '' }
                $invVal  = if ($invCol)  { "$($r.Cells[$invCol])".Trim()  } else { '' }
                if ($custVal) {
                    foreach ($cl in @($custVal -split "[\r\n]+")) {
                        $cl = "$cl".Trim(); if (-not $cl) { continue }
                        $pairIdx = $compCol + 1
                        $p1 += [pscustomobject]@{
                            Customer = $cl; Company = $compVal; Remark = ''
                            PairRaw = $r.Cells[$pairIdx]; PieceRaw = $null; Package = $null
                            Row = $r.Row; CompanyCol = $compColL; Sheet = $sh.Name
                        }
                    }
                }
                # p2：优先发票列；无发票列时用客户列兜底（HLIN/MPG 等无发票列的对照表）
                # 单元格内换行的多个品名要拆成多条分别匹配（对照表常见：一格写 75mm / 65mm 两个写法）
                $invSrc = if ($invCol) { $invVal } else { $custVal }
                $invSrcCol = if ($invCol) { $invCol } else { $custCol }
                if ($invSrc) {
                    $invColL = ColToLetter $invSrcCol
                    foreach ($il in @("$invSrc" -split "[\r\n]+")) {
                        $il = "$il".Trim(); if (-not $il) { continue }
                        $p2 += [pscustomobject]@{
                            Invoice = $il; Company = $compVal; Row = $r.Row
                            InvoiceCol = $invColL; CompanyCol = $compColL; Sheet = $sh.Name
                        }
                    }
                }
            }
        }
        if ($p1.Count -eq 0 -and $p2.Count -eq 0) {
            $mappingAvailable = $false
            $mappingNote = "对照表《$(Split-Path $Mapping -Leaf)》未识别出可解析的表头列，品名未核对（仅核对数量与价格）"
        }
    }
    $mappingKind = if ($mappingAvailable) { 'section' } elseif ($U8Mapping) { 'u8' } else { 'none' }

    # ---------- U8 客户存货分类对照（5 列：客户编码/客户名称/描述/存货编码/存货名称） ----------
    # 结构规整、覆盖最广：按「客户编码 + 描述」取公司存货名称，作为品名映射源（PI 侧也用同一份）
    if ($mappingKind -eq 'u8') {
        try {
            $u8Path = if ([System.IO.Path]::IsPathRooted($U8Mapping)) { $U8Mapping } else { Join-Path $Root $U8Mapping }
            if (-not (Test-Path $u8Path)) { throw "文件不存在：$u8Path" }
            $uRows = Get-XlsxRows $u8Path
            $mapSheet = Get-FirstSheetName $u8Path
            $hr = 0; $cCode = 1; $cDesc = 3; $cName = 5
            foreach ($r in $uRows) {
                $hc = 0; $hd = 0; $hn = 0
                foreach ($k in $r.Cells.Keys) {
                    $v = "$($r.Cells[$k])"
                    if ($v -like '*客户编码*') { $hc = [int]$k }
                    elseif ($v -like '*存货名称*') { $hn = [int]$k }
                    elseif ($v -like '*描述*') { $hd = [int]$k }
                }
                if ($hc -and $hd -and $hn) { $hr = [int]$r.Row; $cCode = $hc; $cDesc = $hd; $cName = $hn; break }
            }
            if (-not $hr) { throw '未找到「客户编码 / 描述 / 存货名称」表头' }
            $codeKeys = @($CustomerCode -split '[,;/\s]+' | Where-Object { $_ })
            foreach ($r in $uRows) {
                if ($r.Row -le $hr) { continue }
                $code = "$($r.Cells[$cCode])".Trim()
                $desc = "$($r.Cells[$cDesc])".Trim()
                $name = "$($r.Cells[$cName])".Trim()
                if (-not $desc -or -not $name -or $name -eq 'NULL') { continue }
                if ($codeKeys.Count) {
                    $hit = $false
                    foreach ($k in $codeKeys) { if ($code -eq $k -or $code.StartsWith($k)) { $hit = $true; break } }
                    if (-not $hit) { continue }
                }
                $p1 += [pscustomobject]@{
                    Customer = $desc; Company = $name; Remark = $code
                    PairRaw = $null; PieceRaw = $null; Package = $null
                    Row = $r.Row; CompanyCol = (ColToLetter $cName)
                }
                $p2 += [pscustomobject]@{ Invoice = $desc; Company = $name; Row = $r.Row
                    InvoiceCol = (ColToLetter $cDesc); CompanyCol = (ColToLetter $cName) }
            }
            if ($p1.Count) {
                $mappingAvailable = $true
                $Mapping = $u8Path
                $mappingNote = "品名映射源：U8 客户存货分类对照（$($codeKeys -join '/')，$($p1.Count) 条）"
            } else {
                $mappingNote = "U8 对照表未找到客户编码 $($codeKeys -join '/') 的记录，品名未核对（仅核对数量与价格）"
            }
        } catch {
            $mappingAvailable = $false
            $mappingNote = "U8 对照表读取失败（$($_.Exception.Message)），品名未核对（仅核对数量与价格）"
        }
    }

    # ---------- helpers ----------
    function Num([string]$s) {
        if (-not $s) { return $null }
        $m = [regex]::Match($s, '\d+(\.\d+)?'); if ($m.Success) { [double]$m.Value } else { $null }
    }
    # 对照表定位片段（含工作表）：多 sheet 对照表需精确到行所在 sheet；U8 等无 Sheet 字段时回退 $mapSheet
    function Map-Loc($row, [string]$col) {
        if (-not $row) { return '' }
        $sh = if ($row.Sheet) { "$($row.Sheet)" } else { $mapSheet }
        $colPart = if ($col) { " $col 列" } else { '' }
        "对照表[$sh]第 $($row.Row) 行$colPart"
    }
    # 数值归一：先按不变区域性（不含千分位）解析；失败再处理千分位/小数逗号
    # 注意不能用 NumberStyles.Any：它会把西语小数 2,50 误判为 250
    function Convert-Num([string]$s) {
        if ($null -eq $s) { return $null }
        $t = "$s".Trim()
        if (-not $t) { return $null }
        $n = 0.0
        $inv = [System.Globalization.CultureInfo]::InvariantCulture
        $flt = [System.Globalization.NumberStyles]::Float
        if ([double]::TryParse($t, $flt, $inv, [ref]$n)) { return $n }
        # 西语：千分位点 + 小数逗号，例 1.234,56 → 1234.56
        if ($t -match '^[-+]?\d{1,3}(?:\.\d{3})+(?:,\d{1,2})?$') {
            $t2 = ($t -replace '\.', '') -replace ',', '.'
            if ([double]::TryParse($t2, $flt, $inv, [ref]$n)) { return $n }
        }
        # 国际千分位（无小数），例 1,200 → 1200
        if ($t -match '^[-+]?\d{1,3}(?:,\d{3})+$') {
            $t2 = $t -replace ',', ''
            if ([double]::TryParse($t2, $flt, $inv, [ref]$n)) { return $n }
        }
        # 美式：千分位逗号 + 小数点，例 1,234.56 → 1234.56
        if ($t -match '^[-+]?\d{1,3}(?:,\d{3})+(?:\.\d+)?$') {
            $t2 = $t -replace ',', ''
            if ([double]::TryParse($t2, $flt, $inv, [ref]$n)) { return $n }
        }
        # 逗号小数（1–2 位），例 2,50 → 2.5
        if ($t -match '^[-+]?\d+,\d{1,2}$') {
            $t2 = $t -replace ',', '.'
            if ([double]::TryParse($t2, $flt, $inv, [ref]$n)) { return $n }
        }
        return $null
    }
    # 品名里的西语小数逗号归一：1,56 → 1.56、+2,50 → +2.50；千分位 1,200 保持不动（3 位数字不转）
    function Norm-CommaDec([string]$s) {
        if (-not $s) { return $s }
        [regex]::Replace($s, '(\d),(\d{1,2})(?!\d)', '$1.$2')
    }
    function Norm([string]$s) {
        if (-not $s) { return '' }
        $t = $s.ToLower() -replace '[\s\u00a0]','' -replace '[（）()]','' -replace 'mm','' -replace '￠','' -replace '[_/\\-]',''
        $t
    }
    function MatchKey([string]$s) {
        if (-not $s) { return '' }
        $s = Norm-CommaDec $s
        $t = $s.ToLower() -replace '[\s\u00a0]','' -replace '￠','' -replace 'mm','' -replace '[（）()]',''
        $nums = [regex]::Matches($t, '\d+(?:\.\d+)?') | ForEach-Object { [double]$_.Value } | Sort-Object -Unique
        $letters = ($t -replace '[^a-z]','')
        "$($nums -join ',')|$letters"
    }
    function TokenSet([string]$s) {
        if (-not $s) { return @() }
        $s = Norm-CommaDec $s
        $t = $s.ToLower() -replace '[^a-z0-9.+]+',' '
        $stop = @('finished','lens','lenses','vision','single','the','and','mm','lens')
        $tokens = $t -split ' ' | Where-Object { $_ -and $stop -notcontains $_ }
        $tokens | ForEach-Object { if ($_ -match '^\d+(\.\d+)?$') { ([double]$_).ToString() } else { $_ } } | Sort-Object -Unique
    }
    function Sim([string]$a, [string]$b) {
        # 注意：PowerShell 变量名不区分大小写，绝不能把结果写回 $A/$B（会命中 [string]$a/$b 的类型约束）
        $setA = @(TokenSet $a); $setB = @(TokenSet $b)
        if (-not $setA.Count -or -not $setB.Count) { return 0 }
        $inter = @($setA | Where-Object { $setB -contains $_ }).Count
        $union = @($setA + $setB | Sort-Object -Unique).Count
        if ($union -eq 0) { return 0 }
        [math]::Round($inter / $union, 2)
    }

    # ---------- 品名分级匹配（只在原有「精确 / 归一化 / 近似≥0.7」全部失败后才启用）----------
    # 目的：把「未收录」里真正能对上的写法差异救回来，同时不改动任何已经匹配上的行（HKO 回归因此零差异）
    $script:sigCache = @{}
    function Get-SigC([string]$s) {
        if (-not $s) { return $null }
        if ($script:sigCache.ContainsKey($s)) { return $script:sigCache[$s] }
        $sg = ProductSig $s
        $script:sigCache[$s] = $sg
        $sg
    }
    $script:looseThreshold = 0.55
    if ($custProfile.mapping -and $custProfile.mapping.fallbackThreshold) {
        try { $script:looseThreshold = [double]$custProfile.mapping.fallbackThreshold } catch {}
    }
    # 别名归一：把各语区/各客户的常见缩写、折射率写法、直径写法压成同一个 token 串（仅兜底层使用）
    function Get-AliasKey([string]$s) {
        if (-not $s) { return '' }
        $t = Norm-CommaDec $s
        $t = $t.ToLower() -replace '[（）()]', ' ' -replace '[-_/\\]', ' ' -replace '￠', ' '
        $t = $t -replace '(?<![\d.])1\.499(?![\d])', '1.50'
        $t = $t -replace '(?<![\d.])1\.49(?![\d])', '1.50'
        $t = [regex]::Replace($t, '\bd\s*(\d{2})\b', ' $1 ')
        $t = [regex]::Replace($t, '(\d{2})\s*(?:mm|毫米)', '$1')
        $t = [regex]::Replace($t, '\b(?:super\s*hmc|shmc|hard\s*multi(?:\s*coating)?|hmc)\b', 'hmc')
        $t = [regex]::Replace($t, '\b(?:sh[\s-]*ht|super\s*ht|super\s*hard\s*ht)\b', 'shht')
        $t = [regex]::Replace($t, '\b(?:uncoated|unc)\b', 'uc')
        $t = [regex]::Replace($t, '\b(?:hard\s*coat(?:ing)?|hc)\b', 'hc')
        $t = [regex]::Replace($t, 'uv\s*\+*\s*400|uv\s*\+\+', 'uv400')
        $t = [regex]::Replace($t, '\b(?:semi[\s-]*finished|sf)\b', 'sf')
        $t = [regex]::Replace($t, '\b(?:finished|finish|fs)\b', 'finished')
        ($t -replace '[^a-z0-9.]+', ' ').Trim() -replace '\s+', ' '
    }
    # 扩展签名：把各客户/各语区的英文缩写先还原成词表能识别的写法，再算签名；UC 视同未写膜层
    # 只在兜底层使用，不参与既有判定（因此不会改变已经匹配上的行）
    function Get-LooseSig([string]$s) {
        if (-not $s) { return $null }
        $t = $s
        $t = [regex]::Replace($t, '\bFASV\b', 'Aspheric Single Vision', 'IgnoreCase')
        $t = [regex]::Replace($t, '\bFSV\b', 'Single Vision', 'IgnoreCase')
        $t = [regex]::Replace($t, '\bFAS\b', 'Aspheric Single Vision', 'IgnoreCase')
        $t = [regex]::Replace($t, '\bSFSV\b', 'Single Vision', 'IgnoreCase')
        $t = [regex]::Replace($t, '\bPSH[\s-]*HT\b', 'SH-HT', 'IgnoreCase')
        $t = [regex]::Replace($t, '\bLenticular\b', '白内障', 'IgnoreCase')
        $t = $t -replace '白内障[球模模块片]*', '白内障'
        $t = [regex]::Replace($t, '\bExecutive\b', '一线双光', 'IgnoreCase')
        $t = [regex]::Replace($t, '\bHivex\b', '双光', 'IgnoreCase')
        $sig = ProductSig $t
        if ($sig) {
            $p = $sig -split '\|'
            if ($p.Count -ge 3) {
                $coats = @(($p[2] -split '\+') | Where-Object { $_ -and $_ -ne 'UC' } | Sort-Object -Unique)
                $p[2] = ($coats -join '+')
                $sig = ($p -join '|')
            }
        }
        $sig
    }
    # 去掉行尾「光度/范围」噪声（+-、--、-1.25、+2.50 等），只用于兜底层的「同一产品」判定
    function Norm-StripPower([string]$s) {
        if (-not $s) { return '' }
        $t = $s.ToLower() -replace '\s+', ' '
        $t = $t -replace '\s*(?:\+-|--|-\+|\+\s*-)\s*$', ''
        $t = $t -replace '\s*(?:[-+]\d+(?:\.\d+)?\s*)+$', ''
        $t = $t -replace '[^\p{L}\p{N}.]+', ' '
        ($t -replace '\s+', ' ').Trim()
    }
    # 签名是否「够实」：折射率 + 产品类型都必须识别出来，否则两串都空也可能相等，会误判同一产品
    function Test-SigUsable([string]$sig) {
        if (-not $sig) { return $false }
        $p = $sig -split '\|'
        if ($p.Count -lt 5) { return $false }
        return [bool]($p[0] -and $p[1])
    }
    # 兜底匹配：候选池里按 归一化相等 > 别名归一化 > 扩展签名5段 > 原签名5段 > 签名4段 > 相似度 排序，取最高
    function Find-MapLoose([string]$desc, $pool, [string]$prop) {
        if (-not $desc) { return $null }
        $list = @($pool)
        if (-not $list.Count) { return $null }
        $dkey = MatchKey $desc
        $dk = Get-AliasKey $desc
        $dpw = Norm-StripPower $desc
        $dsig = Get-SigC $desc
        $dlsig = Get-LooseSig $desc
        $ds4 = Sig4 $dsig
        $cands = @()
        foreach ($c in $list) {
            $v = "$($c.$prop)".Trim()
            if (-not $v) { continue }
            $mkEq = [bool]($dkey -and (MatchKey $v) -eq $dkey)
            $ck = Get-AliasKey $v
            $aliasEq = [bool]($dk -and $ck -and $dk -eq $ck)
            $pwEq = [bool]($dpw -and (Norm-StripPower $v) -eq $dpw)
            $clsig = Get-LooseSig $v
            $lsigOk = (Test-SigUsable $dlsig) -and (Test-SigUsable $clsig)
            $lsigEq = [bool]($lsigOk -and $clsig -eq $dlsig)
            $lsig4Eq = [bool]($lsigOk -and (Sig4 $clsig) -eq (Sig4 $dlsig))
            $sim = Sim $v $desc
            if (-not ($mkEq -or $aliasEq -or $pwEq -or $lsigEq -or $lsig4Eq -or $sim -ge $script:looseThreshold)) { continue }
            $rank = if ($mkEq) { 7 } elseif ($aliasEq) { 6 } elseif ($pwEq) { 5 } elseif ($lsigEq) { 4 } elseif ($lsig4Eq) { 2 } else { 1 }
            $cands += [pscustomobject]@{ Rec = $c; Rank = $rank; Sim = $sim; Value = $v }
        }
        if (-not $cands.Count) { return $null }
        $top = @($cands | Sort-Object -Property @{ Expression = 'Rank'; Descending = $true }, @{ Expression = 'Sim'; Descending = $true })
        $pick = $top[0]
        $method = switch ($pick.Rank) {
            7 { '归一化' }
            6 { '别名归一化' }
            5 { '去光度段一致' }
            4 { '签名一致(扩展)' }
            3 { '签名一致' }
            2 { '签名一致(缺直径)' }
            default { "近似($($pick.Sim))" }
        }
        [pscustomobject]@{ Rec = $pick.Rec; Method = $method; Score = $pick.Sim; Rank = $pick.Rank; Matched = $pick.Value; Candidates = @($top | Select-Object -First 3) }
    }

    # 直径提取：标记符（￠/Ø/直径/diam…）+ mm 两种写法，只认 40–90mm 的合理值
    function Get-Diameters([string]$s) {
        $out = @()
        foreach ($dm in [regex]::Matches($s, '(?<![\d.])([0-9]{2}(?:\s*[/、,]\s*[0-9]{2})*)\s*(?:mm|MM)')) {
            foreach ($p in ($dm.Groups[1].Value -split '[/、,]')) { if ($p.Trim()) { $out += ([double]$p.Trim()).ToString('0') } }
        }
        $markers = ($DiaMarkers | ForEach-Object { [regex]::Escape($_) }) -join '|'
        if ($markers) {
            foreach ($dm in [regex]::Matches($s, "(?:$markers)\s*[:：]?\s*([0-9]{2}(?:\s*[/、,]\s*[0-9]{2})*)")) {
                foreach ($p in ($dm.Groups[1].Value -split '[/、,]')) { if ($p.Trim()) { $out += ([double]$p.Trim()).ToString('0') } }
            }
        }
        @($out | Where-Object { [double]$_ -ge 40 -and [double]$_ -le 90 } | Sort-Object -Unique)
    }
    # 词表驱动的品名签名：不同公司的写法最终归一成 折射率|产品类型|膜层|材质码|直径
    function ProductSig([string]$s) {
        if (-not $s) { return $null }
        $sn = Norm-CommaDec $s   # 西语 1,56 → 1.56；直径提取仍用原始 $s（逗号可能是直径分隔）
        $idx = ''
        $m = [regex]::Match($sn, $custProfile.product.indexPattern)
        if ($m.Success) { $idx = ([double]$m.Value).ToString('0.00') }
        $core = ''
        foreach ($p in $StylePats) { if ([regex]::IsMatch($sn, $p.Pattern, 'IgnoreCase')) { $core = $p.Code; break } }
        $coats = @()
        foreach ($p in $CoatPats) { if ([regex]::IsMatch($sn, $p.Pattern, 'IgnoreCase')) { $coats += $p.Code } }
        $mats = @()
        foreach ($p in $MatPats) {
            if ($p.Code -like '*{n}*') {
                foreach ($mm in [regex]::Matches($sn, $p.Pattern, 'IgnoreCase')) { $mats += ($p.Code -replace '\{n\}', $mm.Groups[1].Value) }
            } elseif ([regex]::IsMatch($sn, $p.Pattern, 'IgnoreCase')) { $mats += $p.Code }
        }
        $style = $core
        $dias = @(Get-Diameters $s)
        "$idx|$style|$(($coats | Sort-Object -Unique) -join '+')|$(($mats | Sort-Object -Unique) -join '+')|$(($dias | Sort-Object -Unique) -join '+')"
    }
    # 判断一个格子是否像产品名（品名自洽校验用，避免写死「￠/mm/基片」）
    function Test-ProductLike([string]$s) {
        if (-not $s) { return $false }
        $sn = Norm-CommaDec $s
        if ([regex]::IsMatch($sn, $custProfile.product.indexPattern)) { return $true }
        if (@(Get-Diameters $s).Count) { return $true }
        foreach ($p in $StylePats) { if ([regex]::IsMatch($sn, $p.Pattern, 'IgnoreCase')) { return $true } }
        foreach ($p in $MatPats) { if ([regex]::IsMatch($sn, $p.Pattern, 'IgnoreCase')) { return $true } }
        return $false
    }
    # 取签名段：0 索引 / 1 产品类型 / 2 膜层 / 3 材质码 / 4 直径
    function SigPart([string]$sig, [int]$i) {
        if (-not $sig) { return '' }
        $p = $sig -split '\|'
        if ($p.Count -gt $i) { return $p[$i] }
        ''
    }
    # 前 4 段（不含直径）：跨单据比对用，避免 PI 少写一个直径就误报
    function Sig4([string]$sig) {
        if (-not $sig) { return '' }
        $p = $sig -split '\|'
        if ($p.Count -ge 4) { return (($p[0..3]) -join '|') }
        $sig
    }
    # 两签名的人话差异，如「折射率「1.56」→「1.74」，直径「65/70/75」→「65/70/78」」
    function SigDiffText([string]$a, [string]$b) {
        $names = @('折射率','产品类型','膜层','材质码','直径')
        $out = @()
        for ($i = 0; $i -le 4; $i++) {
            $va = SigPart $a $i; $vb = SigPart $b $i
            if ($va -ne $vb) {
                $ta = if ($va) { $va -replace '\+','/' } else { '未写' }
                $tb = if ($vb) { $vb -replace '\+','/' } else { '未写' }
                $out += "$($names[$i])「$ta」→「$tb」"
            }
        }
        $out -join '，'
    }
    # 去掉已识别词/数字后剩下的文字，用于“签名相同但原文用词不同”的兜底提示
    function ResidualText([string]$s) {
        if (-not $s) { return '' }
        $t = $s -replace '\d+(\.\d+)?', ' '
        foreach ($w in $IgnoreWords) { if ($w) { $t = $t -replace [regex]::Escape($w), ' ' } }
        ($t -replace '[^\p{IsCJKUnifiedIdeographs}A-Za-z]', '').Trim()
    }

    function Get-OrderId([string]$name) {
        $m = [regex]::Match($name, $OrderPattern)
        if ($m.Success) { return $m.Value.ToUpperInvariant() }
        $null
    }
    function Get-RoleByName([string]$name) {
        if ($name -match $custProfile.roles.PI) { return 'PI' }
        if ($name -match $custProfile.roles.Merge) { return 'Merge' }
        if ($name -match $custProfile.roles.PO) { return 'PO' }
        $null
    }
    # 内容特征（不同客户的单据标题不同，规则放在 profile.contentSignals）
    function Test-ContentSignal([string]$text, $keywords) {
        foreach ($k in @($keywords)) { if ($k -and $text -match [regex]::Escape($k)) { return $true } }
        $false
    }
    # 文件名信息不足时，读内容判定角色/订单号/客户名（xlsx 走 XML，xls 走 COM）
    function Probe-File($file) {
        $role = $null; $order = $null; $customer = $null
        if ($file.Extension -notin @('.xls', '.xlsx', '.xlsm')) { return [pscustomobject]@{ Role = $null; Order = $null; Customer = $null } }
        if ($file.Extension -eq '.xlsx' -or $file.Extension -eq '.xlsm') {
            try {
                $rows = Get-XlsxRows $file.FullName
                $all = ($rows | ForEach-Object { (@($_.Cells.Values) -join '|') }) -join "`n"
                if (Test-ContentSignal $all $custProfile.contentSignals.Merge) { $role = 'Merge' }
                elseif (Test-ContentSignal $all $custProfile.contentSignals.PO) { $role = 'PO' }
                elseif (Test-ContentSignal $all $custProfile.contentSignals.PI) { $role = 'PI' }
                $m = [regex]::Match($all, $OrderPattern); if ($m.Success) { $order = $m.Value.ToUpperInvariant() }
                $custLabels = ($custProfile.labels.customer | ForEach-Object { [regex]::Escape($_) }) -join '|'
                $cm = [regex]::Match($all, "(?:$custLabels)\s*[:：]?\s*([^\|\r\n]+)"); if ($cm.Success) { $customer = $cm.Groups[1].Value.Trim() }
            } catch {}
        } else {
            try {
                $wb = Open-Wb $file.FullName
                try {
                    $mx = Get-SheetMatrix $wb.Worksheets.Item(1) 30
                    $all = ($mx | ForEach-Object { $_ -join '|' }) -join "`n"
                    if (Test-ContentSignal $all $custProfile.contentSignals.Merge) { $role = 'Merge' }
                    elseif (Test-ContentSignal $all $custProfile.contentSignals.PO) { $role = 'PO' }
                    elseif (Test-ContentSignal $all $custProfile.contentSignals.PI) { $role = 'PI' }
                    $m = [regex]::Match($all, $OrderPattern); if ($m.Success) { $order = $m.Value.ToUpperInvariant() }
                    $custPat = (@($custProfile.labels.customer) | ForEach-Object { [regex]::Escape($_) }) -join '|'
                    $v = Get-AfterAnyLabel ($mx | Where-Object { ($_ -join '|') -match $custPat } | Select-Object -First 1) @($custProfile.labels.customer)
                    if ($v) { $customer = $v }
                } finally { $wb.Close($false) }
            } catch {}
        }
        [pscustomobject]@{ Role = $role; Order = $order; Customer = $customer }
    }

    # 读 PI：走 Excel COM，确保公式（行金额、总计）已重算；整块 Value2 读取，避免逐格往返
    function Read-PiSheet([string]$path) {
        $out = [pscustomobject]@{ Date = ''; Sheet = ''; DescCol = 'A'; Lines = @(); Adjustments = @(); TotalQty = $null; TotalAmount = $null }
        $wb = Open-Wb $path
        try {
            $ws = $wb.Worksheets.Item(1)
            $out.Sheet = $ws.Name
            $ur = $ws.UsedRange
            $rows = [Math]::Min($ur.Rows.Count, 80); $cols = [Math]::Min($ur.Columns.Count, 12)
            if ($rows -lt 1 -or $cols -lt 1) { return $out }
            $vals = $ws.Range($ws.Cells.Item(1,1), $ws.Cells.Item($rows,$cols)).Value2
            $scalar = ($rows -eq 1 -and $cols -eq 1)
            $descCol = 1; $qtyCol = 2; $priceCol = 3; $amtCol = 4; $headerRow = 0
            for ($r = 1; $r -le $rows; $r++) {
                $hasD = $false; $hasQ = $false; $hasP = $false
                for ($c = 1; $c -le $cols; $c++) {
                    $t = "$(Get-BulkValue $vals $r $c $scalar)".Trim()
                    if ($t -match '^Description') { $descCol = $c; $hasD = $true }
                    elseif ($t -match '^Quantity') { $qtyCol = $c; $hasQ = $true }
                    elseif ($t -match '^Unit\s*Price') { $priceCol = $c; $hasP = $true }
                    elseif ($t -match '^(Total\s*Amount|Amount)') { $amtCol = $c }
                    if ($t -match '^Date\s*[:：]\s*(.+)$') { $out.Date = $Matches[1].Trim() }
                    elseif ($t -match '^Date\s*[:：]?\s*$' -and $c -lt $cols) {
                        $dv = Get-BulkValue $vals $r ($c + 1) $scalar
                        if ($dv -is [double] -or $dv -is [int]) { $out.Date = ([datetime]'1899-12-30').AddDays([double]$dv).ToString('yyyy-MM-dd') }
                    }
                }
                if ($hasD -and $hasQ -and $hasP -and -not $headerRow) { $headerRow = $r }
            }
            $out.DescCol = ColToLetter $descCol
            $lines = @(); $adjustments = @()
            for ($r = $headerRow + 1; $r -le $rows; $r++) {
                $d = "$(Get-BulkValue $vals $r $descCol $scalar)".Trim()
                $qv = Get-BulkValue $vals $r $qtyCol $scalar
                $pv = Get-BulkValue $vals $r $priceCol $scalar
                $av = Get-BulkValue $vals $r $amtCol $scalar
                $q = if ($qv -is [double] -or $qv -is [int] -or $qv -is [long]) { [double]$qv } else { Convert-Num "$qv" }
                $p = if ($pv -is [double] -or $pv -is [int] -or $pv -is [long]) { [double]$pv } else { Convert-Num "$pv" }
                $a = if ($av -is [double] -or $av -is [int] -or $av -is [long]) { [double]$av } else { Convert-Num "$av" }
                if ($d -match '^(Total|总\s*计)') {
                    if ($null -ne $q) { $out.TotalQty = [double]$q }
                    if ($null -ne $a) { $out.TotalAmount = [double]$a }
                    break
                }
                if ($d -and $null -ne $q -and $null -ne $p) {
                    $lines += [pscustomobject]@{ Desc = $d; Qty = [double]$q; Price = $p; Amount = $a; Calc = [math]::Round($q * $p, 2); Row = $r }
                    continue
                }
                # 发票折扣/运费/税等调整行：没有数量与单价，但有具体金额。
                # Total 行已在上方 break；这里只收非 Total 的调整行，金额直接作为权威值参与总额勾稽。
                if ($d -and $null -eq $q -and $null -eq $p -and $null -ne $a) {
                    $adjustments += [pscustomobject]@{
                        Desc = $d
                        Amount = [double]$a
                        Row = $r
                        Cell = "$(ColToLetter $amtCol)$r"
                    }
                }
            }
            $out.Lines = $lines
            $out.Adjustments = $adjustments
            # MPG 等模板：Description 列放的是整段说明/订单号，真正品名在另一列的 Product / Item 表头下
            if ($lines.Count -ge 2) {
                $uniq = @($lines | ForEach-Object { $_.Desc } | Select-Object -Unique)
                $allNumeric = @($uniq | Where-Object { $_ -notmatch '^[\d\s.,-]+$' }).Count -eq 0
                if ($allNumeric -or $uniq.Count -le 1) {
                    $prodCol = 0
                    for ($r = [Math]::Max(1, $headerRow); $r -le [Math]::Min($rows, $headerRow + 6); $r++) {
                        for ($c = 1; $c -le $cols; $c++) {
                            $t = "$(Get-BulkValue $vals $r $c $scalar)".Trim()
                            if ($t -match '^(product|item|model|品名|商品|产品)$') { $prodCol = $c; break }
                        }
                        if ($prodCol) { break }
                    }
                    if ($prodCol) {
                        foreach ($ln in $lines) {
                            $d2 = "$(Get-BulkValue $vals $ln.Row $prodCol $scalar)".Trim()
                            if ($d2) { $ln.Desc = $d2 }
                        }
                        $out.DescCol = ColToLetter $prodCol
                    }
                }
            }
        } finally { $wb.Close($false) }
        $out
    }

    # ---------- file index（订单号/角色都不写死） ----------
    $files = @()
    $orders = @{}
    $fileMeta = @{}
    if ($manifestEntries.Count) {
        # 整理清单模式：角色完全按清单，不做文件名/内容猜测
        $seen = @{}
        foreach ($me in $manifestEntries) {
            $o = "$($me.Order)".Trim().ToUpperInvariant()
            if (-not $o) { continue }
            if (-not $orders.ContainsKey($o)) { $orders[$o] = [pscustomobject]@{ Order=$o; PI=$null; PO=$null; POFiles=@(); Merge=$null; Customer=$null; PoKey=$null; PIDeclared=$false } }
            if ($me.Customer) { $orders[$o].Customer = "$($me.Customer)" }
            if ($me.PoKey) { $orders[$o].PoKey = "$($me.PoKey)".Trim() }
            # 清单里写过 PI 字段（哪怕文件暂时找不到）→ 本单应当有 PI；没写 = 本单本来就不该有 PI
            if ("$($me.PI)".Trim()) { $orders[$o].PIDeclared = $true }
            # PO 允许写成数组：一个订单多份 PO（如 VSA-071 的 6 份原始 CSV），数量合并求和
            foreach ($p in @($me.PO)) {
                if (-not $p) { continue }
                $full = try { [System.IO.Path]::GetFullPath($(if ([System.IO.Path]::IsPathRooted($p)) { $p } else { Join-Path $Root $p })) } catch { '' }
                if (-not $full -or -not (Test-Path -LiteralPath $full)) { continue }
                if (-not $seen.ContainsKey($full)) { $seen[$full] = $true; $files += Get-Item -LiteralPath $full }
                $fileMeta[$full] = [pscustomobject]@{ Order=$o; Role='PO' }
                $orders[$o].POFiles = @(@($orders[$o].POFiles) + $full | Where-Object { $_ })
                if (-not $orders[$o].PO) { $orders[$o].PO = $full }
            }
            foreach ($role in @('PI', 'Merge')) {
                $p = $me.$role
                if (-not $p) { continue }
                $full = try { [System.IO.Path]::GetFullPath($(if ([System.IO.Path]::IsPathRooted($p)) { $p } else { Join-Path $Root $p })) } catch { '' }
                if (-not $full -or -not (Test-Path -LiteralPath $full)) { continue }
                if (-not $seen.ContainsKey($full)) { $seen[$full] = $true; $files += Get-Item -LiteralPath $full }
                $fileMeta[$full] = [pscustomobject]@{ Order=$o; Role=$role }
                $orders[$o].$role = $full
            }
        }
    } else {
        $files = @(Get-ChildItem $Root -File -Recurse:$Recurse | Where-Object { $_.Name -notlike '~$*' -and $_.Extension -in @('.xls', '.xlsx', '.xlsm') })
        foreach ($f in $files) {
            $o = Get-OrderId $f.Name
            $role = Get-RoleByName $f.Name
            if (-not $o -or -not $role) {
                $p = Probe-File $f
                if (-not $o) { $o = $p.Order }
                if (-not $role) { $role = $p.Role }
            }
            if (-not $o -or -not $role) { continue }
            $fileMeta[$f.FullName] = [pscustomobject]@{ Order=$o; Role=$role }
            if (-not $orders.ContainsKey($o)) { $orders[$o] = [pscustomobject]@{ Order=$o; PI=$null; PO=$null; POFiles=@(); Merge=$null; Customer=$null; PoKey=$null; PIDeclared=$false } }
            if ($role -eq 'PI') { $orders[$o].PI = $f.FullName; $orders[$o].PIDeclared = $true }
            elseif ($role -eq 'PO') { $orders[$o].PO = $f.FullName; $orders[$o].POFiles = @($f.FullName) }
            elseif ($role -eq 'Merge') { $orders[$o].Merge = $f.FullName }
        }
    }

    $results = @(); $issues = @(); $pending = @(); $total = 0.0; $diagRows = @()
    $manifestMode = ($manifestEntries.Count -gt 0)
    foreach ($o in ($orders.Keys | Sort-Object)) {
        $e = $orders[$o]
        # 缺 PI 豁免（业务口径：「里面没有 PI 就不用核对 PI」）：
        # 清单模式下一单没写 PI 字段 = 本单本来就不出 PI → 不报文件缺失，价格记「未核对（本单无 PI）」。
        # 只对 PI 生效：PO / 二维表缺失照报；清单里写了 PI 但文件找不到，仍算缺件。
        $piExempt = $manifestMode -and (-not $e.PI) -and (-not $e.PIDeclared)
        $missRoles = @()
        if (-not $e.PO) { $missRoles += 'PO' }
        if (-not $e.PI -and -not $piExempt) { $missRoles += 'PI' }
        if (-not $e.Merge) { $missRoles += '二维表' }
        if ($missRoles.Count) {
            $existing = @($fileMeta.Keys | Where-Object { $fileMeta[$_].Order -eq $o } | ForEach-Object { Split-Path $_ -Leaf })
            $issues += [pscustomobject]@{ Order=$o; Type='文件缺失'; Summary="缺少$($missRoles -join '、')文件"
                Detail="未找到 $($missRoles -join '、')；依赖该单据的比对已跳过，其余能核的项目仍会核对。该单现存文件：$(if ($existing.Count) { $existing -join '、' } else { '无' })"
                Location='—'; File=''; Sheet=''; Row=$null; Status='待人工确认'
                Suggest="待人工确认：补齐 $($missRoles -join '、') 后重新跑一遍" }
        }
        # PI（多行商品逐行解析，金额取 Excel 重算后的值）；缺 PI 时仍用 PO/二维表核数量，价格标「无 PI」
        if ($e.PI) {
            $pi = Read-PiSheet $e.PI
        } else {
            $pi = [pscustomobject]@{ Date=''; Sheet=''; DescCol=''; TotalAmount=$null; TotalQty=$null; Lines=@() }
        }
        $piDate = $pi.Date
        $piLines = @($pi.Lines)
        $piDesc = (@($piLines | ForEach-Object { $_.Desc } | Select-Object -Unique) -join ' ; ')
        $piQty = if ($piLines.Count) { ($piLines | ForEach-Object { $_.Qty } | Measure-Object -Sum).Sum } else { $null }
        $piPrice = if ($piLines.Count -eq 1) { $piLines[0].Price } else { $null }
        $piAmount = if ($null -ne $pi.TotalAmount) { [double]$pi.TotalAmount } else { [math]::Round((($piLines | ForEach-Object { $_.Calc } | Measure-Object -Sum).Sum), 2) }
        if ($piAmount) { $total += $piAmount }

        # PO（xls/xlsx 走 Excel COM；.csv 原生读取，不再要求业务手工转格式；一个订单可有多份 PO，数量合并）
        $poProduct = ''; $poQty = $null; $orderDate = ''; $poProdRow = 0; $poProdCol = ''; $poSheet = ''
        $poMulti = $false; $poKeys = @(); $poKeyMissed = $false
        $poFiles = @(@($e.POFiles) | Where-Object { $_ })
        if (-not $poFiles.Count -and $e.PO) { $poFiles = @($e.PO) }
        $poFileName = if ($poFiles.Count -gt 1) { (($poFiles | ForEach-Object { Split-Path $_ -Leaf }) -join ' + ') }
                      elseif ($poFiles.Count -eq 1) { Split-Path $poFiles[0] -Leaf } else { '' }
        $poQtyParts = @(); $poWarnings = @()
        $poDvCells = @{}; $poDvLoc = ''
        $poPolarity = 'unknown'   # PO 光度极性：minus/plus/mixed/unknown，供镜像侧别校验
        $poKeysAll = New-Object System.Collections.Generic.List[string]
        if ($poFiles.Count) {
            $poProdPat = (@($custProfile.labels.productInPo) | ForEach-Object { [regex]::Escape($_) }) -join '|'
            $poQtyPat = (@($custProfile.labels.quantity) | ForEach-Object { [regex]::Escape($_) }) -join '|'
            $poDatePat = (@($custProfile.labels.orderDate) | ForEach-Object { [regex]::Escape($_) }) -join '|'
            $poKey = if ($e.PoKey) { "$($e.PoKey)".Trim() } else { '' }
            foreach ($pf in $poFiles) {
                $pfLeaf = Split-Path $pf -Leaf
                $isCsv = ([System.IO.Path]::GetExtension($pf)).ToLowerInvariant() -eq '.csv'
                $fProd = ''; $fQty = $null; $fRow = 0; $fCol = ''; $fSheet = ''; $fDate = ''
                if ($isCsv) {
                    $mxAll = @(Read-CsvMatrix $pf)
                    $fSheet = $pfLeaf
                } else {
                    $wb = Open-Wb $pf
                    try {
                        $wsPo = $wb.Worksheets.Item(1); $fSheet = $wsPo.Name
                        $rowsN = [Math]::Max(1, $wsPo.UsedRange.Rows.Count)
                        $mxAll = @(Get-SheetMatrix $wsPo ([Math]::Min($rowsN, 5000)))
                    } finally { $wb.Close($false) }
                }
                if (-not $poSheet) { $poSheet = $fSheet }
                # PO 极性（只读一次，供镜像矩阵左右臂侧别校验）
                $fp = Get-PoPolarity $mxAll
                if ($fp -ne 'unknown') { $poPolarity = $fp }
                $mx = @($mxAll | Select-Object -First 30)
                # 标签式（Product Type: / Quantity: / Order Date:）
                for ($ri = 0; $ri -lt $mx.Count; $ri++) {
                    $row = $mx[$ri]
                    $joined = $row -join '|'
                    if (-not $fProd -and $joined -match $poProdPat) {
                        $hit = Get-AfterAnyLabelCol $row @($custProfile.labels.productInPo)
                        if ($hit) { $fProd = $hit.Value; $fRow = $ri + 1; $fCol = ColToLetter $hit.Col }
                    }
                    if ($joined -match $poDatePat) {
                        $od = Get-AfterAnyLabel $row @($custProfile.labels.orderDate)
                        if ($od) {
                            if ($od -match '^\d{4,5}(\.\d+)?$') { $fDate = ([datetime]'1899-12-30').AddDays([double]$od).ToString('yyyy-MM-dd') }
                            elseif ($od -match '^\d{4}-\d{2}-\d{2}') { $fDate = $od.Substring(0,10) }
                        }
                    }
                    if ($joined -match $poQtyPat) {
                        $q = Get-AfterAnyLabel $row @($custProfile.labels.quantity)
                        $cn = Convert-Num "$q"
                        if ($null -ne $cn) { $fQty = $cn }
                        else { $qm = [regex]::Match("$q", '[+]?\d+(\.\d+)?'); if ($qm.Success) { $fQty = [double]$qm.Value } }
                    }
                }
                # 列表型 PO（每行一个商品 + 数量列）：表头含 Item Description / Quantity 时按列求和
                if (-not $fProd -or $null -eq $fQty) {
                    $descPat = '^(item\s*description|description|item|品名|产品描述|描述|desc)$'
                    $qtyPat2 = '^(quantity|qty|数量|订单数量|order\s*qty|menge)$'
                    $hRow = -1; $dCol = 0; $qCol = 0; $keyCol = -1
                    for ($ri = 0; $ri -lt $mxAll.Count; $ri++) {
                        $d = -1; $qq = -1
                        for ($ci = 0; $ci -lt $mxAll[$ri].Count; $ci++) {
                            $v = "$($mxAll[$ri][$ci])".Trim().ToLower()
                            if ($v -match $descPat) { $d = $ci }
                            if ($v -match $qtyPat2) { $qq = $ci }
                        }
                        if ($d -ge 0 -and $qq -ge 0) { $hRow = $ri; $dCol = $d; $qCol = $qq; break }
                    }
                    if ($hRow -ge 0 -and $mxAll.Count -gt $hRow + 1) {
                        # 订单/批次列（Shipment / 订单号 / PO No）：用于识别「一个文件装多单」
                        for ($ci = 0; $ci -lt $mxAll[$hRow].Count; $ci++) {
                            $v = "$($mxAll[$hRow][$ci])".Trim().ToLower()
                            if ($v -match '^(shipment|shipment\s*#|订单号|订单编号|p/?o\s*(number|no\.?|#)?|po\s*#|order\s*(no\.?|number|#)?)$') { $keyCol = $ci; break }
                        }
                        $sum = 0.0; $firstDesc = ''; $matchedAny = $false
                        $keys = New-Object System.Collections.Generic.List[string]
                        for ($r = $hRow + 1; $r -lt $mxAll.Count; $r++) {
                            $row = $mxAll[$r]
                            $ds = if ($dCol -lt $row.Count) { "$($row[$dCol])".Trim() } else { '' }
                            if (-not $ds) { continue }
                            if ($poProdPat -and $ds -match $poProdPat) { continue }
                            if ($ds -match '^(total|sub\s*total|grand\s*total|合计|小计|总计)') { continue }
                            $kv = if ($keyCol -ge 0 -and $keyCol -lt $row.Count) { "$($row[$keyCol])".Trim() } else { '' }
                            # 按 Shipment / 订单号 拆单：指定 PoKey 时只累计该单的行
                            if ($poKey -and $keyCol -ge 0 -and $kv -ne $poKey) { continue }
                            $qv = if ($qCol -lt $row.Count) { "$($row[$qCol])".Trim() } else { '' }
                            $n = Convert-Num $qv
                            if ($null -ne $n) { $sum += $n; $matchedAny = $true }
                            elseif ($qv -and $qv -match '^[\d.,\s]+$') {
                                $poWarnings += "$pfLeaf 第 $($r + 1) 行数量「$qv」数字格式歧义，未能解析"
                            }
                            if ($keyCol -ge 0 -and $kv -and -not $keys.Contains($kv)) { $keys.Add($kv) }
                            if (-not $firstDesc) { $firstDesc = $ds }
                        }
                        if ($poKey -and $keyCol -ge 0) {
                            if ($matchedAny) { $fQty = $sum; $poMulti = $false }
                            else { $poKeyMissed = $true; $poKeys = @($poKey) }
                        } else {
                            if ($keys.Count -gt 1) { $poMulti = $true; foreach ($k in $keys) { if (-not $poKeysAll.Contains($k)) { $poKeysAll.Add($k) } } }
                            if ($sum -gt 0 -and -not $poMulti) { $fQty = $sum }
                        }
                        if ($firstDesc) {
                            # 去掉行尾光度段（-02.00 +01.25 R 之类），只留产品名用于映射
                            $firstDesc = ($firstDesc -replace '\s*([-+]\d+(\.\d+)?\s*){2,}([RL])?.*$', '').Trim()
                            if (-not $fProd) { $fProd = $firstDesc; $fRow = $hRow + 1; $fCol = ColToLetter ($dCol + 1) }
                        }
                    }
                }
                # 双光（BASE/ADD）PO 矩阵：表头形如 ADD/Base | 202 | 402 | 602 | 802 | TOTAL，行头是 ADD（300 = +3.00）
                # 这类表没有「Quantity:」标签，也不是逐行商品列表，必须按 BASE×ADD 逐格取数
                for ($ri = 0; $ri -lt $mxAll.Count; $ri++) {
                    $rowH = $mxAll[$ri]
                    $markCol = -1
                    for ($ci = 0; $ci -lt $rowH.Count; $ci++) {
                        if ("$($rowH[$ci])".Trim() -match '^(ADD\s*/\s*BASE|BASE\s*/\s*ADD)$') { $markCol = $ci; break }
                    }
                    if ($markCol -lt 0) { continue }
                    $baseCols = @()
                    for ($ci = $markCol + 1; $ci -lt $rowH.Count; $ci++) {
                        $hv = "$($rowH[$ci])".Trim()
                        if ($hv -match '^\d{3}$') {
                            $bv = [int]$hv
                            # 202/402/602/802 是「带左右眼」的 BASE 编码，对应 200/400/600/800
                            $baseV = if ($bv % 100 -eq 2) { $bv - 2 } else { $bv }
                            $baseCols += [pscustomobject]@{ Col = $ci; Base = $baseV }
                        }
                    }
                    if ($baseCols.Count -lt 2) { continue }
                    $dvCells = @{}; $dvSum = 0
                    for ($r2 = $ri + 1; $r2 -lt $mxAll.Count; $r2++) {
                        $rowB = $mxAll[$r2]
                        $av = if ($markCol -lt $rowB.Count) { "$($rowB[$markCol])".Trim() } else { '' }
                        if ($av -match '^(TOT|TOTAL|合计|小计|总计)$') { break }
                        if ($av -notmatch '^\d{2,4}$') { continue }
                        $an = [int]$av
                        if ($an -lt 25 -or $an -gt 1000) { continue }
                        $addKey = ([double]$an / 100).ToString('0.00')
                        $rowSum = 0
                        foreach ($bc in $baseCols) {
                            $qv = if ($bc.Col -lt $rowB.Count) { "$($rowB[$bc.Col])".Trim() } else { '' }
                            $cn = Convert-Num $qv
                            if ($null -ne $cn -and $cn -gt 0) {
                                $k = "$($bc.Base)|$addKey"
                                if (-not $dvCells.ContainsKey($k)) { $dvCells[$k] = 0 }
                                $dvCells[$k] += $cn; $rowSum += $cn
                            }
                        }
                    }
                    if ($dvCells.Count) {
                        foreach ($k in $dvCells.Keys) {
                            if (-not $poDvCells.ContainsKey($k)) { $poDvCells[$k] = 0 }
                            $poDvCells[$k] += $dvCells[$k]
                        }
                        $dvSum = ($dvCells.Values | Measure-Object -Sum).Sum
                        if ($null -eq $fQty) { $fQty = $dvSum }
                        if (-not $poDvLoc) { $poDvLoc = "$pfLeaf / $fSheet / 第 $($ri + 1) 行矩阵" }
                        break
                    }
                }
                if (-not $poProduct -and $fProd) { $poProduct = $fProd; $poProdRow = $fRow; $poProdCol = $fCol }
                if (-not $orderDate -and $fDate) { $orderDate = $fDate }
                if ($null -ne $fQty) { $poQtyParts += [pscustomobject]@{ File = $pfLeaf; Qty = $fQty } }
                elseif ($mxAll.Count) { $poWarnings += "$pfLeaf 未解析出数量（表头/格式不识别）" }
            }
            if ($poQtyParts.Count) { $poQty = ($poQtyParts | Measure-Object -Property Qty -Sum).Sum }
            if ($poKeysAll.Count) { $poKeys = @($poKeysAll) }
            if ($poMulti -and -not $poKeys.Count) { $poMulti = $false }
        }

        # merged task sheet
        $mergeSheets = @(); $mergeNames = @(); $delivery = ''
        $matrixLabelMismatch = $false  # 任何一个 sheet 内部不一致
        $mismatchDetails = @()          # 各 sheet 的逐列差异详情（写进「具体错误明细」）
        $mismatchLocs = @()             # 各 sheet 的定位（写进「具体位置」）：sheet / 哪一列(光度) / 小计格 / 明细范围
        $mismatchBriefs = @()           # 一句话结论，用于摘要
        $sheetConflicts = @()           # 二维表同一 sheet 内品名格子互相冲突（如 C5 vs D5:H5）
        $qtyWarnings = @()              # 数量字段异常（多个数量标签不一致、矩阵有 10.5/-5/1,200 等无法当片数的值）
        $auxSheets = @()                # 被识别为「每套数量」重复页而跳过的 sheet
        $powerHeaderIssues = @(); $powerHeaderLocs = @(); $powerHeaderEvidences = @()
        $subtotalPowerIssues = @(); $subtotalPowerLocs = @(); $subtotalPowerEvidences = @()
        $mirrorSideIssues = @(); $mirrorSideLocs = @()   # 镜像矩阵左右臂放反（按 PO 极性判定）
        $mergeDvCells = @{}; $dvSheetName = ''; $dvBaseRows = @{}; $dvAddCols = @{}; $dvLabel = $null
        if ($e.Merge) {
            $wb = Open-Wb $e.Merge
            try {
                foreach ($ws in $wb.Worksheets) {
                    $name = $ws.Name -replace '^#',''
                    $qty = $null; $prod = $null; $prodRow = 0; $prodCol = ''
                    $prodCells = @()
                    $sMis = $false; $sDet = ''; $sLoc = ''; $sBriefs = @(); $sWarn = @()
                    if (-not $SkipMergeQty) {
                        $info = Get-SheetQty $ws
                        $qty = $info.Qty
                        if ($info.Mismatch) {
                            $sMis = $true
                            if ($info.ColDiffs) {
                                $sDet = "「$name」$($info.ColDiffs)"
                                $sLoc = "$name / $($info.ColDiffLocs)"
                                $sBriefs = @($info.ColDiffBriefs)
                            } elseif ($info.SumDiffText) {
                                $sDet = "「$name」$($info.SumDiffText)"
                                $sLoc = $name
                                $sBriefs = @($info.SumDiffText)
                            } else {
                                $sDet = "「$name」小计与数量标签/明细合计不一致"
                                $sLoc = $name
                                $sBriefs = @('小计与数量标签/明细合计不一致')
                            }
                        }
                        if ($info.LabelConflict) { $sWarn += "$name 有多个数量标签（$(@($info.Labels) -join ' / ')）" }
                        if ($info.BadCells.Count) { $sWarn += "$name 矩阵有无法当片数解析的值：$(@($info.BadCells) -join '、')" }
                        if ($info.RowCapped) { $sWarn += "$name 数据超过 2000 行，仅核对前 2000 行" }
                        # 其他标签（直径/品名、发货日期、客户名称）仍从前 20 行找
                        $mx = @(Get-SheetMatrix $ws 20)
                        $mergeProdPat = (@($custProfile.labels.productInMerge) | ForEach-Object { [regex]::Escape($_) }) -join '|'
                        $delivPat = (@($custProfile.labels.deliveryDate) | ForEach-Object { [regex]::Escape($_) }) -join '|'
                        $custPat = (@($custProfile.labels.customer) | ForEach-Object { [regex]::Escape($_) }) -join '|'
                        for ($ri = 0; $ri -lt $mx.Count; $ri++) {
                            $row = $mx[$ri]
                            $joined = $row -join '|'
                            if ($joined -match $mergeProdPat) {
                                $hit = Get-AfterAnyLabelCol $row @($custProfile.labels.productInMerge)
                                if ($hit) {
                                    $prod = $hit.Value; $prodRow = $ri + 1; $prodCol = ColToLetter $hit.Col
                                    # 同一行从品名格起，收集连续的产品名格子（如 C5:H5），用于自洽校验
                                    $prodCells = @()
                                    for ($ci = $hit.Col; $ci -le $row.Count; $ci++) {
                                        $cv = "$($row[$ci-1])".Trim()
                                        if ($cv -and (Test-ProductLike $cv)) {
                                            $prodCells += [pscustomobject]@{ Num = $ci; Col = (ColToLetter $ci); Value = $cv; Sig = (ProductSig $cv) }
                                        } elseif ($prodCells.Count) { break }
                                    }
                                }
                            }
                            if ($joined -match $delivPat) {
                                $v = Get-AfterAnyLabel $row @($custProfile.labels.deliveryDate)
                                if ($v -match '^\d{4}-\d{2}-\d{2}') { $delivery = $v.Substring(0,10) }
                            }
                            if ($joined -match $custPat) {
                                $v = Get-AfterAnyLabel $row @($custProfile.labels.customer)
                                if ($v -and -not $e.Customer) { $e.Customer = $v }
                            }
                        }
                        # 同 sheet 品名自洽：C5 与 D5:H5 不能被改成不同值
                        if ($prodCells.Count -gt 1) {
                            $sigs = @($prodCells | ForEach-Object { $_.Sig } | Select-Object -Unique)
                            if ($sigs.Count -gt 1) {
                                $groups = @()
                                foreach ($pc in $prodCells) {
                                    if ($groups.Count -and $groups[-1].Sig -eq $pc.Sig) { $groups[-1].End = $pc.Num }
                                    else { $groups += [pscustomobject]@{ Sig=$pc.Sig; Start=$pc.Num; End=$pc.Num; Value=$pc.Value } }
                                }
                                $parts = foreach ($g in $groups) {
                                    $rng = if ($g.Start -eq $g.End) { (ColToLetter $g.Start) + $prodRow } else { (ColToLetter $g.Start) + $prodRow + ':' + (ColToLetter $g.End) + $prodRow }
                                    "$rng「$($g.Value)」"
                                }
                                $colsText = (@($groups | ForEach-Object {
                                    if ($_.Start -eq $_.End) { (ColToLetter $_.Start) + $prodRow } else { (ColToLetter $_.Start) + $prodRow + ':' + (ColToLetter $_.End) + $prodRow }
                                }) -join '、')
                                $sheetConflicts += [pscustomobject]@{ Name=$name; Row=$prodRow; Text=($parts -join ' ≠ '); Cols=$colsText; FirstValue=$groups[0].Value }
                            }
                        }
                    }
                    if (-not $prod) { $prod = $name }
                    # 同一订单的二维表常带一个「每套数量 / 套数」辅助 sheet（内容与小计 sheet 完全相同），
                    # 直接累加会把数量翻倍：按「品名 + 数量都相同」或 sheet 名判定为辅助页，只取一次
                    $aux = $false; $auxOf = ''
                    if ($mergeSheets.Count -gt 0) {
                        $dup = @($mergeSheets | Where-Object { -not $_.Aux -and $null -ne $_.Qty -and $null -ne $qty -and [math]::Abs($_.Qty - $qty) -lt 0.0001 -and "$($_.Product)".Trim() -eq "$prod".Trim() })
                        if ($dup.Count) { $aux = $true; $auxOf = $dup[0].Name }
                        elseif ($name -match '每套|套数|每套数量|(?i)^set$|(?i)\bset\b') { $aux = $true; $auxOf = @($mergeSheets | Where-Object { -not $_.Aux })[0].Name }
                    }
                    $mergeSheets += [pscustomobject]@{ Name=$name; Product=$prod; Qty=$qty; ProdRow=$prodRow; ProdCol=$prodCol; Aux=$aux; AuxOf=$auxOf }
                    if ($aux) { $auxSheets += "$name（与「$auxOf」重复，已去重）" }
                    # 辅助页（每套数量）的列差异不计入异常：它只是同一份数据的副本
                    if (-not $aux -and -not $SkipMergeQty) {
                        if ($info.PowerHeaderIssue) {
                            $powerHeaderIssues += "$name：$($info.PowerHeaderIssue)"
                            $powerHeaderLocs += $info.PowerHeaderLocation
                            $powerHeaderEvidences += $info.PowerHeaderEvidence
                        }
                        if ($info.SubtotalPowerIssue) {
                            $subtotalPowerIssues += "$name：$($info.SubtotalPowerIssue)"
                            $subtotalPowerLocs += $info.SubtotalPowerLocation
                            $subtotalPowerEvidences += $info.SubtotalPowerEvidence
                        }
                        # 镜像侧别校验：PO 极性决定片数应落在左臂(minus)还是右臂(plus)。
                        # 只统计度数表头定义的矩阵列（Get-SheetQty 已按 qtyCols 过滤），排除矩阵外辅助格。
                        if ($info.MirrorCenter -gt 0 -and ($poPolarity -eq 'minus' -or $poPolarity -eq 'plus')) {
                            $badSide = if ($poPolarity -eq 'minus') { $info.MirrorRightQty } else { $info.MirrorLeftQty }
                            $badCells = if ($poPolarity -eq 'minus') { @($info.MirrorRightCells) } else { @($info.MirrorLeftCells) }
                            if ($badSide -gt 0.0001 -and $badCells.Count) {
                                $cc = [int]$info.MirrorCenter
                                $srcCols = @(); $dstCells = @(); $rowSet = @()
                                foreach ($bc in $badCells) {
                                    $mt = [regex]::Match($bc.Text, '^([A-Z]+)(\d+)=(\d+(?:\.\d+)?)')
                                    if (-not $mt.Success) { continue }
                                    $srcL = $mt.Groups[1].Value; $rw = $mt.Groups[2].Value
                                    $srcNum = 0; for ($ci = 0; $ci -lt $srcL.Length; $ci++) { $srcNum = $srcNum * 26 + ([int][char]$srcL[$ci] - 64) }
                                    $dstNum = 2 * $cc - $srcNum   # 以中心列为轴镜像
                                    if ($dstNum -lt 1) { continue }
                                    $dstL = ColToLetter $dstNum
                                    $srcCols += "$srcL$rw"; $dstCells += "$dstL$rw"; $rowSet += $rw
                                }
                                if ($srcCols.Count) {
                                    $srcL0 = ([regex]::Match($srcCols[0], '^([A-Z]+)')).Groups[1].Value
                                    $dstL0 = ([regex]::Match($dstCells[0], '^([A-Z]+)')).Groups[1].Value
                                    $srcRng = if ($rowSet.Count -gt 1) { "$srcL0$($rowSet[0]):$srcL0$($rowSet[-1])" } else { $srcCols[0] }
                                    $dstRng = if ($rowSet.Count -gt 1) { "$dstL0$($rowSet[0]):$dstL0$($rowSet[-1])" } else { $dstCells[0] }
                                    $sideTxt = if ($poPolarity -eq 'minus') { '右侧镜像区（负片应填左侧）' } else { '左侧镜像区（正片应填右侧）' }
                                    $mirrorSideIssues += "光度镜像区放反：$sideTxt 有 $($badSide) 片（$srcRng），应填 $dstRng"
                                    $mirrorSideLocs += "$name / $srcRng → $dstRng"
                                }
                            }
                        }
                        if ($sMis) {
                            $matrixLabelMismatch = $true
                            $mismatchDetails += $sDet
                            $mismatchLocs += $sLoc
                            $mismatchBriefs += $sBriefs
                        }
                        if ($sWarn) { $qtyWarnings += $sWarn }
                    }
                    # 双光矩阵：只累计非辅助 sheet 的格子，避免「每套数量」页把格子也翻倍
                    if (-not $aux -and $info -and $info.Dual -and $info.CellQty) {
                        foreach ($k in @($info.CellQty.Keys)) {
                            if (-not $mergeDvCells.ContainsKey($k)) { $mergeDvCells[$k] = 0 }
                            $mergeDvCells[$k] += $info.CellQty[$k]
                        }
                        if (-not $dvSheetName) { $dvSheetName = $name }
                        if ($null -ne $info.Label) { $dvLabel = $info.Label }
                        if ($info.BaseRows) { foreach ($k in @($info.BaseRows.Keys)) { if (-not $dvBaseRows.ContainsKey($k)) { $dvBaseRows[$k] = $info.BaseRows[$k] } } }
                        if ($info.AddCols) { foreach ($k in @($info.AddCols.Keys)) { if (-not $dvAddCols.ContainsKey($k)) { $dvAddCols[$k] = $info.AddCols[$k] } } }
                    }
                    $mergeNames += $prod
                }
            } finally { $wb.Close($false) }
        }
        # 多 sheet 二维表：各 sheet 数量求和（辅助「每套数量」页已去重）；全空时保持 null，避免误判为 0
        $qList = @($mergeSheets | Where-Object { -not $_.Aux -and $null -ne $_.Qty } | ForEach-Object { $_.Qty })
        $mergeQty = if ($qList.Count) { ($qList | Measure-Object -Sum).Sum } else { $null }

        # map names（PI 可能有多行商品，逐行映射）
        # 无可用对照表时，下面这些默认值直接生效：品名记为「未核对」，数量/价格照常核
        $r1 = $null; $lineRes = @(); $r2 = $null; $r2Method = ''
        $companyByPo = $null; $companyByPi = ''; $sigPo = $null; $piSigs = @(); $sigPi = $null
        $nameVerdict = '未核对'; $nameNote = $mappingNote; $fuzzy = @(); $missing = @()
        $lostMats = @(); $mergeBad = @(); $mergeWeak = @(); $mapDias = @(); $mapDiffPi = $false
        $nameLoc = ''; $piIssueRow = $null
        if ($mappingAvailable) {
        # U8 同一描述常按直径拆成多条存货名称：优先选与二维表品名最接近的一条
        $mergeTargetSig = if ($mergeNames.Count) { ProductSig $mergeNames[0] } else { $null }
        $pickBest = {
            param($cands, $target)
            $list = @($cands)
            if ($list.Count -le 1 -or -not $target) { return @($list)[0] }
            @($list | Sort-Object { if ((Sig4 (ProductSig $_.Company)) -eq (Sig4 $target)) { 0 } else { 1 } })[0]
        }
        $r1c = @($p1 | Where-Object { $_.Customer.Trim() -eq $poProduct.Trim() })
        $r1 = & $pickBest $r1c $mergeTargetSig
        $r1Method = '精确'
        if (-not $r1) {
            $r1c = @($p1 | Where-Object { (MatchKey $_.Customer) -eq (MatchKey $poProduct) })
            $r1 = & $pickBest $r1c $mergeTargetSig
            $r1Method = '归一化'
        }
        $r1Ev = $null
        if (-not $r1 -and $poProduct) {
            # 兜底层：别名归一化 / 签名一致 / 相似度；双向——客户也可能直接写我方品名
            $loose = Find-MapLoose $poProduct $p1 'Customer'
            if (-not $loose) { $loose = Find-MapLoose $poProduct $p1 'Company' }
            if ($loose) { $r1 = $loose.Rec; $r1Method = $loose.Method; $r1Ev = $loose }
            else { $r1Method = '未命中' }
        }
        $lineRes = @()
        $piFileName = if ($e.PI) { Split-Path $e.PI -Leaf } else { '' }
        foreach ($ln in $piLines) {
            $rrc = @($p2 | Where-Object { $_.Invoice.Trim() -eq $ln.Desc.Trim() })
            $rr = & $pickBest $rrc $mergeTargetSig
            $m = '精确'; $best = $null; $bestScore = 0; $looseEv = $null
            if (-not $rr) {
                foreach ($c in $p2) { $s = Sim $c.Invoice $ln.Desc; if ($s -gt $bestScore) { $bestScore = $s; $best = $c } }
                if ($best -and $bestScore -ge 0.7) { $rr = $best; $m = "近似($bestScore)" }
            }
            if (-not $rr) {
                # 兜底层：只在「精确 / 归一化 / 近似≥0.7」全部失败时启用
                $loose = Find-MapLoose $ln.Desc $p2 'Invoice'
                if (-not $loose) { $loose = Find-MapLoose $ln.Desc $p2 'Company' }
                if ($loose) { $rr = $loose.Rec; $m = $loose.Method; $looseEv = $loose; if ($loose.Score) { $bestScore = $loose.Score } }
            }
            if ($rr -and $m -like '近似*') {
                # 近似到了同一产品，但差异只是行尾光度/范围（+-、--、-1.25…）→ 视为直接命中
                if ((Norm-StripPower $rr.Invoice) -eq (Norm-StripPower $ln.Desc)) { $m = '去光度段一致' }
            }
            if (-not $rr) { $m = '未命中' }
            $lineRes += [pscustomobject]@{
                Desc = $ln.Desc; Map = $rr; Method = $m; Row = $ln.Row
                Best = $best; BestScore = $bestScore; Loose = $looseEv
                Company = $(if ($rr) { $rr.Company } else { $null })
                Sig = $(if ($rr) { ProductSig $rr.Company } else { $null })
                Loc = "$piFileName / $($pi.Sheet) / $($pi.DescCol)$($ln.Row)"
            }
        }
        $r2 = @($lineRes | Where-Object { $_.Map } | Select-Object -First 1)[0]
        $r2Method = if ($r2) { $r2.Method } else { '' }
        $companyByPo = if ($r1) { $r1.Company } else { $null }
        $companyByPi = (@($lineRes | ForEach-Object { $_.Company } | Where-Object { $_ } | Select-Object -Unique) -join ' / ')

        $sigPo = ProductSig $companyByPo
        $piSigs = @($lineRes | ForEach-Object { $_.Sig } | Where-Object { $_ } | Select-Object -Unique)
        $sigPi = if ($piSigs.Count) { $piSigs[0] } else { $null }
        $nameVerdict = '已映射'; $nameNote = ''; $fuzzy = @()
        $missing = @($lineRes | Where-Object { -not $_.Map })
        if ($missing.Count) {
            $nameVerdict = '未收录'
            $parts = foreach ($ln in $missing) {
                $p = "「$($ln.Desc)」（$($ln.Loc)）"
                if ($ln.Best -and $ln.BestScore -ge 0.3) {
                    $p += "；最近候选「$($ln.Best.Invoice)」（相似度 $($ln.BestScore)，$(Map-Loc $ln.Best '')）"
                }
                $p
            }
            $nameNote = '发票品名未在对照表第二部分找到，待人工确认：' + ($parts -join '；')
        } else {
            # 直接命中：精确 / 文本归一化 / 别名归一化 / 签名一致（含扩展）；其余按近似处理
            $directMethods = @('精确', '归一化', '别名归一化', '去光度段一致', '签名一致', '签名一致(扩展)')
            $fuzzy = @($lineRes | Where-Object { $directMethods -notcontains $_.Method })
            if ($fuzzy.Count) {
                $nameVerdict = '近似映射'
                $nameNote = '近似匹配，待人工确认：' + (($fuzzy | ForEach-Object {
                    $ev = if ($_.Loose -and $_.Loose.Rank -ge 2) { "分级匹配「$($_.Method)」" }
                          else { "相似度 $($_.Method -replace '近似','' -replace '[()]','')" }
                    "「$($_.Desc)」（$($_.Loc)）≈ $(Map-Loc $_.Map '')「$($_.Map.Invoice)」$ev"
                }) -join '；')
            }
            $looseDirect = @($lineRes | Where-Object { $directMethods -contains $_.Method -and $_.Method -ne '精确' })
            if ($looseDirect.Count) {
                $nameNote += '；分级匹配证据：' + (($looseDirect | ForEach-Object { "「$($_.Desc)」→ $(Map-Loc $_.Map '')「$($_.Map.Invoice)」（$($_.Method)）" }) -join '；')
            }
            if ($sigPo -and $piSigs.Count) {
                $poCore = ($sigPo -split '\|')[0..1] -join '|'
                $badCore = @($piSigs | Where-Object { (($_ -split '\|')[0..1] -join '|') -ne $poCore })
                $sigDiff = @($piSigs | Where-Object { (Sig4 $_) -ne (Sig4 $sigPo) })
                if ($badCore.Count) {
                    $nameVerdict = '不一致'
                    $nameNote += "；产品类型不一致（PO「$companyByPo」/ PI「$companyByPi」），待人工确认"
                } elseif ($sigDiff.Count) {
                    if ($nameVerdict -eq '已映射') { $nameVerdict = '近似映射' }
                    $coatPo = SigPart $sigPo 2; $matPo = SigPart $sigPo 3
                    $coatPi = (($piSigs | ForEach-Object { SigPart $_ 2 }) | Select-Object -Unique) -join '/'
                    $matPi = (($piSigs | ForEach-Object { SigPart $_ 3 }) | Select-Object -Unique) -join '/'
                    if ($matPi -ne $matPo) {
                        $nameNote += "；材质码不一致（对照表 PO 侧「$(if ($matPo) { $matPo } else { '未写' })」/ 发票 PI 侧「$(if ($matPi) { $matPi } else { '未写' })」），待人工确认"
                    }
                    if ($coatPi -ne $coatPo) {
                        $nameNote += "；膜层写法不同（PO $coatPo / PI $coatPi），待人工确认"
                    }
                }
            }
        }
        # PO 原件 vs 对照表公司品名：材质码（MR-8 / CR-39 / PC）不能被映射丢掉
        $lostMats = @()
        if ($poProduct -and $r1 -and $companyByPo) {
            $matRaw = SigPart (ProductSig $poProduct) 3
            $matMap = SigPart $sigPo 3
            $lostMats = @(($matRaw -split '\+') | Where-Object { $_ -and (($matMap -split '\+') -notcontains $_) })
            # 1.499 折射率本身就是 CR-39，公司品名不写 CR39 属正常省略；只保留 MR-8 / PC 等真正区分产品的材质码
            if ((SigPart $sigPo 0) -eq '1.50') { $lostMats = @($lostMats | Where-Object { $_ -ne 'CR39' }) }
            if ($lostMats.Count) {
                if ($nameVerdict -eq '已映射') { $nameVerdict = '近似映射' }
                $nameNote += "；PO 原品名「$poProduct」含材质码 $($lostMats -join '/')，$(Map-Loc $r1 $r1.CompanyCol)公司品名「$companyByPo」未写，待人工确认"
            }
        }
        if ($r1 -and $r1Method -ne '精确') { $nameNote += "；PO 品名归一化匹配到$(Map-Loc $r1 '')" }
        if ($poProduct -and -not $r1) {
            if ($nameVerdict -eq '已映射') { $nameVerdict = '未收录' }
            $nameNote += "；客户PO品名未在对照表第一部分找到（$poFileName / 第 $poProdRow 行）"
        }
        elseif ($poProduct -and -not $companyByPo) { $nameNote += "；$(Map-Loc $r1 '')公司品名为空，PO 侧未能映射" }
        # 二维表品名 vs 对照表映射：折射率/品类/膜层/材质码必须一致；直径按订单级集合并集比对
        $mapDias = @((SigPart $sigPo 4) -split '\+' | Where-Object { $_ })
        $mergeBad = @(); $mergeWeak = @()
        # 辅助页（每套数量等）是主 sheet 的翻版，品名/冲突检查不重复计入
        $auxNames = @($mergeSheets | Where-Object { $_.Aux } | ForEach-Object { $_.Name })
        if ($auxNames.Count) {
            $sheetConflicts = @($sheetConflicts | Where-Object { $auxNames -notcontains $_.Name })
            $mergeSheetsActive = @($mergeSheets | Where-Object { -not $_.Aux })
        } else { $mergeSheetsActive = @($mergeSheets) }
        if ($companyByPo) {
            foreach ($ms in $mergeSheetsActive) {
                $msig = ProductSig $ms.Product
                if ((Sig4 $msig) -ne (Sig4 $sigPo)) { $mergeBad += $ms }
                elseif ((SigPart $msig 4) -ne (SigPart $sigPo 4)) { $mergeWeak += $ms }
            }
            # 多 sheet 各自只写一个直径属正常；合起来必须与对照表映射一致（双向）
            if (-not $mergeBad.Count -and $mergeSheetsActive.Count) {
                $union = @($mergeSheetsActive | ForEach-Object { (SigPart (ProductSig $_.Product) 4) -split '\+' } | Where-Object { $_ } | Sort-Object -Unique)
                $mapSet = @($mapDias | Sort-Object -Unique)
                if (($union -join '+') -ne ($mapSet -join '+')) {
                    $weakNames = @($mergeWeak | ForEach-Object { $_.Name })
                    $mergeWeak += @($mergeSheetsActive | Where-Object { $weakNames -notcontains $_.Name })
                }
            }
            # 签名相同但原文剩余文字不同（如多了「高散」）→ 只作待甄别，不直接判改动
            $mapRes = ResidualText $companyByPo
            foreach ($ms in $mergeSheetsActive) {
                $msig = ProductSig $ms.Product
                if ((Sig4 $msig) -eq (Sig4 $sigPo) -and (ResidualText $ms.Product) -ne $mapRes) { $mergeWeak += $ms }
            }
            $mergeWeak = @($mergeWeak | Group-Object Name | ForEach-Object { $_.Group[0] })
        }
        $mergeTamper = ($mergeBad.Count -gt 0 -or $sheetConflicts.Count -gt 0)
        if ($companyByPo -and $mergeBad.Count -gt 0) {
            $mb = $mergeBad[0]
            $diffText = SigDiffText $sigPo (ProductSig $mb.Product)
            $nameNote += "；二维表品名与对照表映射不一致（$($mb.Name) $($mb.ProdCol)$($mb.ProdRow)「$($mb.Product)」）"
            if ($diffText) { $nameNote += "；差异：$diffText" }
        }
        if ($sheetConflicts.Count) {
            $nameNote += '；二维表同一 sheet 内品名互相冲突：' + (($sheetConflicts | ForEach-Object { "$($_.Name) $($_.Text)" }) -join '；')
        }
        if ($mergeWeak.Count -and -not $mergeTamper) {
            $nameNote += '；二维表与对照表仅直径/用词略有出入（待甄别）：' + (($mergeWeak | ForEach-Object { "$($_.Name)「$($_.Product)」" }) -join '；')
        }
        if ($mergeTamper -and $nameVerdict -eq '已映射') { $nameVerdict = '待人工确认' }
        # 三方一致性：对照表映射结果 vs 发票品名 vs 任务单品名
        $mapDiffPi = ($sigPo -and $piSigs.Count -and @($piSigs | Where-Object { (Sig4 $_) -ne (Sig4 $sigPo) }).Count -gt 0)
        # 直径：PI 与对照表映射完全不相交（如 65 vs 70）才算不一致；PI 只写部分直径（65/70 vs 65/70/75）不报
        if (-not $mapDiffPi -and $sigPo -and $piSigs.Count -and $mapDias.Count) {
            foreach ($ps in $piSigs) {
                $pDias = @((SigPart $ps 4) -split '\+' | Where-Object { $_ })
                if ($pDias.Count -and @($pDias | Where-Object { $mapDias -contains $_ }).Count -eq 0) { $mapDiffPi = $true; break }
            }
        }
        # 直径单独不同（65/70 半成品 vs 75 成品）属业务正常写法差异，不直接判不一致；
        # 只在同时出现二维表强证据时作为「品名复核」的辅助证据
        $mapDiffMerge = $mergeTamper
        if ($mapDiffPi -and $mapDiffMerge) { $nameNote += '；映射结果与发票、任务单品名均不一致' }
        } else {
            # 无可用对照表：只保留二维表内部自洽检查（同 sheet 品名冲突），不参与映射
            $mergeTamper = ($sheetConflicts.Count -gt 0)
        }

        # 待人工确认项的具体位置：文件 / 工作表 / 单元格
        $locParts = @()
        if ($missing.Count) { $locParts += @($missing | ForEach-Object { $_.Loc }) }
        if ($fuzzy.Count) { $locParts += @($fuzzy | ForEach-Object { $_.Loc }) }
        if (-not $missing.Count -and -not $fuzzy.Count -and $nameVerdict -ne '已映射') {
            $locParts += @($lineRes | ForEach-Object { $_.Loc })
        }
        if ($lostMats.Count -and $r1) { $locParts += (Map-Loc $r1 $r1.CompanyCol) }
        if ($r1 -and $r1Method -ne '精确') { $locParts += (Map-Loc $r1 '') }
        if ($companyByPo -and $mergeBad.Count) { $locParts += @($mergeBad | ForEach-Object { "二维表 $($_.Name) 第 $($_.ProdRow) 行 $($_.ProdCol) 列" }) }
        if ($sheetConflicts.Count) { $locParts += @($sheetConflicts | ForEach-Object { "二维表 $($_.Name) $($_.Cols)" }) }
        if ($mapDiffPi -and $mapDiffMerge -and $e.PO) { $locParts += "PO $poFileName / $poSheet / $poProdCol$poProdRow" }
        $nameLoc = (@($locParts) | Where-Object { $_ } | Select-Object -Unique) -join '；'
        $piIssueRow = if ($missing.Count) { $missing[0].Row } elseif ($fuzzy.Count) { $fuzzy[0].Row } else { $null }

        # 映射证据链：用的是哪条对照表记录、第几行、什么方法、相似度多少（写进报告「品名映射」页）
        $evidenceParts = @()
        if ($r1Ev) { $evidenceParts += "PO「$poProduct」→ $(Map-Loc $r1 $r1.CompanyCol)「$companyByPo」（$r1Method，相似度 $($r1Ev.Score)）" }
        foreach ($lr in @($lineRes | Where-Object { $_.Method -ne '精确' })) {
            $evidenceParts += "PI「$($lr.Desc)」→ $(Map-Loc $lr.Map '')「$(if ($lr.Map) { $lr.Map.Invoice } else { '未命中' })」（$($lr.Method)$(if ($lr.BestScore) { "，相似度 $($lr.BestScore)" })）"
        }
        foreach ($lr in @($lineRes | Where-Object { -not $_.Map })) {
            if ($lr.Best) { $evidenceParts += "PI「$($lr.Desc)」未命中；最近候选「$($lr.Best.Invoice)」（$(Map-Loc $lr.Best '')，相似度 $($lr.BestScore)）" }
        }
        if (-not $mappingAvailable) { $evidenceParts += "无可用对照表：$mappingNote" }
        $nameEvidence = ($evidenceParts -join '；')

        # 映射诊断（-MapDiag）：逐行记录 命中方法 / 候选 / 签名，用于判断「数据缺失」还是「规则可优化」
        if ($MapDiag) {
            $diagRows += [pscustomobject]@{
                Order = $o; MappingKind = $mappingKind; MappingAvailable = $mappingAvailable
                MappingNote = $mappingNote; P1Count = $p1.Count; P2Count = $p2.Count
                POProduct = $poProduct; POMethod = $r1Method; POCompany = $companyByPo
                NameVerdict = $nameVerdict; NameNote = $nameNote
                Lines = @($lineRes | ForEach-Object {
                    [pscustomobject]@{
                        Desc = $_.Desc; Method = $_.Method; Score = $_.BestScore
                        Matched = $(if ($_.Map) { "$($_.Map.Invoice)" } else { '' })
                        MatchedRow = $(if ($_.Map) { $_.Map.Row } else { $null })
                        MatchedCol = $(if ($_.Map) { $_.Map.InvoiceCol } else { '' })
                        MatchedSheet = $(if ($_.Map) { $_.Map.Sheet } else { '' })
                        Sig = $(if ($_.Map) { $_.Sig } else { '' })
                        BestCandidate = $(if ($_.Best) { "$($_.Best.Invoice)" } else { '' })
                        BestRow = $(if ($_.Best) { $_.Best.Row } else { $null })
                        BestScore = $_.BestScore
                        BestSig = $(if ($_.Best) { ProductSig "$($_.Best.Invoice)" } else { '' })
                        DescSig = (ProductSig $_.Desc)
                    }
                })
            }
        }

        # price（不再比对对照表单价，只核对发票内部算术）
        $pair = if ($r1) { Num $r1.PairRaw } else { $null }
        $piece = if ($r1) { Num $r1.PieceRaw } else { $null }
        $lineErrors = @(); $sumCalc = 0.0
        foreach ($ln in $piLines) {
            $sumCalc += $ln.Calc
            if ($null -ne $ln.Amount -and [math]::Abs($ln.Amount - $ln.Calc) -gt 0.005) {
                $lineErrors += "「$($ln.Desc)」（$piFileName / $($pi.Sheet) / $($pi.DescCol)$($ln.Row)）$($ln.Qty)×$($ln.Price)=$($ln.Calc)，票面 $($ln.Amount)"
            }
        }
        $sumCalc = [math]::Round($sumCalc, 2)
        $sumAdjustments = if (@($pi.Adjustments).Count) { [math]::Round((@($pi.Adjustments) | Measure-Object Amount -Sum).Sum, 2) } else { 0 }
        $sumWithAdjustments = [math]::Round($sumCalc + $sumAdjustments, 2)
        $lineCheck = if (-not $piLines.Count) { '无法核价' } elseif ($lineErrors.Count) { '不一致' } else { '一致' }
        $totalCheck = '无法核价'; $priceNote = ''
        if ($piExempt) {
            # 本单本来就没有 PI：不是缺件，也不是「算不平」，如实标「未核对」即可
            $lineCheck = '未核对'; $totalCheck = '未核对'
            $priceNote = '本单无 PI，价格未核对（业务确认本单不出 PI）'
        } elseif (-not $e.PI) {
            $priceNote = '无 PI 发票，价格未核对（仅核对数量）'
        } elseif (-not $piLines.Count) {
            $priceNote = '发票未解析到商品行'
        } elseif ($null -eq $pi.TotalAmount) {
            $priceNote = '发票缺少 Total 行，无法核对总额'
        } else {
            if ([math]::Abs($pi.TotalAmount - $sumWithAdjustments) -le 0.02) { $totalCheck = '一致' }
            else { $totalCheck = '不一致'; $priceNote += "发票总额 $($pi.TotalAmount) ≠ 行合计 $sumCalc + 调整 $sumAdjustments = $sumWithAdjustments" }
            if ($sumAdjustments -ne 0) {
                $adjText = (@($pi.Adjustments) | ForEach-Object { "$($_.Desc) $($_.Amount)（$($_.Cell)）" }) -join '；'
                $priceNote += "；发票勾稽：行合计 $sumCalc + 调整 $sumAdjustments = $sumWithAdjustments；票面总额 $($pi.TotalAmount)；调整明细：$adjText"
            }
            if ($null -ne $pi.TotalQty -and $null -ne $piQty -and [math]::Abs($pi.TotalQty - $piQty) -gt 0.0001) {
                $totalCheck = '不一致'
                $priceNote += "；发票总计数量 $($pi.TotalQty) ≠ 各行数量合计 $piQty"
            }
        }
        if ($lineErrors.Count) { $priceNote += '；' + ($lineErrors -join '；') }
        $priceVerdict = if ($lineCheck -eq '一致' -and $totalCheck -eq '一致') { '一致' }
            elseif ($lineCheck -eq '不一致' -or $totalCheck -eq '不一致') { '不一致' }
            elseif ($piExempt) { '未核对' }
            else { '无法核价' }

        $qtyVerdict = '一致'; $qtyNote = ''
        $qtyItems = @(); $qtyEvidence = @(); $dvDiffs = @(); $qtyExtraCount = 0
        if ($poWarnings.Count) { $qtyNote += '；' + ($poWarnings -join '；') }

        # ---- 双光（BASE/ADD）矩阵逐格比对：二维表每格 vs PO 同格 ----
        # 只比总数会让「BASE 600 挪到 BASE 400」这种错位互相抵消，所以必须逐格
        if ($mergeDvCells.Count -and $poDvCells.Count) {
            $dvKeys = @(@($mergeDvCells.Keys) + @($poDvCells.Keys) | Select-Object -Unique | Sort-Object)
            foreach ($k in $dvKeys) {
                $mp = "$k" -split '\|'
                $bKey = $mp[0]; $aKey = $mp[1]
                $mv = if ($mergeDvCells.ContainsKey($k)) { [double]$mergeDvCells[$k] } else { 0 }
                $pv = if ($poDvCells.ContainsKey($k)) { [double]$poDvCells[$k] } else { 0 }
                if ([math]::Abs($mv - $pv) -lt 0.0001) { continue }
                $letter = if ($dvAddCols.ContainsKey($aKey)) { $dvAddCols[$aKey] } else { '' }
                $rowN = if ($dvBaseRows.ContainsKey($bKey)) { $dvBaseRows[$bKey] } else { '' }
                $cellRef = if ($letter -and $rowN) { "$letter$rowN" } else { '' }
                $dvDiffs += [pscustomobject]@{ Base = $bKey; Add = $aKey; Merge = $mv; PO = $pv; Cell = $cellRef; Delta = [math]::Abs($pv - $mv) }
            }
        }

        # 唯一的跨单据数量比对：二维表 vs 来源单据（有 PO 用 PO，没有则用 PI）
        # PI 数量不再与 PO/二维表互比，只用于发票内部算金额
        $sourceQty = if ($null -ne $poQty) { $poQty } elseif ($null -ne $piQty) { $piQty } else { $null }
        $sourceName = if ($null -ne $poQty) { 'PO' } else { 'PI' }
        if (-not $e.PO -and $e.PI) { $qtyNote += '；未找到 PO，数量改用 PI 比对（仅供参考）' }
        elseif (-not $e.PO -and -not $e.PI) { $qtyNote += '；PO 与 PI 均缺失，数量无法与来源单据交叉核对' }
        $extDiff = $null
        if (-not $poKeyMissed -and -not $poMulti -and $null -ne $mergeQty -and $null -ne $sourceQty) {
            $extDiff = $sourceQty - $mergeQty
            if ([math]::Abs($extDiff) -le 0.0001) { $extDiff = $null }
        }
        if ($poKeyMissed) {
            $qtyVerdict = '无法核对'
            $qtyNote += "；PO 文件中未找到 Shipment/订单号 = $($poKeys[0]) 的行，数量无法按单核对"
        } elseif ($poMulti) {
            $qtyVerdict = '无法核对'
            $keyPreview = (@($poKeys | Select-Object -First 5) -join '、') + $(if ($poKeys.Count -gt 5) { ' 等' } else { '' })
            $qtyNote += "；PO 文件含 $($poKeys.Count) 个订单/批次（$keyPreview），未按单拆分，数量不参与比对"
        }
        if (-not $poKeyMissed -and -not $poMulti) {
            if ($matrixLabelMismatch) {
                $qtyVerdict = '不一致'
                $qtyNote += '；二维表内部数量对不上（小计未同步）：' + ($mismatchDetails -join '；')
                $qtyEvidence += @($mismatchLocs)
                foreach ($b in @($mismatchBriefs)) {
                    if ($qtyItems.Count -lt 2) { $qtyItems += $b } else { $qtyExtraCount++ }
                }
            }
            if ($dvDiffs.Count) {
                $qtyVerdict = '不一致'
                $qtyNote += "；双光矩阵逐格比对有 $($dvDiffs.Count) 格不一致"
                foreach ($dd in ($dvDiffs | Sort-Object Delta -Descending)) {
                    $dirTxt = if ($dd.PO -gt $dd.Merge) { "少 $($dd.Delta)" } elseif ($dd.PO -lt $dd.Merge) { "多 $($dd.Delta)" } else { '相等' }
                    $one = "BASE$($dd.Base) ADD+$($dd.Add)：PO $($dd.PO)、二维表 $($dd.Merge)，$dirTxt" + $(if ($dd.Cell) { "（小计格 $($dd.Cell)）" } else { '（该格为空）' })
                    if ($qtyItems.Count -lt 3) { $qtyItems += $one } else { $qtyExtraCount++ }
                }
                $qtyEvidence += @($dvDiffs | ForEach-Object {
                    $pos = if ($_.Cell) { "二维表 $($_.Cell) 格" } else { '二维表该格为空' }
                    "双光矩阵 BASE$($_.Base)/ADD+$($_.Add)（$pos）：PO $($_.PO)，二维表 $($_.Merge)，差 $($_.Delta)"
                })
            } elseif ($poDvCells.Count -and -not $mergeDvCells.Count) {
                $qtyVerdict = '无法核对'
                $qtyNote += '；PO 是双光 BASE/ADD 矩阵，但二维表未识别到逐格矩阵，数量只按合计比对'
            } elseif ($null -ne $extDiff) {
                $qtyVerdict = '不一致'
                $qtyNote += "；来源${sourceName} $sourceQty ≠ 二维表 $mergeQty"
                $dirTxt = if ($extDiff -gt 0) { "少 $([math]::Abs($extDiff))" } else { "多 $([math]::Abs($extDiff))" }
                if ($qtyItems.Count -lt 3) { $qtyItems += "合计：来源${sourceName} $sourceQty、二维表 $mergeQty，$dirTxt" } else { $qtyExtraCount++ }
                $qtyEvidence += "合计：来源${sourceName} $sourceQty 副，二维表 $mergeQty 副"
            }
        }

        # ---- 三段式提示：一句话结论 / 最多 3 条差异 / 一行指引 ----
        $qtyLead = ''; $qtyDetail = ''
        if ($qtyVerdict -ne '一致') {
            $leadParts = @()
            if ($dvDiffs.Count) { $leadParts += "双光矩阵 $($dvDiffs.Count) 格差 $(($dvDiffs | Measure-Object -Property Delta -Sum).Sum) 副" }
            if ($matrixLabelMismatch) { $leadParts += '内部小计与明细不等' }
            if ($null -ne $extDiff -and -not $dvDiffs.Count) { $leadParts += "合计差 $([math]::Abs($extDiff)) 副" }
            $qtyLead = if ($leadParts.Count) { '数量对不上：' + ($leadParts -join '、') }
                       elseif ($qtyVerdict -eq '无法核对') { '数量未核对：来源单据无法按单取数' }
                       else { '数量对不上' }
            $numTxt = @()
            # 按差额降序：用户先看差得最多的那格
            $sorted = @($qtyItems | Sort-Object -Property @{ Expression = {
                $m = [regex]::Match($_, '(?:差|少|多)\s*([\d.]+)')
                if ($m.Success) { [double]$m.Groups[1].Value } else { 0 }
            }; Descending = $true })
            for ($qi = 0; $qi -lt $sorted.Count; $qi++) { $numTxt += ('①②③'[$qi]) + ' ' + $sorted[$qi] }
            if ($qtyExtraCount -gt 0) { $numTxt += "另 $qtyExtraCount 处见 Excel「问题清单」页" }
            $guide = if ($qtyItems.Count) { "请核对上方 $($qtyItems.Count) 处，改完告诉我重跑。" } else { '请核对来源单据与二维表数量，改完告诉我重跑。' }
            $qtyDetail = ($qtyLead + '。' + ($numTxt -join '；') + '。' + $guide)
            if ($qtyDetail.Length -gt 300) { $qtyDetail = $qtyDetail.Substring(0, 297) + '…' }
        }

        if (-not $e.PI -and -not $piExempt -and $mappingAvailable) { $nameNote += '；无 PI 发票，发票侧品名未核对' }

        $piAdjustmentsOut = @()
        if ($pi.Adjustments) {
            $piAdjustmentsOut = @($pi.Adjustments | ForEach-Object {
                [pscustomobject]@{ Row=$_.Row; Cell=$_.Cell; Desc=$_.Desc; Amount=$_.Amount }
            })
        }
        $results += [pscustomobject]@{
            Order=$o; OrderDate=$orderDate; Delivery=$delivery; Customer=$e.Customer
            POProduct=$poProduct; POQty=$poQty; PIDesc=$piDesc; PIDate=$piDate
            CompanyByPo=$companyByPo; CompanyByPi=$companyByPi
            MergeNames=($mergeNames -join ' ; ')
            PIPrice=$piPrice; Pair=$pair; Piece=$piece
            PILines=(@($piLines | ForEach-Object { "$($_.Desc)|$($_.Qty)|$($_.Price)|$($_.Amount)" }) -join ' ; ')
            PILineCount=$piLines.Count; PILineTotal=$sumCalc; PIInvoiceTotal=$pi.TotalAmount
            PIAdjustments=$piAdjustmentsOut
            LineCheck=$lineCheck; TotalCheck=$totalCheck
            PIAmount=$piAmount; PIQty=$piQty; MergeQty=$mergeQty
            NameVerdict=$nameVerdict; NameNote=$nameNote.Trim('；'); NameLoc=$nameLoc; NameEvidence=$nameEvidence
            NameStatus=$(if ($nameVerdict -eq '已映射') { '—' } elseif ($nameVerdict -eq '未核对') { '未核对' } else { '待人工确认' })
            QtyVerdict=$qtyVerdict; QtyNote=$qtyNote.Trim('；')
            QtyLead=$qtyLead; QtyEvidence=($qtyEvidence -join '；')
            AuxSheets=($auxSheets -join '；')
            PowerColumnIssue=($powerHeaderIssues -join '；'); PowerColumnLocation=($powerHeaderLocs -join '；'); PowerColumnEvidence=($powerHeaderEvidences -join '；')
            SubtotalPowerIssue=($subtotalPowerIssues -join '；'); SubtotalPowerLocation=($subtotalPowerLocs -join '；'); SubtotalPowerEvidence=($subtotalPowerEvidences -join '；')
            MirrorSideIssue=($mirrorSideIssues -join '；'); MirrorSideLocation=($mirrorSideLocs -join '；')
            PriceVerdict=$priceVerdict; PriceNote=$priceNote.Trim('；')
            PIFile=$(if ($e.PI) { Split-Path $e.PI -Leaf } else { '' })
        }

        # 品名异常：先报二维表被改动，再报常规未收录/近似
        $mergeLocArr = @()
        foreach ($mb in $mergeBad) {
            if (-not ($sheetConflicts | Where-Object { $_.Name -eq $mb.Name })) { $mergeLocArr += "$(Split-Path $e.Merge -Leaf) / $($mb.Name) / $($mb.ProdCol)$($mb.ProdRow)" }
        }
        foreach ($cf in $sheetConflicts) { $mergeLocArr += "$(Split-Path $e.Merge -Leaf) / $($cf.Name) / $($cf.Cols)" }
        $r1Sheet = if ($r1 -and $r1.Sheet) { "$($r1.Sheet)" } else { $mapSheet }
        $r1Loc = if ($r1) { "对照表《$(Split-Path $Mapping -Leaf)》→ 工作表「$r1Sheet」→ 第 $($r1.Row) 行 $($r1.CompanyCol) 列" } else { '对照表（未匹配到行）' }
        $poLoc = if ($e.PO) { "$poFileName / $poSheet / $poProdCol$poProdRow" } else { '' }
        $piLoc1 = if ($piLines.Count) { "$piFileName / $($pi.Sheet) / $($pi.DescCol)$($piLines[0].Row)" } else { '' }
        $mgName = if ($mergeBad.Count) { $mergeBad[0].Product } elseif ($mergeNames.Count) { $mergeNames[0] } else { '' }
        $conflictText = (@($sheetConflicts | ForEach-Object { $_.Text }) -join '；')
        $matHint = if ($lostMats.Count) { "（$($lostMats -join '/')）" } else { '' }

        $baseLoc = (@($r1Loc, $poLoc, $piLoc1) + $mergeLocArr | Where-Object { $_ })

        if ($mergeTamper -and $mapDiffPi) {
            $matText = if ($lostMats.Count) { "，对照表映射缺材质码 $($lostMats -join '/')" } else { '' }
            $matSummary = if ($lostMats.Count -and $r1) { "对照表 $($r1.CompanyCol)$($r1.Row) 漏了材质码 $($lostMats -join '/')" } else { '品名四方不一致' }
            $issues += [pscustomobject]@{ Order=$o; Type='品名复核'
                Summary=$matSummary
                Detail="品名四方不一致$matText：对照表映射「$companyByPo」；PO 原件「$poProduct」；发票「$piDesc」；二维表「$mgName」"
                Location=($baseLoc -join '；'); File=$piFileName; Sheet=$pi.Sheet; Row=$(if ($piLines.Count) { $piLines[0].Row } else { $null })
                Status='待人工确认'
                Suggest=$(if ($r1) { "待人工确认：核对对照表《$(Split-Path $Mapping -Leaf)》→ 工作表「$r1Sheet」→ 第 $($r1.Row) 行 $($r1.CompanyCol) 列 是否漏写材质码$matHint，补齐后再对外开票" } else { '待人工确认：核对对照表对应行是否漏写材质码，补齐后再对外开票' }) }
        } elseif ($mergeTamper) {
            $diffText = ''
            if ($mergeBad.Count) { $diffText = SigDiffText $sigPo (ProductSig $mergeBad[0].Product) }
            elseif ($mappingAvailable -and $sheetConflicts.Count) { $diffText = SigDiffText $sigPo (ProductSig $sheetConflicts[0].FirstValue) }
            $d = if ($mappingAvailable) { "二维表品名被改动：对照表映射「$companyByPo」；二维表「$mgName」" } else { "二维表同一 sheet 内品名互相冲突：$conflictText" }
            if ($diffText) { $d += "；差异：$diffText" }
            if ($conflictText) { $d += "；同 sheet 内不一致：$conflictText" }
            $mergeSummary = if ($sheetConflicts.Count) { "同 sheet $($sheetConflicts[0].Cols) 品名不一致" } elseif ($diffText) { "二维表 vs 对照表：$diffText" } else { '二维表品名与对照表不一致' }
            $issues += [pscustomobject]@{ Order=$o; Type='二维表品名'
                Summary=$mergeSummary
                Detail=$d
                Location=($baseLoc -join '；'); File=$(Split-Path $e.Merge -Leaf); Sheet=$(if ($mergeBad.Count) { $mergeBad[0].Name } elseif ($sheetConflicts.Count) { $sheetConflicts[0].Name } else { '' }); Row=$(if ($mergeBad.Count) { $mergeBad[0].ProdRow } elseif ($sheetConflicts.Count) { $sheetConflicts[0].Row } else { $null })
                Status='待人工确认'
                Suggest='待人工确认：核对二维表品名是否被误改，按对照表/PO 改回后重新跑一遍' }
        } elseif ($nameVerdict -eq '未核对') {
            $issues += [pscustomobject]@{ Order=$o; Type='品名未核对'; Summary='无可用品名对照表'
                Detail=$mappingNote
                Location=$(if ($Mapping) { "对照表《$(Split-Path $Mapping -Leaf)》" } else { '' })
                File=$(if ($Mapping) { Split-Path $Mapping -Leaf } else { '' }); Sheet=''; Row=$null
                Status='待人工确认'
                Suggest='待人工确认：补充该客户品名对照表（或改用 U8 客户存货分类对照）后重跑；本次仅核对了数量与价格' }
        } elseif ($nameVerdict -ne '已映射') {
            $nameSummary = if ($nameVerdict -eq '未收录') {
                if ($poProduct -and -not $r1) { "PO 品名「$poProduct」不在对照表" } else { '发票品名不在对照表' }
            } elseif ($nameVerdict -eq '不一致') { 'PO 与发票不是同一产品' } else { '发票品名近似匹配，待确认' }
            $issues += [pscustomobject]@{
                Order=$o; Type='品名'; Summary=$nameSummary
                Detail=$nameNote.Trim('；')
                Location=$nameLoc; File=$piFileName; Sheet=$pi.Sheet; Row=$piIssueRow
                Status='待人工确认'
                Suggest='待人工确认：按上述文件/工作表/单元格位置核对品名，补录对照表或确认近似匹配'
            }
        }

        # 弱证据：二维表与对照表只差直径写法/个别用词，单列「待甄别」，不计入异常
        if (-not $mergeTamper -and $mergeWeak.Count) {
            $pending += [pscustomobject]@{
                Order=$o; Type='待甄别'; Summary='二维表与对照表仅直径/用词略有出入'
                Detail="二维表「$($mergeWeak[0].Product)」/ 对照表「$companyByPo」"
                Location=((@($r1Loc) + @($mergeWeak | ForEach-Object { "$(Split-Path $e.Merge -Leaf) / $($_.Name) / $($_.ProdCol)$($_.ProdRow)" })) | Where-Object { $_ } | Select-Object -Unique) -join '；'
                Suggest='无需处理；如需严格一致，可顺手核对直径写法'
            }
        }

        if ($qtyWarnings.Count) {
            if ($qtyVerdict -eq '一致') { $qtyVerdict = '待确认' }
            $qtyNote += '；' + ($qtyWarnings -join '；')
        }
        if ($qtyWarnings.Count -and -not $qtyLead) {
            $qtyLead = '数量字段有异常值'
            $qtyDetail = (@($qtyWarnings | Select-Object -First 3) -join '；')
            if ($qtyDetail.Length -gt 200) { $qtyDetail = $qtyDetail.Substring(0, 197) + '…' }
            $qtyDetail = $qtyLead + '。' + $qtyDetail + '。请核对表格里的数量写法，改完告诉我重跑。'
        }
        if ($qtyVerdict -ne '一致') {
            $mergeFileName = if ($e.Merge) { Split-Path $e.Merge -Leaf } else { '' }
            # 具体位置只放「文件 + 最多 3 个格子」，完整格子清单进 Excel 证据页
            $qtyLocRefs = @($qtyEvidence | Where-Object { $_ } | Select-Object -First 3)
            $qtyLoc = (@($mergeFileName) + $qtyLocRefs | Where-Object { $_ }) -join ' / '
            $qtySummary = if ($qtyLead) { $qtyLead } elseif ($qtyVerdict -eq '无法核对') { '数量未核对：来源单据无法按单取数' } else { '数量对不上' }
            $qtySuggest = '待人工确认：按上面列出的格子核对哪个数是对的，改完后重新跑一遍'
            $qtyIssueDetail = if ($qtyDetail) { $qtyDetail } else { $qtyNote.Trim('；') }
            if ($qtyIssueDetail.Length -gt 300) { $qtyIssueDetail = $qtyIssueDetail.Substring(0, 297) + '…' }
            $issues += [pscustomobject]@{ Order=$o; Type='数量'; Summary=$qtySummary; Detail=$qtyIssueDetail
                Location=$qtyLoc
                File=$mergeFileName; Sheet=''; Row=$null
                Status='待人工确认'; Suggest=$qtySuggest }
        }
        if ($mirrorSideIssues.Count) {
            $msFileName = if ($e.Merge) { Split-Path $e.Merge -Leaf } else { '' }
            $mirrorSideSummary = if ($poPolarity -eq 'plus') { '正片数量落在左侧镜像区' } else { '负片数量落在右侧镜像区' }
            $issues += [pscustomobject]@{
                Order=$o; Type='光度镜像区放反'; Summary=$mirrorSideSummary
                Detail=($mirrorSideIssues -join '；')
                Location=(($msFileName + ' / ' + (@($mirrorSideLocs) -join '；')) -join '')
                File=$msFileName; Sheet=''; Row=$null
                Status='待人工确认'
                Suggest='待人工确认：PO 是唯一真相源，按 PO 光度符号把错放的光度镜像区数量迁回正确一侧后重跑'
            }
        }
        if ($powerHeaderIssues.Count) {
            $issues += [pscustomobject]@{
                Order=$o; Type='光度列符号异常'; Summary='光度表头不是“负→0→正”连续梯度'
                Detail=(($powerHeaderIssues -join '；') + $(if ($powerHeaderEvidences) { "；表头：" + ($powerHeaderEvidences -join '；') } else { '' }))
                Location=($powerHeaderLocs -join '；')
                File=$(if ($e.Merge) { Split-Path $e.Merge -Leaf } else { '' }); Sheet=''; Row=$null
                Status='待人工确认'; Suggest='核对二维表光度表头符号和列顺序，确认后重跑'
            }
        }
        if ($subtotalPowerIssues.Count) {
            $issues += [pscustomobject]@{
                Order=$o; Type='小计与明细光度错位'; Summary='小计列与明细列发生跨列错位'
                Detail=(($subtotalPowerIssues -join '；') + $(if ($subtotalPowerEvidences) { "；证据：" + ($subtotalPowerEvidences -join '；') } else { '' }))
                Location=($subtotalPowerLocs -join '；')
                File=$(if ($e.Merge) { Split-Path $e.Merge -Leaf } else { '' }); Sheet=''; Row=$null
                Status='待人工确认'; Suggest='把小计行与明细矩阵按同一光度列对齐，确认后重跑'
            }
        }
        # 本单本来就没有 PI → 价格是「未核对」，不是异常，不生成 价格 异常
        if ($priceVerdict -ne '一致' -and -not $piExempt) {
            $priceSummary = if ($lineCheck -eq '不一致' -and $totalCheck -eq '不一致') { '发票行金额和总额都对不上' }
                elseif ($lineCheck -eq '不一致') { '发票行金额（数量×单价）对不上' }
                elseif ($totalCheck -eq '不一致') { '发票总额对不上' }
                else { '发票金额算不平' }
            $issues += [pscustomobject]@{ Order=$o; Type='价格'; Summary=$priceSummary; Detail=("$($priceVerdict)：$($priceNote.Trim('；'))")
                Location="$piFileName / $($pi.Sheet)"; File=$piFileName; Sheet=$pi.Sheet; Row=$null
                Status='待人工确认'; Suggest='核对发票行金额(数量×单价)与总金额（行号见问题描述）' }
        }
    }

    $fileRows = foreach ($f in ($files | Sort-Object Name)) {
        $fm = $fileMeta[$f.FullName]
        if (-not $fm) { continue }
        $t = if ($fm.Role -eq 'Merge') { '内部任务单' } else { $fm.Role }
        [pscustomobject]@{ Order=$fm.Order; Type=$t; File=$f.Name; SizeKB=[math]::Round($f.Length/1KB,1) }
    }

    # ---------- 运行指纹：每次运行都必须重新计算，用于证明"本次结果对应这批文件的当前内容" ----------
    # WorkBuddy 等 agent 不允许复用历史 memory / 旧 JSON / 旧报告；汇报时必须带上 RunId
    $scriptVersion = '1.1'
    $inputHashes = foreach ($f in ($files | Sort-Object FullName)) {
        try {
            [pscustomobject]@{
                File = $f.Name
                Size = $f.Length
                Modified = $f.LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss')
                SHA256 = (Get-FileHash $f.FullName -Algorithm SHA256).Hash
            }
        } catch {}
    }
    $inputHashes = @($inputHashes)
    $mappingHash = if ($Mapping) { (Get-FileHash $Mapping -Algorithm SHA256).Hash } else { '' }
    # 脚本自身也进指纹：同一版本号下改了代码，RunId 也必须变，杜绝「同名版本复用旧结论」
    $scriptHash = ''
    try { if ($PSCommandPath) { $scriptHash = (Get-FileHash $PSCommandPath -Algorithm SHA256).Hash } } catch {}
    # 所有影响判定口径的开关都要进指纹：同输入不同口径必须得到不同 RunId
    # StrictPowerLayout=是否启用全表头光度符号校验；Profile=映射/品名口径。
    # -OrderPattern 是筛选范围（会改变输入文件集合，已体现在 inputHashes 里），不重复计入；
    # -SkipMergeQty/-AcceptBaseline 是运维开关，不改变判定口径，不进指纹。
    $optsSalt = @(
        "StrictPowerLayout=$([bool]$StrictPowerLayout)"
        "Profile=$Profile"
    ) -join '|'
    $fpRaw = (($inputHashes | ForEach-Object { $_.SHA256 }) -join '') + $mappingHash + $scriptVersion + $scriptHash + $optsSalt
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $fpHash = ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($fpRaw))) -replace '-','')
    $runId = $fpHash.Substring(0, 12).ToLower()

    # ---------- 文件基准（首次建立，之后每次比对） ----------
    $baselinePath = if ($Baseline) { $Baseline } else { Join-Path (Split-Path $Out -Parent) 'audit_baseline.json' }
    $baselineNote = ''; $baselineCreated = $false
    $newFileList = New-Object System.Collections.Generic.List[string]
    $baseMap = @{}
    if ((Test-Path $baselinePath) -and -not $AcceptBaseline) {
        try {
            $bj = Get-Content $baselinePath -Raw -Encoding UTF8 | ConvertFrom-Json
            foreach ($b in $bj.Files) { $baseMap[$b.File] = $b }
            $curMap = @{}
            foreach ($ih in $inputHashes) { $curMap[$ih.File] = $ih }
            $orderByName = @{}
            foreach ($fr in $fileRows) { $orderByName[$fr.File] = $fr.Order }
            foreach ($name in $baseMap.Keys) {
                if (-not $curMap.ContainsKey($name)) {
                    $issues += [pscustomobject]@{ Order=$baseMap[$name].Order; Type='文件变动'; Summary='文件被删除'
                        Detail="上次运行存在的文件「$name」本次已不存在"; Location=$name
                        File=$name; Sheet=''; Row=$null; Status='待人工确认'
                        Suggest='待人工确认：确认文件被移走/改名是否合理，确认后用 -AcceptBaseline 重建基准' }
                } elseif ($baseMap[$name].SHA256 -ne $curMap[$name].SHA256) {
                    $chgOrder = if ($orderByName[$name]) { $orderByName[$name] } elseif ($baseMap[$name].Order) { $baseMap[$name].Order } else { '' }
                    $issues += [pscustomobject]@{ Order=$chgOrder; Type='文件变动'; Summary='文件内容被修改'
                        Detail="「$name」内容已变化（$($baseMap[$name].SHA256.Substring(0,8)) → $($curMap[$name].SHA256.Substring(0,8))）"
                        Location=$name; File=$name; Sheet=''; Row=$null; Status='待人工确认'
                        Suggest='待人工确认：确认本次改动是否预期；确认无误后用 -AcceptBaseline 更新基准' }
                }
            }
            foreach ($name in $curMap.Keys) {
                if (-not $baseMap.ContainsKey($name)) {
                    # 新增文件多为业务新下的单，不算「文件被改动」；只记一条说明，避免 40+ 条噪声淹没真问题
                    if (-not $newFileList.Contains($name)) { $newFileList.Add($name) }
                }
            }
            $baselineNote = "已与基准比对（$($baseMap.Count) 个文件）"
            if ($newFileList.Count) {
                $baselineNote += "；另有 $($newFileList.Count) 个新增文件（未在基准内，不计异常），清单见「问题清单」页"
            }
        } catch {
            $baselineNote = "基准文件读取失败，已跳过文件变动检查：$($_.Exception.Message)"
        }
    } else {
        $bf = foreach ($ih in $inputHashes) {
            $fr = @($fileRows | Where-Object { $_.File -eq $ih.File } | Select-Object -First 1)[0]
            [pscustomobject]@{ File=$ih.File; Order=$(if ($fr) { $fr.Order } else { '' }); Role=$(if ($fr) { $fr.Type } else { '' }); SHA256=$ih.SHA256; Size=$ih.Size; Modified=$ih.Modified }
        }
        [pscustomobject]@{ GeneratedAt=(Get-Date).ToString('yyyy-MM-dd HH:mm:ss'); RunId=$runId; BaselineVersion=1; Files=@($bf) } |
            ConvertTo-Json -Depth 5 | Set-Content $baselinePath -Encoding UTF8
        $baselineCreated = $true
        $baselineNote = "已建立文件基准（$($inputHashes.Count) 个文件），本次不检查文件变动"
    }

    # ---------- 对照表基准指纹：正常流程下对照表不应变化 ----------
    $mappingBaseNote = ''
    $mappingBasePath = $null
    try {
        $skillDir = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $PSCommandPath -Parent }
        $mappingBasePath = Join-Path (Split-Path $skillDir -Parent) 'mapping.baseline.sha256'
    } catch {}
    if ($mappingBasePath -and $Mapping -and $mappingKind -eq 'section') {
        try {
            if (-not (Test-Path $mappingBasePath) -or $AcceptMappingBaseline) {
                Set-Content $mappingBasePath @("SHA256=$mappingHash", "MappingFile=$(Split-Path $Mapping -Leaf)", "GeneratedAt=$((Get-Date).ToString('yyyy-MM-dd HH:mm:ss'))") -Encoding UTF8
                $mappingBaseNote = '已记录对照表基准指纹'
            } else {
                $lines = @(Get-Content $mappingBasePath -Encoding UTF8)
                $old = (($lines | Where-Object { $_ -like 'SHA256=*' } | Select-Object -First 1)) -replace '^SHA256=', ''
                $oldFile = (($lines | Where-Object { $_ -like 'MappingFile=*' } | Select-Object -First 1)) -replace '^MappingFile=', ''
                $curFile = Split-Path $Mapping -Leaf
                # 基准只对同一份对照表有效；换了对照表（不同客户/批次）不误报
                if ($oldFile -and $oldFile -ne $curFile) {
                    $mappingBaseNote = "对照表基准记录的是《$oldFile》，本次使用《$curFile》，已跳过对照表变动比对"
                    $old = ''
                }
                if ($old -and $old -ne $mappingHash) {
                    $issues += [pscustomobject]@{ Order='（全局）'; Type='基准表被改动'; Summary='对照表内容被修改'
                        Detail="对照表 SHA256 由 $($old.Substring(0,8)) 变为 $($mappingHash.Substring(0,8))，本次品名映射结论可能失效"
                        Location="对照表《$(Split-Path $Mapping -Leaf)》"; File=(Split-Path $Mapping -Leaf); Sheet=$mapSheet; Row=$null; Status='待人工确认'
                        Suggest='待人工确认：确认对照表改动是否预期；若是有意更新，用 -AcceptMappingBaseline 重建基准' }
                }
            }
        } catch { $mappingBaseNote = "对照表基准写入失败（可忽略）：$($_.Exception.Message)" }
    }

    # ---------- 同一订单多张发票 ----------
    foreach ($g in ($fileRows | Where-Object { $_.Type -eq 'PI' } | Group-Object Order | Where-Object { $_.Count -gt 1 })) {
        $issues += [pscustomobject]@{ Order=$g.Name; Type='单据重复'; Summary='同一订单有多张发票'
            Detail="找到 $($g.Count) 张发票：$((@($g.Group | ForEach-Object { $_.File })) -join '、')"
            Location="$(($g.Group | ForEach-Object { $_.File }) -join '、')"; File=''; Sheet=''; Row=$null; Status='待人工确认'
            Suggest='待人工确认：确认应使用哪一张发票，删除多余的或分开核对' }
    }

    $data = [pscustomobject]@{
        Meta = [pscustomobject]@{
            Root=$Root; MappingFile=$(if ($Mapping) { Split-Path $Mapping -Leaf } else { '' }); GeneratedAt=(Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
            RunId=$runId; ScriptVersion=$scriptVersion; ActiveProfileName=$script:ActiveProfileName; StrictPowerLayout=[bool]$StrictPowerLayout; MappingSHA256=$mappingHash
            MappingAvailable=$mappingAvailable; MappingNote=$mappingNote; MappingKind=$mappingKind
            Profile=$custProfile.name; Client=$custProfile.displayName; ReportTitle=$custProfile.report.title
            InputCount=$inputHashes.Count; InputHashes=$inputHashes
            OrderPattern=$OrderPattern
            OrderPatternNote=$(if ($OrderPatternExplicit) { "本次仅检查文件名匹配「$OrderPattern」的订单段，其余文件未纳入核对" } else { '' })
            NewFilesNote=$(if ($newFileList.Count) { "另有 $($newFileList.Count) 个新增文件（未在基准内，不计异常），清单见「问题清单」页" } else { '' })
            NewFileList=@($newFileList)
            Customers=(($results | ForEach-Object { $_.Customer } | Where-Object { $_ } | Sort-Object -Unique) -join ' / ')
            OrderCount=$results.Count; TotalAmount=[math]::Round($total,2)
            P1Count=$p1.Count; P2Count=$p2.Count
            BaselinePath=$baselinePath; BaselineCreated=$baselineCreated; BaselineNote=$baselineNote
            MappingBaseline=$mappingBasePath; MappingBaselineNote=$mappingBaseNote
        }
        Orders=$results; Issues=$issues; Pending=$pending; Files=$fileRows
        MappingP1=$p1; MappingP2=$p2
    }
    if ($MapDiag) {
        $diagJson = $diagRows | ConvertTo-Json -Depth 8
        Set-Content $MapDiag $diagJson -Encoding UTF8
        Write-Output "MapDiag: $MapDiag ($($diagRows.Count) orders)"
    }
    $data | ConvertTo-Json -Depth 6 | Set-Content $Out -Encoding UTF8

    # ---------- 业务可直接阅读的对话摘要（业务不打开 Excel，直接照着念/回复） ----------
    $mapLeaf = if ($Mapping) { Split-Path $Mapping -Leaf } else { '（无）' }
    $resultByOrder = @{}
    foreach ($r in $results) { $resultByOrder[$r.Order] = $r }

    $fmtLoc = {
        param($seg, $type, $file)
        if ($seg -match '^对照表(?:\[(.+?)\])?第 (\d+) 行(?: ([A-Za-z]+) 列)?') {
            $sh = if ($Matches[1]) { $Matches[1] } else { $mapSheet }
            $colPart = if ($Matches[3]) { " $($Matches[3]) 列" } else { '' }
            return "对照表《$mapLeaf》→ 工作表「$sh」→ 第 $($Matches[2]) 行$colPart"
        }
        if ($type -eq '数量' -and $seg -match '^(.+?) \((.+)\)$') {
            return "二维表《$file》→ 工作表「$($Matches[1])」→ $($Matches[2])"
        }
        return $seg
    }

    $shortType = {
        param($t)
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
            '待甄别' { '待甄别' }
            default { $t }
        }
    }

    $pendingOrders = @($pending | ForEach-Object { $_.Order } | Select-Object -Unique)
    $badOrdersOnly = @($issues | ForEach-Object { $_.Order } | Select-Object -Unique)
    $pendingOnly = @($pendingOrders | Where-Object { $badOrdersOnly -notcontains $_ })
    $okCount = $results.Count - @($badOrdersOnly).Count - @($pendingOnly).Count

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine("# $($custProfile.report.title)")
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine("检查时间 $($data.Meta.GeneratedAt) ｜ 版本 $scriptVersion ｜ RunId $runId")
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('## 结论')
    $conc = "共检查 $($results.Count) 单：$okCount 单没问题"
    if ($badOrdersOnly.Count) { $conc += "，$($badOrdersOnly.Count) 单需要你处理" }
    if ($pendingOnly.Count) { $conc += "，$($pendingOnly.Count) 单待甄别" }
    [void]$sb.AppendLine("$conc。")
    if ($OrderPatternExplicit) { [void]$sb.AppendLine("注意：本次只检查文件名匹配「$OrderPattern」的订单段，其余文件未纳入核对。") }
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('## 需要你处理')
    if ($badOrdersOnly.Count) {
        foreach ($g in ($issues | Group-Object Order)) {
            $titles = @($g.Group | ForEach-Object { $st = & $shortType $_.Type; if (-not $_.Summary) { $st } elseif ("$($_.Summary)" -like "$st*") { "$($_.Summary)" } else { "$st（$($_.Summary)）" } } | Select-Object -Unique)
            [void]$sb.AppendLine("- $($g.Name)：$($titles -join '；')")
        }
    } else { [void]$sb.AppendLine('- 无') }
    if ($pendingOnly.Count) {
        $pendNames = @($pending | Where-Object { $pendingOnly -contains $_.Order } | ForEach-Object { $_.Order } | Select-Object -Unique)
        [void]$sb.AppendLine("- 待甄别（不计入异常）：$($pendNames -join '、')")
    }
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('## 请你反馈')
    [void]$sb.AppendLine('上面每条如果是单据写错，改完告诉我重跑；如果数据本身没问题，回复说明即可。')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine("明细见 Excel（1 页：运行情况 + 问题清单，按直径归类→光度正负→二维表填位→数量金额分组，每条给应为/实际与位置）。文件基准：$baselineNote")

    $summaryPath = Join-Path (Split-Path $Out -Parent) 'audit_summary.md'
    [System.IO.File]::WriteAllText($summaryPath, $sb.ToString(), (New-Object System.Text.UTF8Encoding($false)))

    # 运行日志：每次执行都追加一行；agent 若复用旧结果，这里不会出现新记录
    try {
        $runLog = Join-Path (Split-Path $Out -Parent) 'audit_runs.log'
        $logLine = "{0}`tRunId={1}`tVer={2}`tOrders={3}`tIssues={4}`tOut={5}" -f `
            (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'), $runId, $scriptVersion, $results.Count, $issues.Count, (Split-Path $Out -Leaf)
        Add-Content -Path $runLog -Value $logLine -Encoding UTF8
    } catch {}

    Write-Output "RunId: $runId | ScriptVersion: $scriptVersion | Inputs: $($inputHashes.Count)"

    Write-Output "Orders: $($results.Count) | Total: $([math]::Round($total,2)) | Issues: $($issues.Count)"
    $results | Select-Object Order, POProduct, PIDesc, POQty, MergeQty, PIQty, PILineCount, LineCheck, TotalCheck, PIAmount, PriceVerdict, NameVerdict, QtyVerdict | Format-Table -AutoSize -Wrap
    Write-Output "JSON: $Out"
} finally {
    $xl.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
