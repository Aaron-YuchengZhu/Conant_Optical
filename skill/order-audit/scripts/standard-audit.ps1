# Optional standard-table audit: standard table D sheet -> PI verification.
param(
    [Parameter(Mandatory = $true)][string]$StandardTable,
    [string]$PI,
    [string]$Out,
    [string]$Sheet = 'D-明细长表',
    [switch]$AssumePairToPiece,
    [switch]$KeepExampleRow,
    [double]$NameSimilarityThreshold = 0.72
)

$ErrorActionPreference = 'Stop'
$ScriptVersion = '1.1'
$Invariant = [System.Globalization.CultureInfo]::InvariantCulture
$script:Excel = $null

function Write-Utf8NoBom([string]$Path, [string]$Text) {
    $dir = Split-Path -Parent $Path
    if ($dir -and -not (Test-Path -LiteralPath $dir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }
    [System.IO.File]::WriteAllText($Path, $Text, [System.Text.UTF8Encoding]::new($false))
}

function Get-FileSha256([string]$Path) {
    $stream = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    try {
        $sha = [System.Security.Cryptography.SHA256]::Create()
        try {
            return ([System.BitConverter]::ToString($sha.ComputeHash($stream))).Replace('-', '')
        } finally {
            $sha.Dispose()
        }
    } finally {
        $stream.Dispose()
    }
}

function Convert-ToText($Value) {
    if ($null -eq $Value) { return '' }
    return "$Value".Trim()
}

function Convert-ToNumber($Value) {
    if ($null -eq $Value) { return $null }
    if ($Value -is [byte] -or $Value -is [int16] -or $Value -is [int32] -or $Value -is [int64] -or
        $Value -is [single] -or $Value -is [double] -or $Value -is [decimal]) {
        return [double]$Value
    }

    $s = "$Value".Trim()
    if (-not $s) { return $null }
    $s = $s.Replace([char]0x00A0, ' ').Replace(' ', '')
    $s = $s -replace '^[¥￥$€£]', '' -replace '[¥￥$€£]$', ''
    $s = $s -replace '[^0-9,.\-+]', ''
    if (-not $s -or $s -eq '-' -or $s -eq '+') { return $null }

    $lastComma = $s.LastIndexOf(',')
    $lastDot = $s.LastIndexOf('.')
    if ($lastComma -ge 0 -and $lastDot -ge 0) {
        if ($lastComma -gt $lastDot) {
            $s = $s.Replace('.', '').Replace(',', '.')
        } else {
            $s = $s.Replace(',', '')
        }
    } elseif ($lastComma -ge 0) {
        if ($s -match '^[+-]?\d{1,3}(,\d{3})+$') {
            $s = $s.Replace(',', '')
        } else {
            $s = $s.Replace(',', '.')
        }
    }

    $parsed = 0.0
    if ([double]::TryParse($s, [System.Globalization.NumberStyles]::Float, $Invariant, [ref]$parsed)) {
        return $parsed
    }
    return $null
}

function Get-MatrixValue($Matrix, [int]$Row, [int]$Column) {
    if ($null -eq $Matrix) { return $null }
    if ($Matrix -is [System.Array] -and $Matrix.Rank -eq 2) {
        return $Matrix[$Row, $Column]
    }
    return $Matrix
}

function Read-WorkbookMatrix([string]$Path, [string]$PreferredSheet = '') {
    if (-not (Test-Path -LiteralPath $Path)) {
        throw "文件不存在：$Path"
    }

    $wb = $script:Excel.Workbooks.Open($Path, 0, $true)
    try {
        $ws = $null
        if ($PreferredSheet) {
            foreach ($candidate in @($wb.Worksheets)) {
                if ((Convert-ToText $candidate.Name) -eq $PreferredSheet) {
                    $ws = $candidate
                    break
                }
            }
        }
        if ($null -eq $ws -and $PreferredSheet) {
            foreach ($candidate in @($wb.Worksheets)) {
                if ((Convert-ToText $candidate.Name) -like "*$PreferredSheet*") {
                    $ws = $candidate
                    break
                }
            }
        }
        if ($null -eq $ws) { $ws = $wb.Worksheets.Item(1) }

        $used = $ws.UsedRange
        $rowCount = [Math]::Max(1, [Math]::Min([int]$used.Rows.Count, 5000))
        $colCount = [Math]::Max(1, [Math]::Min([int]$used.Columns.Count, 64))
        $matrix = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($rowCount, $colCount)).Value2
        return [pscustomobject]@{
            Workbook = $wb
            Worksheet = $ws
            SheetName = $ws.Name
            RowCount = $rowCount
            ColumnCount = $colCount
            Matrix = $matrix
            KeepOpen = $true
        }
    } catch {
        $wb.Close($false)
        throw
    }
}

function Close-Workbook($Book) {
    if ($Book -and $Book.Workbook) {
        try { $Book.Workbook.Close($false) } catch {}
    }
}

function Normalize-Header([string]$Text) {
    if (-not $Text) { return '' }
    return ($Text.ToLowerInvariant() -replace '[\s《》（）()\[\]【】/／\\、,，.．:：\-_→]+', '')
}

function Normalize-Unit([string]$Unit) {
    $u = Convert-ToText $Unit
    if ($u -match '副|[Pp]air') { return '副' }
    if ($u -match '片|[Pp]iece') { return '片' }
    return $u
}

function Normalize-Name([string]$Name) {
    if (-not $Name) { return '' }
    $s = $Name.ToLowerInvariant().Replace([char]0x00A0, ' ')
    $s = $s -replace '(?<![\d.])1\.499(?![\d])', '1.50'
    $s = $s -replace '(?<![\d.])1\.49(?![\d])', '1.50'
    $s = [regex]::Replace($s, '\b(?:semi[\s-]*finished|sf)\b', ' sf ')
    $s = [regex]::Replace($s, '\b(?:uncoated|unc)\b', ' uc ')
    $s = [regex]::Replace($s, '\b(?:single[\s-]*vision)\b', ' sv ')
    $s = [regex]::Replace($s, '\b(?:flat[\s-]*top)\b', ' ft ')
    $s = [regex]::Replace($s, '\b(?:progressive)\b', ' prog ')
    $s = [regex]::Replace($s, '\b(?:finished|lens|lenses|mm)\b', ' ')
    $s = $s -replace '[￠ØøφΦ⌀]', ' '
    $s = $s -replace '[^\p{L}\p{N}.]+', ' '
    return (($s -replace '\s+', ' ').Trim())
}

function Get-NameTokens([string]$Name) {
    $normalized = Normalize-Name $Name
    if (-not $normalized) { return @() }
    return @($normalized -split '\s+' | Where-Object { $_ } | Sort-Object -Unique)
}

function Get-NameScore([string]$Left, [string]$Right) {
    $a = Normalize-Name $Left
    $b = Normalize-Name $Right
    if (-not $a -or -not $b) { return 0.0 }
    if ($a -eq $b) { return 1.0 }

    $ta = @(Get-NameTokens $Left)
    $tb = @(Get-NameTokens $Right)
    if (-not $ta.Count -or -not $tb.Count) { return 0.0 }
    $intersection = @($ta | Where-Object { $tb -contains $_ }).Count
    $union = @($ta + $tb | Sort-Object -Unique).Count
    if ($union -eq 0) { return 0.0 }
    return [Math]::Round($intersection / $union, 4)
}

function Read-StandardRows([string]$Path, [string]$PreferredSheet, [bool]$KeepExample) {
    $book = Read-WorkbookMatrix $Path $PreferredSheet
    try {
        $matrix = $book.Matrix
        $headerRow = 0
        $headerMap = @{}

        for ($r = 1; $r -le [Math]::Min($book.RowCount, 20); $r++) {
            $temp = @{}
            for ($c = 1; $c -le $book.ColumnCount; $c++) {
                $h = Normalize-Header (Convert-ToText (Get-MatrixValue $matrix $r $c))
                if ($h) { $temp[$h] = $c }
            }
            if ($temp.ContainsKey('订单编号') -and
                ($temp.ContainsKey('详细品名原文') -or $temp.ContainsKey('详细品名')) -and
                $temp.ContainsKey('数量')) {
                $headerRow = $r
                $headerMap = $temp
                break
            }
        }
        if (-not $headerRow) {
            throw "未在《$($book.SheetName)》找到 D 页表头（至少需要：订单编号、详细品名、数量）"
        }

        $aliases = @{
            Order = @('订单编号')
            SplitOrder = @('分单号')
            Customer = @('客户名称')
            Grade = @('等级')
            Delivery = @('发货日期')
            Name = @('详细品名原文', '详细品名')
            Index = @('折射率')
            Diameter1 = @('直径1')
            Diameter2 = @('直径2')
            ProductType = @('品名类型')
            Design = @('光学设计')
            Color = @('颜色')
            Process = @('工艺')
            Channel = @('通道')
            Sph = @('sph')
            Cyl = @('cyl')
            Add = @('add')
            Base = @('base')
            Eye = @('眼别')
            Zone = @('分区')
            Quantity = @('数量')
            OriginalUnit = @('原始单位')
            Pieces = @('片数')
            SourceSheet = @('来源子表')
            SourceCell = @('来源行列')
            MappingVersion = @('映射版本')
        }
        $columns = @{}
        foreach ($key in $aliases.Keys) {
            $columns[$key] = 0
            foreach ($name in $aliases[$key]) {
                if ($headerMap.ContainsKey($name)) {
                    $columns[$key] = $headerMap[$name]
                    break
                }
            }
        }

        $rows = @()
        $warnings = @()
        for ($r = $headerRow + 1; $r -le $book.RowCount; $r++) {
            $first = Convert-ToText (Get-MatrixValue $matrix $r 1)
            if ($first -match '^说明[:：]') { break }
            if (-not $first -and -not $columns.Name) { continue }

            $get = {
                param($Key)
                $col = [int]$columns[$Key]
                if ($col -gt 0) { return (Get-MatrixValue $matrix $r $col) }
                return $null
            }
            $order = Convert-ToText (& $get 'Order')
            $name = Convert-ToText (& $get 'Name')
            $quantity = Convert-ToNumber (& $get 'Quantity')
            $pieces = Convert-ToNumber (& $get 'Pieces')
            $unit = Normalize-Unit (Convert-ToText (& $get 'OriginalUnit'))
            if (-not $order -and -not $name -and $null -eq $quantity -and $null -eq $pieces) { continue }

            if (-not $KeepExample -and
                $order -eq 'IOS-326' -and
                $name -eq '1.499￠70/28平顶双光基片' -and
                (Convert-ToText (& $get 'SourceCell')) -eq '第6行/F列') {
                $warnings += "已跳过空表内置示例行（第 $r 行，IOS-326）；如为真实业务行请使用 -KeepExampleRow。"
                continue
            }

            $canonicalQty = $null
            $canonicalUnit = $unit
            $quantityNote = ''
            if ($null -ne $pieces -and $pieces -gt 0) {
                $canonicalQty = [double]$pieces
                $canonicalUnit = '片'
            } elseif ($null -ne $quantity) {
                if ($unit -eq '副' -and $AssumePairToPiece) {
                    $canonicalQty = [double]$quantity * 2
                    $canonicalUnit = '片'
                    $quantityNote = '按参数 -AssumePairToPiece 将副换算为片'
                } else {
                    $canonicalQty = [double]$quantity
                    if (-not $canonicalUnit) {
                        $canonicalUnit = ''
                        $quantityNote = '原始单位和片数均未填，单位待确认'
                    }
                }
            }

            $rows += [pscustomobject]@{
                Row = $r
                Order = $order
                SplitOrder = Convert-ToText (& $get 'SplitOrder')
                Customer = Convert-ToText (& $get 'Customer')
                Grade = Convert-ToText (& $get 'Grade')
                Delivery = Convert-ToText (& $get 'Delivery')
                Name = $name
                Index = Convert-ToText (& $get 'Index')
                Diameter1 = Convert-ToText (& $get 'Diameter1')
                Diameter2 = Convert-ToText (& $get 'Diameter2')
                ProductType = Convert-ToText (& $get 'ProductType')
                Design = Convert-ToText (& $get 'Design')
                Color = Convert-ToText (& $get 'Color')
                Process = Convert-ToText (& $get 'Process')
                Channel = Convert-ToText (& $get 'Channel')
                Sph = Convert-ToText (& $get 'Sph')
                Cyl = Convert-ToText (& $get 'Cyl')
                Add = Convert-ToText (& $get 'Add')
                Base = Convert-ToText (& $get 'Base')
                Eye = Convert-ToText (& $get 'Eye')
                Zone = Convert-ToText (& $get 'Zone')
                QuantityOriginal = $quantity
                OriginalUnit = $unit
                Pieces = $pieces
                CanonicalQuantity = $canonicalQty
                CanonicalUnit = $canonicalUnit
                QuantityNote = $quantityNote
                SourceSheet = Convert-ToText (& $get 'SourceSheet')
                SourceCell = Convert-ToText (& $get 'SourceCell')
                MappingVersion = Convert-ToText (& $get 'MappingVersion')
            }
        }

        $validation = @()
        foreach ($row in $rows) {
            if (-not $row.Name) {
                $validation += [pscustomobject]@{ Row = $row.Row; Field = '详细品名'; Message = '详细品名为空' }
            }
            if ($null -eq $row.CanonicalQuantity -or $row.CanonicalQuantity -le 0) {
                $validation += [pscustomobject]@{ Row = $row.Row; Field = '数量'; Message = '数量或片数为空/非正数' }
            }
            if (-not $row.CanonicalUnit) {
                $validation += [pscustomobject]@{ Row = $row.Row; Field = '单位'; Message = '无法确定比较单位，数量结论将降级为待确认' }
            }
        }

        return [pscustomobject]@{
            SheetName = $book.SheetName
            HeaderRow = $headerRow
            Rows = @($rows)
            Validation = @($validation)
            Warnings = @($warnings)
        }
    } finally {
        Close-Workbook $book
    }
}

function Read-PiDocument([string]$Path) {
    $book = Read-WorkbookMatrix $Path ''
    try {
        $matrix = $book.Matrix
        $headerRow = 0
        $descCol = 0
        $qtyCol = 0
        $priceCol = 0
        $amountCol = 0
        $quantityHeader = ''

        for ($r = 1; $r -le [Math]::Min($book.RowCount, 80); $r++) {
            for ($c = 1; $c -le $book.ColumnCount; $c++) {
                $text = Convert-ToText (Get-MatrixValue $matrix $r $c)
                if ($text -match '^Description\b') { $descCol = $c }
                elseif ($text -match '^Quantity\b') { $qtyCol = $c; $quantityHeader = $text }
                elseif ($text -match '^Unit\s*Price\b') { $priceCol = $c }
                elseif ($text -match '^(Total\s*Amount|Amount)\b') { $amountCol = $c }
            }
            if ($descCol -and $qtyCol -and $priceCol) {
                $headerRow = $r
                break
            }
        }
        if (-not $headerRow) {
            throw "未在 PI 中找到 Description / Quantity / Unit Price 表头：$Path"
        }
        if (-not $amountCol) { $amountCol = $priceCol + 1 }
        $piUnit = Normalize-Unit $quantityHeader

        $lines = @()
        $adjustments = @()
        $totalQty = $null
        $totalAmount = $null
        for ($r = $headerRow + 1; $r -le $book.RowCount; $r++) {
            $desc = Convert-ToText (Get-MatrixValue $matrix $r $descCol)
            $qty = Convert-ToNumber (Get-MatrixValue $matrix $r $qtyCol)
            $price = Convert-ToNumber (Get-MatrixValue $matrix $r $priceCol)
            $amount = Convert-ToNumber (Get-MatrixValue $matrix $r $amountCol)

            if ($desc -match '^(Total|总\s*计)\b') {
                $totalQty = $qty
                $totalAmount = $amount
                break
            }
            if ($desc -and $null -ne $qty -and $null -ne $price) {
                $calc = [Math]::Round([double]$qty * [double]$price, 2)
                $lines += [pscustomobject]@{
                    LineNo = $r
                    Cell = "A$r"
                    Description = $desc
                    Quantity = [double]$qty
                    QuantityUnit = $piUnit
                    UnitPrice = [double]$price
                    Amount = if ($null -ne $amount) { [double]$amount } else { $calc }
                    CalculatedAmount = $calc
                }
                continue
            }

            $isAdjustment = $false
            if ($desc -and $null -eq $qty -and $null -eq $price -and $null -ne $amount) {
                $isAdjustment = $amount -lt 0 -or $desc -match '(?i)discount|adjustment|freight|shipping|tax|折扣|优惠|运费|税|手续费'
            }
            if ($isAdjustment) {
                $adjustments += [pscustomobject]@{
                    LineNo = $r
                    Cell = "A$r"
                    Description = $desc
                    Amount = [double]$amount
                }
            }
        }

        $lineIssues = @()
        foreach ($line in $lines) {
            if ([Math]::Abs([double]$line.Amount - [double]$line.CalculatedAmount) -gt 0.02) {
                $lineIssues += [pscustomobject]@{
                    Type = '行金额'
                    Line = $line.LineNo
                    Message = "行金额 $($line.Amount) ≠ 数量×单价 $($line.CalculatedAmount)"
                }
            }
        }
        $sumLines = if ($lines.Count) { [Math]::Round(($lines | Measure-Object Amount -Sum).Sum, 2) } else { 0 }
        $sumAdjustments = if ($adjustments.Count) { [Math]::Round(($adjustments | Measure-Object Amount -Sum).Sum, 2) } else { 0 }
        $calculatedTotal = [Math]::Round($sumLines + $sumAdjustments, 2)
        if ($null -ne $totalAmount -and [Math]::Abs([double]$totalAmount - $calculatedTotal) -gt 0.02) {
            $lineIssues += [pscustomobject]@{
                Type = '总金额'
                Line = 0
                Message = "PI 总额 $totalAmount ≠ 行合计 $sumLines + 调整 $sumAdjustments = $calculatedTotal"
            }
        }
        $sumQty = if ($lines.Count) { ($lines | Measure-Object Quantity -Sum).Sum } else { 0 }
        if ($null -ne $totalQty -and [Math]::Abs([double]$totalQty - [double]$sumQty) -gt 0.0001) {
            $lineIssues += [pscustomobject]@{
                Type = '总数量'
                Line = 0
                Message = "PI 总数量 $totalQty ≠ 行数量合计 $sumQty"
            }
        }

        return [pscustomobject]@{
            Path = $Path
            SheetName = $book.SheetName
            Unit = $piUnit
            Lines = @($lines)
            Adjustments = @($adjustments)
            LineIssues = @($lineIssues)
            SumLines = $sumLines
            SumAdjustments = $sumAdjustments
            CalculatedTotal = $calculatedTotal
            TotalQuantity = $totalQty
            SumQuantity = $sumQty
            TotalAmount = $totalAmount
        }
    } finally {
        Close-Workbook $book
    }
}

function Test-UnitComparable([string]$StandardUnit, [string]$PiUnit) {
    if (-not $StandardUnit -or -not $PiUnit) { return $false }
    return $StandardUnit -eq $PiUnit
}

$standardPath = (Resolve-Path -LiteralPath $StandardTable).Path
$piPath = if ($PI) { (Resolve-Path -LiteralPath $PI).Path } else { '' }
if (-not $Out) {
    $Out = Join-Path (Split-Path -Parent $standardPath) 'standard_audit.json'
} elseif (-not [System.IO.Path]::IsPathRooted($Out)) {
    $Out = Join-Path (Get-Location).Path $Out
}
$outDir = Split-Path -Parent $Out
if (-not (Test-Path -LiteralPath $outDir)) { New-Item -ItemType Directory -Path $outDir -Force | Out-Null }

$script:Excel = New-Object -ComObject Excel.Application
$script:Excel.Visible = $false
$script:Excel.DisplayAlerts = $false
try {
    $standard = Read-StandardRows $standardPath $Sheet ([bool]$KeepExampleRow)
    $piResult = if ($piPath) { Read-PiDocument $piPath } else { $null }

    $groupMap = @{}
    foreach ($row in $standard.Rows) {
        $key = Normalize-Name $row.Name
        if (-not $key) { $key = "__row_$($row.Row)" }
        if (-not $groupMap.ContainsKey($key)) {
            $groupMap[$key] = [pscustomobject]@{
                Key = $key
                Name = $row.Name
                Rows = @()
                Quantity = 0.0
                Unit = $row.CanonicalUnit
                HasInvalidQuantity = $false
            }
        }
        $group = $groupMap[$key]
        $group.Rows += $row
        if ($null -ne $row.CanonicalQuantity -and $row.CanonicalQuantity -gt 0) {
            $group.Quantity += [double]$row.CanonicalQuantity
        } else {
            $group.HasInvalidQuantity = $true
        }
        if ($group.Unit -ne $row.CanonicalUnit) { $group.Unit = '' }
    }
    $groups = @($groupMap.Values | Sort-Object Name)

    $issues = @()
    if ($standard.Rows.Count -eq 0) {
        $issues += [pscustomobject]@{
            Type = '标准表明细'
            Verdict = '待确认'
            Detail = 'D 页没有有效明细行（示例行不会计入业务数据）'
            Location = "$($standard.SheetName)"
        }
    }
    foreach ($validation in $standard.Validation) {
        $issues += [pscustomobject]@{
            Type = '标准表字段'
            Verdict = '待确认'
            Detail = "D 页第 $($validation.Row) 行：$($validation.Field) - $($validation.Message)"
            Location = "$($standard.SheetName)!$($validation.Row) 行"
        }
    }

    $matches = @()
    $matchedPiIndexes = @{}
    if ($piResult) {
        $lineAggregates = @{}
        foreach ($group in $groups) {
            $candidates = @()
            for ($i = 0; $i -lt $piResult.Lines.Count; $i++) {
                $line = $piResult.Lines[$i]
                $score = Get-NameScore $group.Name $line.Description
                $candidates += [pscustomobject]@{ Index = $i; Line = $line; Score = $score }
            }
            $ranked = @($candidates | Sort-Object Score -Descending)
            $best = if ($ranked.Count) { $ranked[0] } else { $null }
            $second = if ($ranked.Count -gt 1) { $ranked[1] } else { $null }
            $matchStatus = '未匹配'
            $matchNote = '标准表产品未匹配到 PI 商品行（可能需要补齐客户/发票品名映射）'

            if ($best -and $best.Score -ge $NameSimilarityThreshold) {
                if ($second -and $best.Score -lt 0.999 -and ($best.Score - $second.Score) -lt 0.03) {
                    $matchStatus = '歧义'
                    $matchNote = "候选分数接近：$([Math]::Round($best.Score, 2)) / $([Math]::Round($second.Score, 2))"
                } else {
                    $matchStatus = '已匹配'
                    $matchNote = ''
                }
            }

            $piLine = if ($matchStatus -eq '已匹配') { $best.Line } else { $null }
            $record = [pscustomobject]@{
                StandardName = $group.Name
                StandardRows = @($group.Rows.Row)
                StandardQuantity = $group.Quantity
                StandardUnit = $group.Unit
                MatchStatus = $matchStatus
                MatchScore = if ($best) { $best.Score } else { 0 }
                PiLine = if ($piLine) { $piLine.LineNo } else { $null }
                PiDescription = if ($piLine) { $piLine.Description } else { '' }
                PiQuantity = if ($piLine) { $piLine.Quantity } else { $null }
                PiUnit = if ($piLine) { $piLine.QuantityUnit } else { '' }
                QuantityVerdict = '待确认'
                QuantityNote = $matchNote
            }

            if ($piLine) {
                $matchedPiIndexes[$best.Index] = $true
                if ($group.HasInvalidQuantity) {
                    $record.QuantityNote = '标准表存在无效数量'
                } elseif (-not (Test-UnitComparable $group.Unit $piLine.QuantityUnit)) {
                    $record.QuantityNote = "单位不可直接比较：标准表「$($group.Unit)」/ PI「$($piLine.QuantityUnit)」"
                } else {
                    if (-not $lineAggregates.ContainsKey($best.Index)) {
                        $lineAggregates[$best.Index] = [pscustomobject]@{
                            Quantity = 0.0
                            Records = @()
                        }
                    }
                    $aggregate = $lineAggregates[$best.Index]
                    $aggregate.Quantity += [double]$group.Quantity
                    $aggregate.Records += $record
                }
            }
            $matches += $record
        }

        foreach ($piIndex in $lineAggregates.Keys) {
            $aggregate = $lineAggregates[$piIndex]
            $piLine = $piResult.Lines[$piIndex]
            $standardQty = [Math]::Round($aggregate.Quantity, 4)
            $piQty = [Math]::Round([double]$piLine.Quantity, 4)
            foreach ($record in @($aggregate.Records)) {
                if ([Math]::Abs($standardQty - $piQty) -le 0.0001) {
                    $record.QuantityVerdict = '一致'
                    $record.QuantityNote = ''
                } else {
                    $record.QuantityVerdict = '不一致'
                    $record.QuantityNote = "标准表合计 $standardQty，PI $piQty，差 $([Math]::Round($standardQty - $piQty, 4))"
                }
            }
        }

        foreach ($record in $matches) {
            if ($record.QuantityVerdict -eq '不一致') {
                $issues += [pscustomobject]@{
                    Type = '数量'
                    Verdict = '不一致'
                    Detail = "$($record.StandardName)：$($record.QuantityNote)"
                    Location = "标准表 $($standard.SheetName) 第 $((@($record.StandardRows)) -join '/') 行；PI 第 $($record.PiLine) 行"
                }
            } elseif ($record.QuantityVerdict -eq '待确认') {
                $issues += [pscustomobject]@{
                    Type = '数量'
                    Verdict = '待确认'
                    Detail = "$($record.StandardName)：$($record.QuantityNote)"
                    Location = "标准表 $($standard.SheetName) 第 $((@($record.StandardRows)) -join '/') 行"
                }
            }
        }

        for ($i = 0; $i -lt $piResult.Lines.Count; $i++) {
            if (-not $matchedPiIndexes.ContainsKey($i)) {
                $line = $piResult.Lines[$i]
                $issues += [pscustomobject]@{
                    Type = 'PI商品'
                    Verdict = '待确认'
                    Detail = "PI 商品行未在标准表中找到对应项：$($line.Description)"
                    Location = "PI $($piResult.SheetName) 第 $($line.LineNo) 行"
                }
            }
        }
        foreach ($lineIssue in $piResult.LineIssues) {
            $issues += [pscustomobject]@{
                Type = "PI-$($lineIssue.Type)"
                Verdict = '不一致'
                Detail = $lineIssue.Message
                Location = if ($lineIssue.Line -gt 0) { "PI $($piResult.SheetName) 第 $($lineIssue.Line) 行" } else { "PI $($piResult.SheetName) 合计区" }
            }
        }
    }

    $quantityIssues = @($issues | Where-Object { $_.Type -eq '数量' })
    $hardIssues = @($issues | Where-Object { $_.Verdict -eq '不一致' })
    $pendingIssues = @($issues | Where-Object { $_.Verdict -eq '待确认' })
    if ($hardIssues.Count) {
        $verdict = '不一致'
    } elseif ($pendingIssues.Count) {
        $verdict = '待确认'
    } else {
        $verdict = '一致'
    }
    if (-not $piResult) {
        $verdict = if ($pendingIssues.Count) { '待确认' } else { '一致（未核对PI）' }
    }

    $scriptHash = Get-FileSha256 $PSCommandPath
    $inputHashes = @(
        [pscustomobject]@{ File = [System.IO.Path]::GetFileName($standardPath); SHA256 = (Get-FileSha256 $standardPath); Role = 'StandardTable' }
    )
    if ($piPath) {
        $inputHashes += [pscustomobject]@{ File = [System.IO.Path]::GetFileName($piPath); SHA256 = (Get-FileSha256 $piPath); Role = 'PI' }
    }
    $optionSalt = (@(
        "AssumePairToPiece=$([bool]$AssumePairToPiece)"
        "KeepExampleRow=$([bool]$KeepExampleRow)"
        "NameSimilarityThreshold=$($NameSimilarityThreshold.ToString('0.####', $Invariant))"
        "Sheet=$Sheet"
    ) -join '|')
    $runId = [System.BitConverter]::ToString(
        [System.Security.Cryptography.SHA256]::HashData(
            [System.Text.Encoding]::UTF8.GetBytes(($scriptHash + ($inputHashes.SHA256 -join '') + $ScriptVersion + $optionSalt))
        )
    ).Replace('-', '').Substring(0, 12).ToLowerInvariant()

    $result = [pscustomobject]@{
        Meta = [pscustomobject]@{
            StandardTable = $standardPath
            PI = $piPath
            Sheet = $standard.SheetName
            GeneratedAt = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
            RunId = $runId
            ScriptVersion = $ScriptVersion
            ScriptSHA256 = $scriptHash
            InputHashes = @($inputHashes)
            PairToPieceAssumed = [bool]$AssumePairToPiece
            KeepExampleRow = [bool]$KeepExampleRow
            NameSimilarityThreshold = $NameSimilarityThreshold
            OptionSalt = $optionSalt
        }
        Summary = [pscustomobject]@{
            Verdict = $verdict
            StandardRows = $standard.Rows.Count
            StandardGroups = $groups.Count
            PiLines = if ($piResult) { $piResult.Lines.Count } else { 0 }
            MatchedGroups = @($matches | Where-Object { $_.MatchStatus -eq '已匹配' }).Count
            QuantityMismatches = @($matches | Where-Object { $_.QuantityVerdict -eq '不一致' }).Count
            PendingItems = $pendingIssues.Count
            HardIssues = $hardIssues.Count
            PiLineArithmetic = if ($piResult) { if (@($piResult.LineIssues).Count) { '不一致' } else { '一致' } } else { '未核对' }
        }
        Warnings = @($standard.Warnings)
        Validation = @($standard.Validation)
        StandardRows = @($standard.Rows)
        Groups = @($groups | ForEach-Object {
            [pscustomobject]@{
                Name = $_.Name
                Rows = @($_.Rows.Row)
                Quantity = $_.Quantity
                Unit = $_.Unit
            }
        })
        PI = $piResult
        Matches = @($matches)
        Issues = @($issues)
    }

    Write-Utf8NoBom $Out (($result | ConvertTo-Json -Depth 12) + [Environment]::NewLine)

    $summaryPath = [System.IO.Path]::ChangeExtension($Out, '.md')
    $lines = @(
        '# 标准表核对摘要',
        '',
        "- RunId：``$runId``",
        "- 标准表：``$standardPath``",
        "- PI：$(if ($piPath) { '`' + $piPath + '`' } else { '未提供' })",
        "- 结论：**$verdict**",
        "- 标准表有效行：$($standard.Rows.Count)；产品组：$($groups.Count)；PI 商品行：$(if ($piResult) { $piResult.Lines.Count } else { 0 })",
        "- 已匹配产品组：$($result.Summary.MatchedGroups)；数量不一致：$($result.Summary.QuantityMismatches)；待确认：$($result.Summary.PendingItems)",
        '',
        '## 需要处理',
        ''
    )
    if ($issues.Count) {
        foreach ($issue in $issues) {
            $lines += "- [$($issue.Verdict)] $($issue.Detail)（$($issue.Location)）"
        }
    } else {
        $lines += '- 无。'
    }
    if ($standard.Warnings.Count) {
        $lines += ''
        $lines += '## 提示'
        $lines += ''
        foreach ($warning in $standard.Warnings) { $lines += "- $warning" }
    }
    $lines += ''
    $lines += '> PI 价格口径：当前仅核对行金额、总金额和调整行勾稽；标准表没有价格字段，因此不执行标准表与 PI 的逐项单价比较。'
    Write-Utf8NoBom $summaryPath (($lines -join [Environment]::NewLine) + [Environment]::NewLine)

    Write-Output "Standard audit complete: $verdict"
    Write-Output "JSON: $Out"
    Write-Output "Summary: $summaryPath"
    Write-Output "RunId: $runId"
} finally {
    if ($script:Excel) {
        try { $script:Excel.Quit() } catch {}
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($script:Excel) | Out-Null } catch {}
        $script:Excel = $null
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}
