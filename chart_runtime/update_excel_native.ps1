param(
    [Parameter(Mandatory = $true)]
    [string]$WorkbookPath,

    [Parameter(Mandatory = $true)]
    [string]$PayloadPath
)

$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"
. (Join-Path $PSScriptRoot "native_chart_export.ps1")

$xlUp = -4162
$xlShiftDown = -4121
$xlCalculationAutomatic = -4105
$xlCalculationDone = 0
$xlScreen = 1
$xlBitmap = 2
$xlPrinter = 2
$xlPicture = -4147
$xlVertical = -4166
$xlHorizontal = -4128

Add-Type -AssemblyName System.Drawing
if (-not ([System.Management.Automation.PSTypeName]"ExcelScreenCaptureNative").Type) {
    Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class ExcelScreenCaptureNative {
    [DllImport("user32.dll")]
    public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")]
    public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
}
"@
}

$yearChar = [char]0x5E74
$monthChar = [char]0x6708
$dayChar = [char]0x65E5
$cumulativeText = ([string][char]0x7D2F) + [char]0x8BA1
$samePeriodText = ([string][char]0x540C) + [char]0x671F
$notePrefix = ([string][char]0x5907) + [char]0x6CE8 + [char]0xFF1A
$rankingProcessSheet = (
    ([string][char]0x5730) + [char]0x5E02 + [char]0x5168 +
    [char]0x7701 + [char]0x6392 + [char]0x540D + [char]0x5904 +
    [char]0x7406 + [char]0x8FC7 + [char]0x7A0B
)

# [BEGINNER-GUIDE] 函数 Release-ComObject
# 用途：封装当前脚本中的一组相关 PowerShell 操作。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
# ── Excel COM 基础写入与排序 ──
function Release-ComObject {
    param([object]$Object)
    if ($null -ne $Object) {
        try {
            [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($Object)
        }
        catch {
        }
    }
}

# [BEGINNER-GUIDE] 函数 Format-ChineseDate
# 用途：封装当前脚本中的一组相关 PowerShell 操作。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Format-ChineseDate {
    param([string]$IsoDate)
    $parts = $IsoDate.Split("-")
    return "$([int]$parts[0])$yearChar$([int]$parts[1])$monthChar$([int]$parts[2])$dayChar"
}

# [BEGINNER-GUIDE] 函数 Normalize-ChineseDateText
# 用途：封装当前脚本中的一组相关 PowerShell 操作。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Normalize-ChineseDateText {
    param([string]$DateText)
    $matches = [regex]::Matches($DateText, "\d+")
    if ($matches.Count -ge 3) {
        return "$([int]$matches[0].Value)$yearChar$([int]$matches[1].Value)$monthChar$([int]$matches[2].Value)$dayChar"
    }
    return $DateText
}

# [BEGINNER-GUIDE] 函数 New-Matrix
# 用途：创建后续步骤需要的对象或数据结构。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function New-Matrix {
    param(
        [int]$Rows,
        [int]$Columns
    )
    return New-Object "object[,]" $Rows, $Columns
}

# [BEGINNER-GUIDE] 函数 Set-CellValue
# 用途：更新工作簿、图表、对象或运行状态。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Set-CellValue {
    param(
        [object]$Sheet,
        [int]$Row,
        [int]$Column,
        [object]$Value
    )
    $cell = $Sheet.Cells.Item($Row, $Column)
    try {
        try {
            if ($null -eq $Value) {
                $cell.ClearContents()
            }
            elseif (
                $Value -is [byte] -or $Value -is [int16] -or
                $Value -is [int] -or $Value -is [long] -or
                $Value -is [single] -or $Value -is [double] -or
                $Value -is [decimal]
            ) {
                $cell.Value = [double]$Value
            }
            else {
                # Value2 can bind a cell as String after an array formula is
                # cleared; Value keeps Excel's Variant conversion semantics.
                $cell.Value = $Value
            }
        }
        catch {
            throw "Excel cell write failed at row $Row, column $Column`: $($_.Exception.Message)"
        }
    }
    finally {
        Release-ComObject $cell
    }
}

# [BEGINNER-GUIDE] 函数 Set-CellFormula
# 用途：更新工作簿、图表、对象或运行状态。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Set-CellFormula {
    param(
        [object]$Sheet,
        [int]$Row,
        [int]$Column,
        [string]$Formula
    )
    $cell = $Sheet.Cells.Item($Row, $Column)
    try {
        $cell.Formula = $Formula
    }
    finally {
        Release-ComObject $cell
    }
}

# [BEGINNER-GUIDE] 函数 Get-Rank
# 用途：读取或查找后续步骤需要的数据/对象。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Get-Rank {
    param(
        [object[]]$Rows,
        [string]$Field,
        [double]$Current,
        [bool]$Descending
    )
    $better = 0
    foreach ($row in $Rows) {
        $rankingValue = [double]$row.$Field
        if (($Descending -and $rankingValue -gt $Current) -or ((-not $Descending) -and $rankingValue -lt $Current)) {
            $better += 1
        }
    }
    return $better + 1
}

# [BEGINNER-GUIDE] 函数 Get-SortedCities
# 用途：读取或查找后续步骤需要的数据/对象。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Get-SortedCities {
    param([object]$Section)
    $province = [string]$env:PROVINCE_NAME
    $target = [string]$env:TARGET_CITY
    return @(
        $Section.rows |
            Where-Object { [string]$_.city -ne $province } |
            Sort-Object `
                @{ Expression = { [double]$_.pm25_current }; Ascending = $true },
                @{ Expression = { if ([string]$_.city -eq $target) { 0 } else { 1 } }; Ascending = $true }
    )
}

# [BEGINNER-GUIDE] 函数 Import-CityDailyData
# 用途：封装当前脚本中的一组相关 PowerShell 操作。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
# ── 城市、小时和剔沙资料导入 ──
function Import-CityDailyData {
    param(
        [object]$Excel,
        [object]$Workbook,
        [object]$Payload
    )
    if ($null -eq $Payload.source_files) {
        Write-Output "No source_files in payload; city daily source sheet was not replaced."
        return
    }

    $sourcePaths = @()
    foreach ($candidate in @($Payload.source_files.reviewed, $Payload.source_files.raw)) {
        if ($null -ne $candidate -and [string]$candidate -ne "" -and (Test-Path -LiteralPath ([string]$candidate))) {
            $sourcePaths += [string]$candidate
        }
    }
    if ($sourcePaths.Count -eq 0) {
        Write-Output "No city daily XLS files found; city daily source sheet was not replaced."
        return
    }

    $targetSheet = $Workbook.Worksheets.Item([string]$env:SHEET_CITY_DAILY)
    try {
        try {
            if ($targetSheet.FilterMode) {
                $targetSheet.ShowAllData()
            }
        }
        catch {
        }

        $lastCell = $targetSheet.Cells.Item($targetSheet.Rows.Count, 6)
        $lastRow = $lastCell.End($xlUp).Row
        Release-ComObject $lastCell

        $year = [string]$Payload.year.current_year
        $dateRange = $targetSheet.Range("F2:F$lastRow")
        $dateValues = $dateRange.Value2
        Release-ComObject $dateRange
        $yearRows = @()
        if ($lastRow -ge 2) {
            for ($index = 1; $index -le ($lastRow - 1); $index += 1) {
                $value = [string]$dateValues[$index, 1]
                if ($value.StartsWith($year)) {
                    $yearRows += ($index + 1)
                }
            }
        }

        if ($yearRows.Count -gt 0) {
            $firstExisting = [int]$yearRows[0]
            $lastExisting = [int]$yearRows[-1]
            if (($lastExisting - $firstExisting + 1) -ne $yearRows.Count) {
                throw "Current-year rows in the city daily source sheet are not contiguous."
            }
            $deleteRange = $targetSheet.Range("A${firstExisting}:A${lastExisting}").EntireRow
            $deleteRange.Delete()
            Release-ComObject $deleteRange
        }

        $sourceBooks = @()
        $sourceMatrices = @()
        $totalRows = 0
        try {
            foreach ($sourcePath in $sourcePaths) {
                $sourceBook = $Excel.Workbooks.Open($sourcePath, 0, $true)
                $sourceBooks += $sourceBook
                $sourceSheet = $sourceBook.Worksheets.Item(1)
                $sourceLastCell = $sourceSheet.Cells.Item($sourceSheet.Rows.Count, 1)
                $sourceLastRow = $sourceLastCell.End($xlUp).Row
                Release-ComObject $sourceLastCell
                if ($sourceLastRow -lt 3) {
                    Release-ComObject $sourceSheet
                    continue
                }
                $sourceRowCount = $sourceLastRow - 2
                $sourceRange = $sourceSheet.Range("A3:N$sourceLastRow")
                $sourceValues = $sourceRange.Value2
                $validRows = @()
                for ($row = 1; $row -le $sourceRowCount; $row += 1) {
                    $city = [string]$sourceValues[$row, 1]
                    $dateText = [string]$sourceValues[$row, 4]
                    if (
                        -not [string]::IsNullOrWhiteSpace($city) -and
                        $city -notmatch "编辑|审核" -and
                        $dateText -match "\d{4}.*\d{1,2}.*\d{1,2}"
                    ) {
                        $validRows += $row
                    }
                }
                if ($validRows.Count -gt 0) {
                    $sourceMatrices += [pscustomobject]@{
                        Values = $sourceValues
                        ValidRows = $validRows
                    }
                    $totalRows += $validRows.Count
                }
                Release-ComObject $sourceRange
                Release-ComObject $sourceSheet
            }

            if ($totalRows -le 0) {
                throw "City daily XLS files contained no data rows."
            }

            $insertRange = $targetSheet.Range("A2:A$($totalRows + 1)").EntireRow
            $insertRange.Insert($xlShiftDown)
            Release-ComObject $insertRange

            $dataMatrix = New-Matrix -Rows $totalRows -Columns 14
            $flagMatrix = New-Matrix -Rows $totalRows -Columns 2
            $targetRow = 2
            $flagIndex = 0
            foreach ($sourceMatrix in $sourceMatrices) {
                $values = $sourceMatrix.Values
                foreach ($row in @($sourceMatrix.ValidRows)) {
                    $city = [string]$values[$row, 1]
                    $dateText = [string]$values[$row, 4]
                    for ($column = 1; $column -le 14; $column += 1) {
                        # PowerShell 会把 ``$flagIndex, $column - 1`` 解析为
                        # ``@($flagIndex, $column) - 1``，从而对 Object[] 做减法。
                        # 二维数组的第二个下标必须显式加括号。
                        $dataMatrix[$flagIndex, ($column - 1)] = $values[$row, $column]
                    }
                    $flagMatrix[$flagIndex, 0] = (Normalize-ChineseDateText $dateText) + $city
                    $flagMatrix[$flagIndex, 1] = $city + $dateText
                    $flagIndex += 1
                }
            }
            # 修正和Excel人工值在Python端已合并为唯一的effective payload。
            # 此处只保留官方源数据工作表供追溯，不再根据审计记录改写原始值。
            $destination = $targetSheet.Range("C2:P$($totalRows + 1)")
            $destination.Value2 = $dataMatrix
            Release-ComObject $destination
            $flagRange = $targetSheet.Range("A2:B$($totalRows + 1)")
            $flagRange.Value2 = $flagMatrix
            Release-ComObject $flagRange
            Write-Output "City daily source sheet replaced: $totalRows current-year rows."
        }
        finally {
            foreach ($sourceBook in $sourceBooks) {
                try {
                    $sourceBook.Close($false)
                }
                catch {
                }
                Release-ComObject $sourceBook
            }
        }
    }
    finally {
        Release-ComObject $targetSheet
    }
}

# [BEGINNER-GUIDE] 函数 Import-HourlyData
# 用途：封装当前脚本中的一组相关 PowerShell 操作。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Import-HourlyData {
    param(
        [object]$Excel,
        [object]$Workbook,
        [object]$Payload
    )
    if ($null -eq $Payload.source_files -or $null -eq $Payload.source_files.hourly) {
        Write-Output "No hourly source file in payload; hourly source sheet was not replaced."
        return
    }
    $sourcePath = [string]$Payload.source_files.hourly
    if (-not (Test-Path -LiteralPath $sourcePath)) {
        Write-Output "Hourly source file does not exist; hourly source sheet was not replaced."
        return
    }

    $sourceBook = $null
    $sourceSheet = $null
    $targetSheet = $null
    try {
        $sourceBook = $Excel.Workbooks.Open($sourcePath, 0, $true)
        $sourceSheet = $sourceBook.Worksheets.Item(1)
        $sourceLastCell = $sourceSheet.Cells.Item($sourceSheet.Rows.Count, 1)
        $sourceLastRow = $sourceLastCell.End($xlUp).Row
        Release-ComObject $sourceLastCell
        if ($sourceLastRow -lt 3) {
            throw "Hourly XLS file contained no data rows."
        }
        $rowCount = $sourceLastRow - 2
        $sourceRange = $sourceSheet.Range("A3:L$sourceLastRow")
        $values = $sourceRange.Value2
        Release-ComObject $sourceRange

        $targetSheet = $Workbook.Worksheets.Item([string]$env:SHEET_HOURLY_SOURCE)
        $targetSheet.Range("A2:L2000").ClearContents()
        $destination = $targetSheet.Range("A2:L$($rowCount + 1)")
        $destination.Value2 = $values
        Release-ComObject $destination
        Write-Output "Hourly source sheet replaced: $rowCount rows."
    }
    finally {
        if ($null -ne $sourceBook) {
            try {
                $sourceBook.Close($false)
            }
            catch {
            }
        }
        Release-ComObject $sourceSheet
        Release-ComObject $sourceBook
        Release-ComObject $targetSheet
    }
}

# [BEGINNER-GUIDE] 函数 Import-DustTransferData
# 用途：封装当前脚本中的一组相关 PowerShell 操作。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Import-DustTransferData {
    param(
        [object]$Excel,
        [object]$Workbook,
        [object]$Payload
    )
    if ($null -eq $Payload.source_files) {
        Write-Output "No source_files in payload; prior-period transfer tables were not replaced."
        return
    }
    $items = @(
        [pscustomobject]@{
            Path = [string]$Payload.source_files.prior_year_dust
            StartRow = 2
        },
        [pscustomobject]@{
            Path = [string]$Payload.source_files.prior_month_dust
            StartRow = 19
        }
    )
    $targetSheet = $Workbook.Worksheets.Item([string]$env:SHEET_TRANSFER)
    try {
        foreach ($item in $items) {
            if ([string]::IsNullOrWhiteSpace($item.Path) -or -not (Test-Path -LiteralPath $item.Path)) {
                throw "A required prior-period dust XLS file is missing."
            }
            $sourceBook = $null
            $sourceSheet = $null
            $sourceRange = $null
            $destination = $null
            try {
                $sourceBook = $Excel.Workbooks.Open($item.Path, 0, $true)
                $sourceSheet = $sourceBook.Worksheets.Item(1)
                $used = $sourceSheet.UsedRange
                $rowCount = [int]$used.Rows.Count
                $columnCount = [int]$used.Columns.Count
                if ($rowCount -lt 15 -or $columnCount -lt 28) {
                    throw "Prior-period dust XLS shape is smaller than the original transfer table."
                }
                $sourceRange = $sourceSheet.Range("A1:AB$rowCount")
                $values = $sourceRange.Value2
                $endRow = [int]$item.StartRow + $rowCount - 1
                $targetSheet.Range("A$($item.StartRow):AB$endRow").ClearContents()
                $destination = $targetSheet.Range("A$($item.StartRow):AB$endRow")
                $destination.Value2 = $values
                Write-Output "Prior-period transfer table copied to row $($item.StartRow): $rowCount rows."
                Release-ComObject $used
            }
            finally {
                if ($null -ne $sourceBook) {
                    try {
                        $sourceBook.Close($false)
                    }
                    catch {
                    }
                }
                Release-ComObject $destination
                Release-ComObject $sourceRange
                Release-ComObject $sourceSheet
                Release-ComObject $sourceBook
            }
        }
    }
    finally {
        Release-ComObject $targetSheet
    }
}

# [BEGINNER-GUIDE] 函数 Write-SortedCalculatedSection
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
# ── 累计表及校验 ──
function Write-SortedCalculatedSection {
    param(
        [object]$Sheet,
        [object]$Section,
        [string]$SourceCityRange,
        [string]$SourceProvinceRange,
        [int]$ProcessStartRow,
        [int]$FinalStartRow,
        [int]$TitleRow,
        [bool]$Monthly
    )
    foreach ($startRow in @($ProcessStartRow, $FinalStartRow)) {
        $anchor = $Sheet.Cells.Item($startRow, 4)
        $anchorFormula = [string]$anchor.Formula
        Release-ComObject $anchor
        if ([string]::IsNullOrWhiteSpace($anchorFormula)) {
            throw "Template calculation formula is missing at D$startRow. Restore the official hbk template."
        }
        if ($startRow -eq $FinalStartRow -and $anchorFormula -notmatch "SORTBY") {
            throw "Template automatic-sort formula is missing at D$startRow. Restore the official hbk template."
        }
    }

    Set-CellValue $Sheet $TitleRow 4 "$(Format-ChineseDate $Section.start_date)~$(Format-ChineseDate $Section.end_date)"
    $currentYear = [int]$Section.current_year
    $priorYear = [int]$Section.prior_year
    $headerRow = $TitleRow + 2
    $currentPrefix = if ($Monthly) { "$currentYear$yearChar$monthChar" } else { "$currentYear$yearChar" }
    $priorPrefix = if ($Monthly) { "$priorYear$yearChar$monthChar" } else { "$priorYear$yearChar" }
    Set-CellValue $Sheet $headerRow 5 "$currentPrefix`n$cumulativeText"
    Set-CellValue $Sheet $headerRow 7 "$priorPrefix`n$samePeriodText"
    Set-CellValue $Sheet $headerRow 10 "$currentPrefix`n$cumulativeText"
    Set-CellValue $Sheet $headerRow 12 "$priorPrefix`n$samePeriodText"
    # Keep the original template note unchanged.
    Write-Output "Calculated section formulas preserved at rows $ProcessStartRow and $FinalStartRow; no static overwrite."
}

# [BEGINNER-GUIDE] 函数 Write-AccumulationSection
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Write-AccumulationSection {
    param(
        [object]$Sheet,
        [object]$Section,
        [int]$StartRow,
        [bool]$Monthly
    )
    $cities = @(Get-SortedCities $Section)
    $provinceName = [string]$env:PROVINCE_NAME
    $targetCity = [string]$env:TARGET_CITY
    $province = @($Section.rows | Where-Object { [string]$_.city -eq $provinceName })[0]
    if ($cities.Count -ne 11 -or $null -eq $province) {
        throw "Accumulation data must contain 11 cities and one province row."
    }

    $firstDataRow = $StartRow + 3
    $lastCityRow = $firstDataRow + 10
    $provinceRow = $lastCityRow + 1

    # Newer official templates store the sorted city block as one array formula.
    # Excel rejects per-cell writes until the complete array is cleared. The
    # published block is replaced below from the independently checked payload.
    $arrayAnchor = $Sheet.Cells.Item($firstDataRow, 4)
    $arrayRange = $null
    try {
        if ([bool]$arrayAnchor.HasArray) {
            $arrayRange = $arrayAnchor.CurrentArray
            $arrayRange.ClearContents()
        }
    }
    finally {
        Release-ComObject $arrayRange
        Release-ComObject $arrayAnchor
    }

    Set-CellValue $Sheet $StartRow 4 "$(Format-ChineseDate $Section.start_date)~$(Format-ChineseDate $Section.end_date)"
    $currentYear = [int]$Section.current_year
    $priorYear = [int]$Section.prior_year
    $currentPrefix = if ($Monthly) { "$currentYear$yearChar$monthChar" } else { "$currentYear$yearChar" }
    $priorPrefix = if ($Monthly) { "$priorYear$yearChar$monthChar" } else { "$priorYear$yearChar" }
    Set-CellValue $Sheet ($StartRow + 2) 5 "$currentPrefix`n$cumulativeText"
    Set-CellValue $Sheet ($StartRow + 2) 7 "$priorPrefix`n$samePeriodText"
    Set-CellValue $Sheet ($StartRow + 2) 10 "$currentPrefix`n$cumulativeText"
    Set-CellValue $Sheet ($StartRow + 2) 12 "$priorPrefix`n$samePeriodText"

    $cityRange = $Sheet.Range("D${firstDataRow}:O${lastCityRow}")
    try {
        $cityRange.Interior.Color = 16777215
        $cityRange.Font.Color = 0
        $cityRange.Font.Bold = $false
    }
    catch {
        throw "Excel publish-area formatting failed at D${firstDataRow}:O${lastCityRow}: $($_.Exception.Message)"
    }
    finally {
        Release-ComObject $cityRange
    }

    for ($index = 0; $index -lt $cities.Count; $index += 1) {
        $row = $cities[$index]
        $excelRow = $firstDataRow + $index
        $pmCurrent = [double]$row.pm25_current
        $growth = [double]$row.pm25_growth
        $goodCurrent = [double]$row.good_current
        $goodChange = [double]$row.good_change
        $values = @(
            [string]$row.city,
            $pmCurrent,
            (Get-Rank $cities "pm25_current" $pmCurrent $false),
            [double]$row.pm25_prior,
            $growth,
            (Get-Rank $cities "pm25_growth" $growth $false),
            $goodCurrent,
            (Get-Rank $cities "good_current" $goodCurrent $true),
            [double]$row.good_prior,
            $goodChange,
            (Get-Rank $cities "good_change" $goodChange $true),
            [int]$row.pollution_days
        )
        for ($columnOffset = 0; $columnOffset -lt $values.Count; $columnOffset += 1) {
            Set-CellValue $Sheet $excelRow (4 + $columnOffset) $values[$columnOffset]
        }
        if ([string]$row.city -eq $targetCity) {
            $highlight = $Sheet.Range("D${excelRow}:O${excelRow}")
            $highlight.Interior.Color = 65535
            $highlight.Font.Color = 255
            $highlight.Font.Bold = $true
            Release-ComObject $highlight
        }
    }

    $provinceValues = @(
        [string]$province.city,
        [double]$province.pm25_current,
        $null,
        [double]$province.pm25_prior,
        [double]$province.pm25_growth,
        $null,
        [double]$province.good_current,
        $null,
        [double]$province.good_prior,
        [double]$province.good_change,
        $null,
        [int]$province.pollution_days
    )
    for ($columnOffset = 0; $columnOffset -lt $provinceValues.Count; $columnOffset += 1) {
        Set-CellValue $Sheet $provinceRow (4 + $columnOffset) $provinceValues[$columnOffset]
    }
    # 原模板备注由业务人员确认，程序不得擅自改写。
}

# [BEGINNER-GUIDE] 函数 Assert-AccumulationSection
# 用途：检查当前数据或对象是否满足继续执行的条件。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Assert-AccumulationSection {
    param(
        [object]$Sheet,
        [object]$Section,
        [int]$StartRow,
        [string]$Label
    )
    $cities = @(Get-SortedCities $Section)
    $provinceName = [string]$env:PROVINCE_NAME
    $province = @($Section.rows | Where-Object { [string]$_.city -eq $provinceName })[0]
    $expected = @($cities) + @($province)
    $firstDataRow = $StartRow + 3
    for ($index = 0; $index -lt $expected.Count; $index += 1) {
        $excelRow = $firstDataRow + $index
        $item = $expected[$index]
        $actualCity = [string]$Sheet.Cells.Item($excelRow, 4).Value2
        $actualPm25 = [double]$Sheet.Cells.Item($excelRow, 5).Value2
        $actualGood = [double]$Sheet.Cells.Item($excelRow, 10).Value2
        if (
            $actualCity -ne [string]$item.city -or
            [math]::Abs($actualPm25 - [double]$item.pm25_current) -gt 0.000001 -or
            [math]::Abs($actualGood - [double]$item.good_current) -gt 0.000001
        ) {
            throw (
                "$Label validation failed at row $excelRow. Expected " +
                "$($item.city)/$($item.pm25_current)/$($item.good_current); actual " +
                "$actualCity/$actualPm25/$actualGood."
            )
        }
    }
}

# [BEGINNER-GUIDE] 函数 Write-HourlyResult
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
# ── 小时图、污染物排版和排名校验 ──
function Write-HourlyResult {
    param(
        [object]$Sheet,
        [object]$Hourly
    )
    if (@($Hourly.hours).Count -ne 31) {
        throw "Hourly result requires exactly 31 hours."
    }
    Set-CellValue $Sheet 3 4 ([datetime]::ParseExact([string]$Hourly.start_date, "yyyy-MM-dd", $null).ToOADate())
    Set-CellValue $Sheet 3 28 ([datetime]::ParseExact([string]$Hourly.end_date, "yyyy-MM-dd", $null).ToOADate())
    for ($index = 0; $index -lt 31; $index += 1) {
        Set-CellValue $Sheet 4 (4 + $index) ([string]$Hourly.hours[$index].label)
    }

    $pollutantNames = @("PM2.5", "PM10", "SO2", "NO2", "CO", "O3")
    $firstRows = @(5, 10, 15, 20, 25, 30)
    for ($pollutantIndex = 0; $pollutantIndex -lt $pollutantNames.Count; $pollutantIndex += 1) {
        $name = $pollutantNames[$pollutantIndex]
        $records = @($Hourly.pollutants.$name)
        if ($records.Count -ne 4) {
            throw "$name must contain four station rows."
        }
        for ($stationIndex = 0; $stationIndex -lt 4; $stationIndex += 1) {
            $excelRow = $firstRows[$pollutantIndex] + $stationIndex
            Set-CellValue $Sheet $excelRow 3 ([string]$records[$stationIndex].station)
            for ($hourIndex = 0; $hourIndex -lt 31; $hourIndex += 1) {
                $value = $records[$stationIndex].values[$hourIndex]
                if ($null -eq $value) {
                    Set-CellValue $Sheet $excelRow (4 + $hourIndex) $null
                }
                else {
                    Set-CellValue $Sheet $excelRow (4 + $hourIndex) ([double]$value)
                }
            }
        }
    }
}

# [BEGINNER-GUIDE] 函数 Get-ClassificationIndex
# 用途：读取或查找后续步骤需要的数据/对象。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Get-ClassificationIndex {
    param(
        [string]$Pollutant,
        [double]$Value
    )
    $thresholds = if ($Pollutant -eq "PM2.5") {
        @(35, 60, 115, 150, 250)
    }
    else {
        @(100, 160, 215, 265, 800)
    }
    for ($index = 0; $index -lt $thresholds.Count; $index += 1) {
        if ($Value -le $thresholds[$index]) {
            return $index
        }
    }
    return 5
}

# [BEGINNER-GUIDE] 函数 Set-CellPollutantSubscript
# 用途：更新工作簿、图表、对象或运行状态。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Set-CellPollutantSubscript {
    param(
        [object]$Cell,
        [string]$Text,
        [string]$Pollutant
    )
    $Cell.Value2 = $Text
    $Cell.Font.Subscript = $false
    $position = $Text.IndexOf($Pollutant, [StringComparison]::Ordinal)
    if ($position -lt 0) {
        return
    }
    $subscript = $null
    try {
        if ($Pollutant -eq "PM2.5") {
            $subscript = $Cell.Characters($position + 3, 3)
        }
        else {
            $subscript = $Cell.Characters($position + 2, 1)
        }
        $subscript.Font.Subscript = $true
    }
    finally {
        Release-ComObject $subscript
    }
}

# [BEGINNER-GUIDE] 函数 Set-AxisPollutantSubscript
# 用途：更新工作簿、图表、对象或运行状态。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Set-AxisPollutantSubscript {
    param(
        [object]$Chart,
        [string]$Pollutant
    )
    $valueAxis = $null
    $subscript = $null
    try {
        $valueAxis = $Chart.Axes(2)
        if (-not [bool]$valueAxis.HasTitle) {
            return
        }
        $axisText = [string]$valueAxis.AxisTitle.Text
        $position = $axisText.IndexOf($Pollutant, [StringComparison]::Ordinal)
        if ($position -lt 0) {
            return
        }
        if ($Pollutant -eq "PM2.5") {
            $subscript = $valueAxis.AxisTitle.Characters($position + 3, 3)
        }
        else {
            $subscript = $valueAxis.AxisTitle.Characters($position + 2, 1)
        }
        $subscript.Font.Subscript = $true
    }
    finally {
        Release-ComObject $subscript
        Release-ComObject $valueAxis
    }
}

# [BEGINNER-GUIDE] 函数 Write-RankingResult
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Write-RankingResult {
    param(
        [object]$Sheet,
        [object]$Payload,
        [string]$Pollutant,
        [int]$FirstRow,
        [int]$DateRow,
        [int]$HelperRow
    )
    $key = if ($Pollutant -eq "PM2.5") { "pm25" } else { "o3" }
    $targetCity = [string]$env:TARGET_CITY
    $rows = @(
        $Payload.daily.rows |
            Sort-Object `
                @{ Expression = { [double]$_.$key }; Ascending = $true },
                @{ Expression = { if ([string]$_.city -eq $targetCity) { 0 } else { 1 } }; Ascending = $true }
    )
    if ($rows.Count -ne 11) {
        throw "$Pollutant ranking requires 11 city rows."
    }

    # SORTBY in newer templates spills across E:G. Clear the complete array
    # before rebuilding the published ranking table cell by cell.
    $rankingArrayAnchor = $Sheet.Cells.Item($FirstRow, 5)
    $rankingArrayRange = $null
    try {
        if ([bool]$rankingArrayAnchor.HasArray) {
            $rankingArrayRange = $rankingArrayAnchor.CurrentArray
            $rankingArrayRange.ClearContents()
        }
    }
    finally {
        Release-ComObject $rankingArrayRange
        Release-ComObject $rankingArrayAnchor
    }

    $values = @($rows | ForEach-Object { [double]$_.$key })
    for ($index = 0; $index -lt $rows.Count; $index += 1) {
        $row = $rows[$index]
        $value = [double]$row.$key
        $rank = 1 + @($values | Where-Object { $_ -lt $value }).Count
        $excelRow = $FirstRow + $index
        Set-CellValue $Sheet $excelRow 1 $rank
        Set-CellValue $Sheet $excelRow 2 ([string]$row.city)
        Set-CellValue $Sheet $excelRow 3 $value
        Set-CellValue $Sheet $excelRow 5 $rank
        # 类别源保留普通城市名；竖排由图表横轴统一控制。不能预先逐字
        # 插入换行，否则 Excel 会把标签当成多行文本并扩大标签区。
        Set-CellValue $Sheet $excelRow 6 ([string]$row.city)
        Set-CellValue $Sheet $excelRow 7 $value
        $classIndex = Get-ClassificationIndex $Pollutant $value
        for ($class = 0; $class -lt 6; $class += 1) {
            Set-CellValue $Sheet $excelRow (8 + $class) $(if ($class -eq $classIndex) { $value } else { 0.0 })
        }
        Set-CellValue $Sheet $HelperRow (17 + $index) $rank
        Set-CellValue $Sheet ($HelperRow + 1) (17 + $index) $value
    }
    # 底部“排名 / 污染物浓度”两行必须共用完全相同的单元格对齐方式。
    # 旧模板的个别单元格保留了不同的水平对齐格式，导出后会出现 PM2.5
    # 数值与其上方排名、柱形中心不在同一竖线上的现象。
    $helperTable = $Sheet.Range(
        $Sheet.Cells.Item($HelperRow, 16),
        $Sheet.Cells.Item($HelperRow + 1, 27)
    )
    try {
        $helperTable.HorizontalAlignment = -4108  # xlCenter
        $helperTable.VerticalAlignment = -4108    # xlVAlignCenter
        $helperTable.WrapText = $false
    }
    finally {
        Release-ComObject $helperTable
    }
    $dateText = Format-ChineseDate ([string]$Payload.daily.date)
    Set-CellValue $Sheet $DateRow 2 $dateText
    $titleSuffix = if ($Pollutant -eq "PM2.5") {
        [string]$env:PM25_TITLE_SUFFIX
    }
    else {
        [string]$env:O3_TITLE_SUFFIX
    }
    Set-CellValue $Sheet $DateRow 3 $titleSuffix
    if ($Pollutant -eq "O3") {
        # O3模板的可见标题确实位于合并单元格O4:AB4。
        $displayTitle = $Sheet.Cells.Item(4, 15)
        try {
            Set-CellPollutantSubscript $displayTitle "$dateText$titleSuffix" $Pollutant
        }
        finally {
            Release-ComObject $displayTitle
        }
    }
    else {
        # PM2.5模板的可见标题是O2:AB2中的公式，O4原本为空。
        # 旧代码把同一标题再次写入O4；图表从O列内部偏移开始，导致
        # O4左侧未被图表覆盖的“2026”被O1:AD27区域截图带入。
        $duplicatePm25Title = $Sheet.Cells.Item(4, 15)
        try {
            $duplicatePm25Title.ClearContents()
        }
        finally {
            Release-ComObject $duplicatePm25Title
        }
    }
    $pollutantLabel = $Sheet.Cells.Item($HelperRow + 1, 16)
    try {
        Set-CellPollutantSubscript $pollutantLabel $Pollutant $Pollutant
    }
    finally {
        Release-ComObject $pollutantLabel
    }

    $chartObjects = $Sheet.ChartObjects()
    try {
        if ($chartObjects.Count -lt 1) {
            throw "$Pollutant ranking sheet has no native Excel chart."
        }
        $chartObject = $chartObjects.Item(1)
        try {
            $chart = $chartObject.Chart
            try {
                $seriesCollection = $chart.SeriesCollection()
                try {
                    $lastRow = $FirstRow + 10
                    for ($seriesIndex = 1; $seriesIndex -le 6; $seriesIndex += 1) {
                        $series = $seriesCollection.Item($seriesIndex)
                        try {
                            $columnNumber = 7 + $seriesIndex
                            $columnLetter = [char](64 + $columnNumber)
                            $headerRow = $FirstRow - 1
                            $sheetName = ([string]$Sheet.Name).Replace("'", "''")
                            $nameReference = "'$sheetName'!" + '$' + $columnLetter + '$' + $headerRow
                            $categoryReference = "'$sheetName'!" + '$F$' + $FirstRow + ':$F$' + $lastRow
                            $valueReference = (
                                "'$sheetName'!" + '$' + $columnLetter + '$' + $FirstRow +
                                ':$' + $columnLetter + '$' + $lastRow
                            )
                            $series.Formula = (
                                "=SERIES($nameReference,$categoryReference,$valueReference,$seriesIndex)"
                            )
                        }
                        finally {
                            Release-ComObject $series
                        }
                    }
                }
                finally {
                    Release-ComObject $seriesCollection
                }
                try {
                    $categoryAxis = $chart.Axes(1)
                    # 使用 Excel 原生竖排文字；比“人工换行 + 横向文字”更紧凑，
                    # 四字城市名也不会被截断成省略号。
                    $categoryAxis.TickLabels.Orientation = $xlVertical
                    # 保持原模板14号基准字，并保留模板的 AutoScaleFont=True。
                    # Excel 会在四字标签空间不足时自动压紧实际显示；不能在
                    # 当前导出会话中强制关闭自动缩放，否则会折成两列。
                    $categoryAxis.TickLabels.Font.Size = 14
                    $categoryAxis.TickLabelSpacing = 1
                    $categoryAxis.TickMarkSpacing = 1
                    Release-ComObject $categoryAxis
                }
                catch {
                }
                $chart.Refresh()
                # 排名标题位于图表外的工作表合并单元格；图表内部标题必须关闭，
                # 避免导出时重复。PM2.5使用O2:AB2，O3使用O4:AB4。
                $chart.HasTitle = $false
                Set-AxisPollutantSubscript $chart $Pollutant
                $plotArea = $null
                try {
                    # 14号竖排的四字城市名需要比三字标签多一行高度。
                    # 实测缩短绘图区12点即可保持单列；6点仍会折列，18点则留白过多。
                    $plotArea = $chart.PlotArea
                    $plotArea.InsideHeight = [Math]::Max(
                        1.0,
                        ([double]$plotArea.InsideHeight - 12.0)
                    )
                }
                finally {
                    Release-ComObject $plotArea
                }
            }
            finally {
                Release-ComObject $chart
            }
        }
        finally {
            Release-ComObject $chartObject
        }
    }
    finally {
        Release-ComObject $chartObjects
    }
}

# [BEGINNER-GUIDE] 函数 Assert-RankingResult
# 用途：检查当前数据或对象是否满足继续执行的条件。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Assert-RankingResult {
    param(
        [object]$Sheet,
        [object]$Payload,
        [string]$Pollutant,
        [int]$FirstRow
    )
    $key = if ($Pollutant -eq "PM2.5") { "pm25" } else { "o3" }
    $targetCity = [string]$env:TARGET_CITY
    $rows = @(
        $Payload.daily.rows |
            Sort-Object `
                @{ Expression = { [double]$_.$key }; Ascending = $true },
                @{ Expression = { if ([string]$_.city -eq $targetCity) { 0 } else { 1 } }; Ascending = $true }
    )
    $values = @($rows | ForEach-Object { [double]$_.$key })
    for ($index = 0; $index -lt $rows.Count; $index += 1) {
        $excelRow = $FirstRow + $index
        $expectedCity = [string]$rows[$index].city
        $expectedValue = [double]$rows[$index].$key
        $expectedRank = 1 + @($values | Where-Object { $_ -lt $expectedValue }).Count
        $actualRank = [double]$Sheet.Cells.Item($excelRow, 5).Value2
        $actualCity = [string]$Sheet.Cells.Item($excelRow, 6).Value2
        $actualCityCompact = $actualCity.Replace("`r", "").Replace("`n", "")
        $actualValue = [double]$Sheet.Cells.Item($excelRow, 7).Value2
        $classTotal = 0.0
        for ($column = 8; $column -le 13; $column += 1) {
            $classTotal += [double]$Sheet.Cells.Item($excelRow, $column).Value2
        }
        if (
            $actualCityCompact -ne $expectedCity -or
            [math]::Abs($actualValue - $expectedValue) -gt 0.000001 -or
            [math]::Abs($actualRank - $expectedRank) -gt 0.000001 -or
            [math]::Abs($classTotal - $expectedValue) -gt 0.000001
        ) {
            throw (
                "$Pollutant ranking validation failed at row $excelRow. " +
                "Expected $expectedCity/$expectedValue/rank $expectedRank; " +
                "actual $actualCity/$actualValue/rank $actualRank/class total $classTotal."
            )
        }
    }
    Write-Output "$Pollutant ranking publish area validated against the final payload."
}

# [BEGINNER-GUIDE] 函数 Wait-ForCalculation
# 用途：封装当前脚本中的一组相关 PowerShell 操作。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
# ── 等待计算并导出 ──
function Wait-ForCalculation {
    param([object]$Excel)
    $deadline = [datetime]::UtcNow.AddMinutes(3)
    while ($Excel.CalculationState -ne $xlCalculationDone -and [datetime]::UtcNow -lt $deadline) {
        Start-Sleep -Milliseconds 250
    }
    if ($Excel.CalculationState -ne $xlCalculationDone) {
        throw "Excel calculation did not finish within three minutes."
    }
}

# [BEGINNER-GUIDE] 函数 Export-RangePicture
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Export-RangePicture {
    param(
        [object]$Excel,
        [object]$Sheet,
        [string]$Address,
        [string]$OutputPath,
        [double]$RenderScale = 2.0,
        [bool]$UseBitmap = $false
    )
    $Sheet.Activate() | Out-Null
    try {
        $Excel.ActiveWindow.DisplayGridlines = $false
    }
    catch {
    }
    $range = $Sheet.Range($Address)
    try {
        $range.Select() | Out-Null
        $lastError = $null
        for ($attempt = 1; $attempt -le 3; $attempt += 1) {
            $temporaryChart = $null
            try {
                if (Test-Path -LiteralPath $OutputPath) {
                    Remove-Item -LiteralPath $OutputPath -Force
                }
                $copyFormat = if ($UseBitmap) { $xlBitmap } else { $xlPicture }
                $range.CopyPicture($xlScreen, $copyFormat) | Out-Null
                Start-Sleep -Milliseconds (500 * $attempt)
                $scaledWidth = [double]$range.Width * $RenderScale
                $scaledHeight = [double]$range.Height * $RenderScale
                $temporaryChart = $Sheet.ChartObjects().Add(
                    [double]$range.Left,
                    [double]$range.Top,
                    $scaledWidth,
                    $scaledHeight
                )
                $temporaryChart.Activate() | Out-Null
                $temporaryChart.Chart.Paste() | Out-Null
                $pastedShape = $null
                try {
                    $pastedShape = $temporaryChart.Chart.Shapes.Item(
                        $temporaryChart.Chart.Shapes.Count
                    )
                    $pastedShape.Left = 0
                    $pastedShape.Top = 0
                    $pastedShape.Width = $scaledWidth
                    $pastedShape.Height = $scaledHeight
                }
                finally {
                    Release-ComObject $pastedShape
                }
                Start-Sleep -Milliseconds (700 * $attempt)
                $exported = $temporaryChart.Chart.Export($OutputPath, "PNG")
                Start-Sleep -Milliseconds 300
                # Excel can occasionally return False even though it has already written a
                # complete PNG. Validate
                # the actual file instead of trusting the COM return value.
                if (
                    (Test-Path -LiteralPath $OutputPath) -and
                    (Get-Item -LiteralPath $OutputPath).Length -gt 5000
                ) {
                    Write-Output "Range picture exported: $Address"
                    return
                }
                throw "Excel produced an empty or incomplete PNG for range $Address."
            }
            catch {
                $lastError = $_
                Start-Sleep -Milliseconds (800 * $attempt)
            }
            finally {
                if ($null -ne $temporaryChart) {
                    try {
                        $temporaryChart.Delete() | Out-Null
                    }
                    catch {
                    }
                }
                Release-ComObject $temporaryChart
            }
        }
        throw $lastError
    }
    finally {
        Release-ComObject $range
    }
}

# [BEGINNER-GUIDE] 函数 Set-SpreadsheetApplicationOptions
# 用途：更新工作簿、图表、对象或运行状态。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Set-SpreadsheetApplicationOptions {
    param([object]$Application)
    $Application.Visible = $false
    $Application.DisplayAlerts = $false
    try { $Application.AskToUpdateLinks = $false } catch {}
    try { $Application.EnableEvents = $false } catch {}
    try { $Application.ScreenUpdating = $false } catch {}
    try { $Application.AutomationSecurity = 3 } catch {}
}

# [BEGINNER-GUIDE] 函数 Export-VisibleRangeScreenshot
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Export-VisibleRangeScreenshot {
    param(
        [object]$Excel,
        [object]$Sheet,
        [string]$Address,
        [string]$OutputPath
    )
    $range = $null
    $visibleRange = $null
    $bitmap = $null
    $graphics = $null
    try {
        $Sheet.Activate() | Out-Null
        $window = $Excel.ActiveWindow
        $window.DisplayGridlines = $false
        $window.DisplayHeadings = $false
        $range = $Sheet.Range($Address)
        # 取消图表对象的选中状态，防止截图中出现调整大小的圆点。
        $Sheet.Range("A1").Select() | Out-Null
        $window.ScrollRow = [int]$range.Row
        $window.ScrollColumn = [int]$range.Column
        [ExcelScreenCaptureNative]::ShowWindow([IntPtr]$Excel.Hwnd, 3) | Out-Null
        [ExcelScreenCaptureNative]::SetForegroundWindow([IntPtr]$Excel.Hwnd) | Out-Null
        Start-Sleep -Milliseconds 900

        $visibleRange = $window.VisibleRange
        # PointsToScreenPixelsX/Y 接收的是工作表坐标。不能先减去
        # VisibleRange 的起点；工作表滚动到 O 列后，那会把坐标错误地
        # 映射到屏幕左侧，截入黑区和行号。
        $x1 = [int]$window.PointsToScreenPixelsX([double]$range.Left)
        $y1 = [int]$window.PointsToScreenPixelsY([double]$range.Top)
        $x2 = [int]$window.PointsToScreenPixelsX(
            [double]$range.Left + [double]$range.Width
        )
        $y2 = [int]$window.PointsToScreenPixelsY(
            [double]$range.Top + [double]$range.Height
        )
        $width = $x2 - $x1
        $height = $y2 - $y1
        if ($width -le 10 -or $height -le 10) {
            throw "Excel visible-range coordinates are invalid for $Address."
        }

        if (Test-Path -LiteralPath $OutputPath) {
            Remove-Item -LiteralPath $OutputPath -Force
        }
        $bitmap = New-Object System.Drawing.Bitmap($width, $height)
        $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
        $graphics.CopyFromScreen(
            $x1,
            $y1,
            0,
            0,
            [System.Drawing.Size]::new($width, $height)
        )
        $bitmap.Save($OutputPath, [System.Drawing.Imaging.ImageFormat]::Png)
        Write-Output "Visible Excel range captured: $Address"
    }
    finally {
        if ($null -ne $graphics) {
            $graphics.Dispose()
        }
        if ($null -ne $bitmap) {
            $bitmap.Dispose()
        }
        Release-ComObject $visibleRange
        Release-ComObject $range
    }
}

$excel = $null
$workbook = $null
$accumulationSheet = $null
$hourlyResultSheet = $null
$pm25Sheet = $null
$o3Sheet = $null
try {
    $payload = Get-Content -LiteralPath $PayloadPath -Raw -Encoding UTF8 | ConvertFrom-Json
    $excel = New-Object -ComObject Excel.Application
    Set-SpreadsheetApplicationOptions $excel
    try {
        $workbook = $excel.Workbooks.Open($WorkbookPath, 0, $false)
        Write-Output "Workbook opened with Microsoft Excel."
    }
    catch {
        try {
            $workbook = $excel.Workbooks.Open($WorkbookPath)
            Write-Output "Workbook opened with Microsoft Excel compatibility arguments."
        }
        catch {
            throw "Microsoft Excel could not open the template: $($_.Exception.Message)"
        }
    }
    Import-CityDailyData $excel $workbook $payload
    Import-HourlyData $excel $workbook $payload
    Import-DustTransferData $excel $workbook $payload

    try {
        $workbook.RefreshAll()
    }
    catch {
    }
    $excel.CalculateFullRebuild()
    Wait-ForCalculation $excel

    $accumulationSheet = $workbook.Worksheets.Item([string]$env:SHEET_ACCUMULATION)
    Write-SortedCalculatedSection `
        $accumulationSheet $payload.year "U6:AF16" "U17:AF17" 6 40 37 $false
    Write-SortedCalculatedSection `
        $accumulationSheet $payload.month "U72:AF82" "U83:AF83" 88 104 101 $true

    # 模板公式仍负责中间计算；最终发布区使用同一份Python核算台账刷新，
    # 避免跨月时模板固定引用仍停留在上月。刷新后立即逐项校验。
    Write-Output "Writing year accumulation publish area."
    Write-AccumulationSection $accumulationSheet $payload.year 37 $false
    Write-Output "Year accumulation publish area completed."
    Write-Output "Writing month accumulation publish area."
    Write-AccumulationSection $accumulationSheet $payload.month 101 $true
    Write-Output "Month accumulation publish area completed."

    $hourlyResultSheet = $workbook.Worksheets.Item([string]$env:SHEET_HOURLY_RESULT)
    Write-Output "Writing hourly heatmap area."
    Write-HourlyResult $hourlyResultSheet $payload.hourly
    Write-Output "Hourly heatmap area completed."

    $pm25Sheet = $workbook.Worksheets.Item([string]$env:SHEET_PM25)
    Write-Output "Writing PM2.5 ranking area."
    Write-RankingResult $pm25Sheet $payload "PM2.5" 3 16 24
    Write-Output "PM2.5 ranking area completed."

    $o3Sheet = $workbook.Worksheets.Item([string]$env:SHEET_O3)
    Write-Output "Writing O3 ranking area."
    # 新模板的显示表位于第24至25行；清除旧脚本写入第28至29行的重复文字。
    $o3LegacyHelperRange = $o3Sheet.Range("Q28:AA29")
    try {
        $o3LegacyHelperRange.ClearContents()
    }
    finally {
        Release-ComObject $o3LegacyHelperRange
    }
    Write-RankingResult $o3Sheet $payload "O3" 5 18 24
    Write-Output "O3 ranking area completed."

    $excel.Calculation = $xlCalculationAutomatic
    $excel.CalculateFullRebuild()
    Wait-ForCalculation $excel
    Assert-AccumulationSection $accumulationSheet $payload.year 37 "Year accumulation"
    Assert-AccumulationSection $accumulationSheet $payload.month 101 "Month accumulation"
    Assert-RankingResult $pm25Sheet $payload "PM2.5" 3
    Assert-RankingResult $o3Sheet $payload "O3" 5
    $workbook.Save()

    $excel.ScreenUpdating = $true
    $excel.Visible = $true
    $excel.CopyObjectsWithCells = $true
    try {
        $excel.WindowState = -4143
        $excel.ActiveWindow.Activate() | Out-Null
        $excel.ActiveWindow.DisplayGridlines = $false
    }
    catch {
    }
    Start-Sleep -Milliseconds 800
    Export-RangePicture $excel $accumulationSheet "D37:O52" ([string]$env:IMG_YEAR)
    Export-RangePicture $excel $accumulationSheet "D101:O116" ([string]$env:IMG_MONTH)
    Export-RangePicture $excel $hourlyResultSheet "B3:AH33" ([string]$env:IMG_HOURLY)
    # 排名图生成规则：
    # 1. 城市名称保持普通文本，由横轴的 xlVertical 负责竖排；
    # 2. 不修改排名源数据行高，不改变原模板图表的长宽比例；
    # 3. 仅将 Excel 导出画布等比例放大 2 倍以提高像素分辨率。
    Write-Output "Exporting PM2.5 ranking image: $($env:IMG_PM25)"
    Export-RangePicture `
        -Excel $excel -Sheet $pm25Sheet -Address "O1:AD27" `
        -OutputPath ([string]$env:IMG_PM25) -RenderScale 2.0 -UseBitmap $false
    Write-Output "Exporting O3 ranking image: $($env:IMG_O3)"
    Export-RangePicture `
        -Excel $excel -Sheet $o3Sheet -Address "O1:AD27" `
        -OutputPath ([string]$env:IMG_O3) -RenderScale 2.0 -UseBitmap $false

    $excel.Visible = $false
    Write-Output "Native Excel update and five-image export completed."
}
finally {
    if ($null -ne $workbook) {
        try {
            $workbook.Close($true)
        }
        catch {
        }
    }
    if ($null -ne $excel) {
        try {
            $excel.Quit()
        }
        catch {
        }
    }
    Release-ComObject $o3Sheet
    Release-ComObject $pm25Sheet
    Release-ComObject $hourlyResultSheet
    Release-ComObject $accumulationSheet
    Release-ComObject $workbook
    Release-ComObject $excel
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
