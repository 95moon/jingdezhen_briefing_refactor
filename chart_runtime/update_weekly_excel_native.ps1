param(
    [Parameter(Mandatory = $true)]
    [string]$PayloadPath
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$OutputEncoding = [System.Text.UTF8Encoding]::new($false)
. (Join-Path $PSScriptRoot "native_chart_export.ps1")

# [BEGINNER-GUIDE] 函数 Release-ComObject
# 用途：封装当前脚本中的一组相关 PowerShell 操作。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
# ── 工作簿基础操作和图表诊断 ──
function Release-ComObject {
    param([object]$Object)
    if ($null -ne $Object -and [Runtime.InteropServices.Marshal]::IsComObject($Object)) {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Object)
    }
}

# [BEGINNER-GUIDE] 函数 Write-Trace
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Write-Trace {
    param([string]$Message)
    if (-not [string]::IsNullOrWhiteSpace($script:TracePath)) {
        Add-Content -LiteralPath $script:TracePath `
            -Value ("{0:yyyy-MM-dd HH:mm:ss.fff}`t{1}" -f (Get-Date), $Message) `
            -Encoding UTF8
    }
}

# [BEGINNER-GUIDE] 函数 Convert-ToExcelValue
# 用途：封装当前脚本中的一组相关 PowerShell 操作。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Convert-ToExcelValue {
    param(
        [string]$Header,
        [object]$Value
    )
    if ($null -eq $Value) {
        return $null
    }
    $text = [string]$Value
    if ([string]::IsNullOrWhiteSpace($text)) {
        return $null
    }
    if ($Header -eq "时间") {
        $parsedDate = [datetime]::MinValue
        if ([datetime]::TryParse($text, [ref]$parsedDate)) {
            return $parsedDate.ToOADate()
        }
        return $text
    }
    if ($Header -in @("城市", "区县", "站点", "唯一编码")) {
        return $text
    }
    $number = 0.0
    if ([double]::TryParse(
        $text,
        [Globalization.NumberStyles]::Float,
        [Globalization.CultureInfo]::InvariantCulture,
        [ref]$number
    )) {
        return $number
    }
    return $text
}

# [BEGINNER-GUIDE] 函数 Set-TableBorders
# 用途：更新工作簿、图表、对象或运行状态。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Set-TableBorders {
    param([object]$Range)
    foreach ($edge in 7, 8, 9, 10, 11, 12) {
        $border = $Range.Borders.Item($edge)
        $border.LineStyle = 1
        $border.Weight = 2
        $border.Color = 0
        Release-ComObject $border
    }
}

# [BEGINNER-GUIDE] 函数 Export-RangePng
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Export-RangePng {
    param(
        [object]$Worksheet,
        [string]$Address,
        [string]$OutputPath,
        [double]$Scale = 3.0
    )
    $sourceRange = $Worksheet.Range($Address)
    $application = $Worksheet.Application
    $wasVisible = [bool]$application.Visible
    $application.ScreenUpdating = $true
    $Worksheet.Activate()
    # xlPicture(-4147)比位图格式在隐藏/最小化Excel实例中更稳定。
    try {
        $sourceRange.CopyPicture(1, -4147)
    }
    catch {
        # 某些含外部链接的大模板在隐藏窗口中不能复制选区；仅在该回退
        # 分支短暂显示Excel，不改变缩放、行高、列宽或图表内部格式。
        $application.Visible = $true
        Start-Sleep -Milliseconds 500
        $Worksheet.Activate()
        $sourceRange.Select()
        $sourceRange.CopyPicture(1, -4147)
    }
    Start-Sleep -Milliseconds 800
    $chartObject = $Worksheet.ChartObjects().Add(
        $sourceRange.Left,
        $sourceRange.Top,
        [math]::Max(420, $sourceRange.Width * $Scale),
        [math]::Max(220, $sourceRange.Height * $Scale)
    )
    $chart = $chartObject.Chart
    $chartObject.Activate()
    $chart.Paste() | Out-Null
    Start-Sleep -Milliseconds 600
    if ($chart.Shapes.Count -gt 0) {
        $picture = $chart.Shapes.Item(1)
        $picture.LockAspectRatio = 0
        $picture.Left = 0
        $picture.Top = 0
        $picture.Width = $chartObject.Width
        $picture.Height = $chartObject.Height
        Release-ComObject $picture
    }
    [void]$chart.Export($OutputPath, "PNG")
    $chartObject.Delete()
    $application.Visible = $wasVisible
    Release-ComObject $chart
    Release-ComObject $chartObject
    Release-ComObject $sourceRange
}

# [BEGINNER-GUIDE] 函数 Get-PropertyValue
# 用途：读取或查找后续步骤需要的数据/对象。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Get-PropertyValue {
    param([object]$Object, [string]$Name)
    if ($null -eq $Object) { return $null }
    $property = $Object.PSObject.Properties[$Name]
    if ($null -eq $property) { return $null }
    return $property.Value
}

# [BEGINNER-GUIDE] 函数 Format-ChartColor
# 用途：封装当前脚本中的一组相关 PowerShell 操作。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Format-ChartColor {
    param([object]$Value)
    if ($null -eq $Value) { return "null" }
    $number = [int64]$Value
    return ("{0} (0x{1:X6})" -f $number, ($number -band 0xFFFFFF))
}

# [BEGINNER-GUIDE] 函数 Read-ChartColor
# 用途：读取或查找后续步骤需要的数据/对象。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Read-ChartColor {
    param([scriptblock]$Reader)
    try { return & $Reader } catch { return $null }
}

# [BEGINNER-GUIDE] 函数 Write-DistanceChartDiagnostics
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Write-DistanceChartDiagnostics {
    param(
        [object]$Workbook,
        [string]$Stage,
        [string]$LogPath
    )
    $sheet = $null
    $objects = $null
    $chartObject = $null
    $chart = $null
    $seriesCollection = $null
    $series = $null
    $points = $null
    try {
        $sheet = $Workbook.Worksheets.Item("国控站点距平结果")
        $objects = $sheet.ChartObjects()
        $chartObject = $objects.Item(1)
        $chart = $chartObject.Chart
        $seriesCollection = $chart.SeriesCollection()
        $series = $seriesCollection.Item(1)
        $values = @($series.Values)
        $lines = [System.Collections.Generic.List[string]]::new()
        $lines.Add("STAGE=$Stage") | Out-Null
        $lines.Add("Workbook.FullName=$($Workbook.FullName)") | Out-Null
        $lines.Add("Worksheet.Name=$($sheet.Name)") | Out-Null
        $lines.Add(
            "ChartObject.Name=$($chartObject.Name) Left=$($chartObject.Left) " +
            "Top=$($chartObject.Top) Width=$($chartObject.Width) Height=$($chartObject.Height)"
        ) | Out-Null
        $lines.Add(
            "Series.Fill=$(Format-ChartColor (Read-ChartColor { $series.Format.Fill.ForeColor.RGB })) " +
            "Series.Line=$(Format-ChartColor (Read-ChartColor { $series.Format.Line.ForeColor.RGB })) " +
            "InvertIfNegative=$($series.InvertIfNegative) " +
            "InvertColor=$(Format-ChartColor (Read-ChartColor { $series.InvertColor }))"
        ) | Out-Null
        $points = $series.Points()
        for ($index = 1; $index -le $points.Count; $index++) {
            $point = $points.Item($index)
            try {
                $lines.Add(
                    "Point=$index Value=$($values[$index - 1]) " +
                    "Fill=$(Format-ChartColor (Read-ChartColor { $point.Format.Fill.ForeColor.RGB })) " +
                    "Line=$(Format-ChartColor (Read-ChartColor { $point.Format.Line.ForeColor.RGB })) " +
                    "InvertIfNegative=$($series.InvertIfNegative)"
                ) | Out-Null
            }
            finally { Release-ComObject $point }
        }
        $lines.Add("") | Out-Null
        $lines | Add-Content -LiteralPath $LogPath -Encoding UTF8
    }
    finally {
        Release-ComObject $points
        Release-ComObject $series
        Release-ComObject $seriesCollection
        Release-ComObject $chart
        Release-ComObject $chartObject
        Release-ComObject $objects
        Release-ComObject $sheet
    }
}

# [BEGINNER-GUIDE] 函数 Write-CityWeeklyCharts
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
# ── 城市、站点、区县及图片导出 ──
function Write-CityWeeklyCharts {
    param([object]$Workbook, [object]$Payload)
    $sheet = $Workbook.Worksheets.Item("各地市周排名结果")
    try {
        $cityColumns = @{
            "抚州市" = 3; "赣州市" = 4; "吉安市" = 5; "景德镇市" = 6
            "九江市" = 7; "南昌市" = 8; "萍乡市" = 9; "上饶市" = 10
            "新余市" = 11; "宜春市" = 12; "鹰潭市" = 13
        }
        $days = @($Payload.city_days)
        for ($index = 0; $index -lt $days.Count; $index++) {
            $row = 7 + $index
            $item = $days[$index]
            $sheet.Cells.Item($row, 2).Value2 = [int]$item.weekday
            $all = [System.Collections.Generic.List[double]]::new()
            foreach ($city in $cityColumns.Keys) {
                $value = [double](Get-PropertyValue $item.values $city)
                $sheet.Cells.Item($row, $cityColumns[$city]).Value2 = $value
                $all.Add($value) | Out-Null
            }
            $sheet.Cells.Item($row, 14).Value2 = ($all | Measure-Object -Average).Average
            $sheet.Cells.Item($row, 15).Value2 = [int]$item.target_rank
        }
        foreach ($city in $cityColumns.Keys) {
            $values = for ($row = 7; $row -le 13; $row++) {
                [double]$sheet.Cells.Item($row, $cityColumns[$city]).Value2
            }
            $sheet.Cells.Item(14, $cityColumns[$city]).Value2 =
                ($values | Measure-Object -Average).Average
        }
        $provinceValues = for ($row = 7; $row -le 13; $row++) {
            [double]$sheet.Cells.Item($row, 14).Value2
        }
        $sheet.Cells.Item(14, 14).Value2 =
            ($provinceValues | Measure-Object -Average).Average

        # The formal horizontal bar chart renders the first source row at the
        # bottom. Its source rows must therefore be high-to-low so the visible
        # chart reads low-to-high from top to bottom. Point formatting belongs
        # to an index, so capture the template formats by city before replacing
        # the source rows and move those formats with their cities afterwards.
        $comparisonChartObjects = $null
        $comparisonChartObject = $null
        $comparisonChart = $null
        $comparisonSeriesCollection = $null
        $comparisonSeries = $null
        $comparisonPoints = $null
        $pointStylesByCity = @{}
        try {
            $comparisonChartObjects = $sheet.ChartObjects()
            $comparisonChartObject = $comparisonChartObjects.Item(2)
            $comparisonChart = $comparisonChartObject.Chart
            $comparisonSeriesCollection = $comparisonChart.SeriesCollection()
            $comparisonSeries = $comparisonSeriesCollection.Item(1)
            $templateCities = @($comparisonSeries.XValues)
            $comparisonPoints = $comparisonSeries.Points()
            for ($pointIndex = 1; $pointIndex -le $comparisonPoints.Count; $pointIndex++) {
                $point = $comparisonPoints.Item($pointIndex)
                try {
                    $pointStylesByCity[[string]$templateCities[$pointIndex - 1]] =
                        [pscustomobject]@{
                            FillColor = [int]$point.Format.Fill.ForeColor.RGB
                            FillTransparency = [double]$point.Format.Fill.Transparency
                            LineColor = [int]$point.Format.Line.ForeColor.RGB
                            LineTransparency = [double]$point.Format.Line.Transparency
                        }
                }
                finally { Release-ComObject $point }
            }
        }
        finally {
            Release-ComObject $comparisonPoints
            Release-ComObject $comparisonSeries
            Release-ComObject $comparisonSeriesCollection
            Release-ComObject $comparisonChart
            Release-ComObject $comparisonChartObject
            Release-ComObject $comparisonChartObjects
        }

        $means = @($Payload.city_means)
        $sheet.Range("T6:U17").ClearContents()
        for ($index = 0; $index -lt $means.Count; $index++) {
            $row = 6 + $index
            $sheet.Cells.Item($row, 20).Value2 = [string]$means[$index].city
            $sheet.Cells.Item($row, 21).Value2 = [double]$means[$index].mean
        }
        $sheet.Range("U6:U17").NumberFormat = "0.0"
        # Chart #1 links both data-label number formats to its source cells.
        # Keep the formal template's source formats (General) so concentration
        # and rank labels remain integers instead of being forced to one decimal.
        $sheet.Calculate()

        $comparisonChartObjects = $null
        $comparisonChartObject = $null
        $comparisonChart = $null
        $comparisonSeriesCollection = $null
        $comparisonSeries = $null
        $comparisonPoints = $null
        try {
            $comparisonChartObjects = $sheet.ChartObjects()
            $comparisonChartObject = $comparisonChartObjects.Item(2)
            $comparisonChart = $comparisonChartObject.Chart
            $comparisonSeriesCollection = $comparisonChart.SeriesCollection()
            $comparisonSeries = $comparisonSeriesCollection.Item(1)
            $comparisonPoints = $comparisonSeries.Points()
            for ($pointIndex = 1; $pointIndex -le $comparisonPoints.Count; $pointIndex++) {
                $city = [string]$means[$pointIndex - 1].city
                if (-not $pointStylesByCity.ContainsKey($city)) {
                    throw "正式模板的PM2.5周均值对比图缺少[$city]点格式。"
                }
                $style = $pointStylesByCity[$city]
                $point = $comparisonPoints.Item($pointIndex)
                try {
                    $point.Format.Fill.Solid()
                    $point.Format.Fill.ForeColor.RGB = [int]$style.FillColor
                    $point.Format.Fill.Transparency = [double]$style.FillTransparency
                    $point.Format.Line.ForeColor.RGB = [int]$style.LineColor
                    $point.Format.Line.Transparency = [double]$style.LineTransparency
                }
                finally { Release-ComObject $point }
            }
            try { [void]$comparisonChart.Refresh() } catch {}
        }
        finally {
            Release-ComObject $comparisonPoints
            Release-ComObject $comparisonSeries
            Release-ComObject $comparisonSeriesCollection
            Release-ComObject $comparisonChart
            Release-ComObject $comparisonChartObject
            Release-ComObject $comparisonChartObjects
        }
    }
    finally { Release-ComObject $sheet }
}

# [BEGINNER-GUIDE] 函数 Write-StationWeeklyCharts
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Write-StationWeeklyCharts {
    param([object]$Workbook, [object]$Payload)
    $sheet = $Workbook.Worksheets.Item("国控站点距平结果")
    try {
        $stationColumns = @{
            "部陶研所" = 3; "老干部活动中心" = 4
            "青少年活动中心" = 5; "兽医站" = 6
        }
        $days = @($Payload.station_days)
        for ($index = 0; $index -lt $days.Count; $index++) {
            $row = 4 + $index
            $item = $days[$index]
            $day = [datetime]::Parse([string]$item.date)
            $sheet.Cells.Item($row, 2).Value2 = $day.ToOADate()
            foreach ($station in $stationColumns.Keys) {
                $cell = $sheet.Cells.Item($row, $stationColumns[$station])
                $rawValue = Get-PropertyValue $item.values $station
                if ($null -eq $rawValue -or [string]::IsNullOrWhiteSpace([string]$rawValue)) {
                    $cell.ClearContents()
                }
                else {
                    $cell.Value2 = [double]$rawValue
                }
            }
            $sheet.Cells.Item($row, 7).Formula =
                ('=IF(COUNT(C{0}:F{0})=0,"",AVERAGE(C{0}:F{0}))' -f $row)
            foreach ($station in $stationColumns.Keys) {
                $column = $stationColumns[$station]
                $sourceAddress = $sheet.Cells.Item($row, $column).Address($false, $false)
                $meanAddress = $sheet.Cells.Item($row, 7).Address($false, $false)
                $sheet.Cells.Item($row, $column + 5).Formula =
                    ('=IF({0}="","",{0}-{1})' -f $sourceAddress, $meanAddress)
            }
        }
        $sheet.Range("B4:B10").NumberFormat = "yyyy年mm月dd日"
        for ($column = 3; $column -le 7; $column++) {
            $firstAddress = $sheet.Cells.Item(4, $column).Address($false, $false)
            $lastAddress = $sheet.Cells.Item(10, $column).Address($false, $false)
            $sheet.Cells.Item(11, $column).Formula =
                ('=IF(COUNT({0}:{1})=0,"",AVERAGE({0}:{1}))' -f $firstAddress, $lastAddress)
        }
        for ($column = 8; $column -le 11; $column++) {
            $stationAddress = $sheet.Cells.Item(11, $column - 5).Address($false, $false)
            $sheet.Cells.Item(11, $column).Formula =
                ('=IF({0}="","",{0}-$G$11)' -f $stationAddress)
        }
        $summaryStations = @("部陶研所", "老干部活动中心", "青少年活动中心", "兽医站")
        for ($index = 0; $index -lt $summaryStations.Count; $index++) {
            $summaryRow = 20 + $index
            $summaryColumn = 8 + $index
            $summaryAddress = $sheet.Cells.Item(11, $summaryColumn).Address($false, $false)
            $sheet.Cells.Item($summaryRow, 3).Formula = "=$summaryAddress"
        }
        # Restore the source template's reporting precision: daily station
        # concentrations and daily anomalies are integers; averages keep 1 decimal.
        $sheet.Range("C4:F10").NumberFormat = "0"
        $sheet.Range("G4:G10").NumberFormat = "0.0"
        $sheet.Range("H4:K10").NumberFormat = "0"
        $sheet.Range("C11:K11").NumberFormat = "0.0"
        $sheet.Range("C20:C23").NumberFormat = "0.0"
        $sheet.Calculate()
    }
    finally { Release-ComObject $sheet }
}

# [BEGINNER-GUIDE] 函数 Write-CountyWeeklyTable
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Write-CountyWeeklyTable {
    param([object]$Workbook, [object]$Payload)
    $sheet = $null
    try {
        $sheet = $Workbook.Worksheets.Item("县区数据结果")
    }
    catch {
        $sheet = $Workbook.Worksheets.Item("县区结果(排名、累积浓度)")
    }
    try {
        $year = ([datetime]::Parse([string]$Payload.cutoff)).Year
        foreach ($address in "B6", "B12") {
            $titleCell = $sheet.Range($address)
            try {
                $titleText = [string]$titleCell.Value2
                if ($titleText -notmatch '^\d{4}年') {
                    throw "正式模板标题[$($sheet.Name)!$address]不再以四位年份开头：$titleText"
                }
                $yearText = $year.ToString("0000")
                if ($titleText.Substring(0, 4) -ne $yearText) {
                    $yearCharacters = $titleCell.Characters(1, 4)
                    try {
                        # Replace only the dynamic year. Assigning Value2 to the
                        # whole cell destroys the template's mixed fonts and
                        # PM2.5 subscript rich text.
                        $yearCharacters.Text = $yearText
                    }
                    finally { Release-ComObject $yearCharacters }
                }
            }
            finally { Release-ComObject $titleCell }
        }
        $rows = @($Payload.county_rows)
        if ($rows.Count -ne 4) { throw "区县周表必须包含4个县（市、区）。" }
        for ($index = 0; $index -lt 4; $index++) {
            $item = $rows[$index]
            $pmRow = 8 + $index
            $goodRow = 14 + $index
            $sheet.Cells.Item($pmRow, 2).Value2 = [string]$item.county
            $sheet.Cells.Item($pmRow, 3).Value2 = [double]$item.pm25
            $sheet.Cells.Item($pmRow, 4).Value2 = [int]$item.pm25_city_rank
            $sheet.Cells.Item($pmRow, 5).Value2 = [int]$item.pm25_province_rank
            $sheet.Cells.Item($pmRow, 6).Value2 = [double]$item.pm25_change
            $sheet.Cells.Item($pmRow, 7).Value2 = [int]$item.pm25_change_province_rank
            $sheet.Cells.Item($goodRow, 2).Value2 = [string]$item.county
            $sheet.Cells.Item($goodRow, 3).Value2 = [double]$item.good_rate
            $sheet.Cells.Item($goodRow, 4).Value2 = [int]$item.good_city_rank
            $sheet.Cells.Item($goodRow, 5).Value2 = [int]$item.good_province_rank
            $sheet.Cells.Item($goodRow, 6).Value2 = [double]$item.good_change
            $sheet.Cells.Item($goodRow, 7).Value2 = [int]$item.good_change_province_rank
        }
        $sheet.Range("C8:C11,F8:F11,C14:C17,F14:F17").NumberFormat = "0.0"
    }
    finally { Release-ComObject $sheet }
}

# [BEGINNER-GUIDE] 函数 Export-AirWeeklyRangePictures
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Export-AirWeeklyRangePictures {
    param([object]$Workbook, [string]$RunDir)
    $stationSheet = $null
    $countySheet = $null
    try {
        $stationSheet = $Workbook.Worksheets.Item("国控站点距平结果")
        $stationSheet.Activate()
        Export-RangePng $stationSheet "B2:K11" (Join-Path $RunDir "5_四国控站PM2.5浓度及距平表.png") 4.0

        try {
            $countySheet = $Workbook.Worksheets.Item("县区数据结果")
        }
        catch {
            $countySheet = $Workbook.Worksheets.Item("县区结果(排名、累积浓度)")
        }
        $countySheet.Activate()
        Export-RangePng $countySheet "B6:G18" (Join-Path $RunDir "2_区县累计浓度及优良率.png") 4.0
    }
    finally {
        Release-ComObject $countySheet
        Release-ComObject $stationSheet
    }
}

# [BEGINNER-GUIDE] 函数 Export-AirWeeklyNativeCharts
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Export-AirWeeklyNativeCharts {
    param([string]$WorkbookPath, [string]$RunDir)
    $jobs = @(
        [pscustomobject]@{
            WorksheetName = "各地市周排名结果"
            ChartIndex = 1
            OutputPath = Join-Path $RunDir "3_上周PM2.5浓度及省排名情况.png"
        },
        [pscustomobject]@{
            WorksheetName = "各地市周排名结果"
            ChartIndex = 2
            OutputPath = Join-Path $RunDir "4_PM2.5周均值对比.png"
        },
        [pscustomobject]@{
            WorksheetName = "国控站点距平结果"
            ChartIndex = 1
            OutputPath = Join-Path $RunDir "6_PM2.5浓度距平图.png"
        }
    )
    Export-NativeChartsFromFinalWorkbook -WorkbookPath $WorkbookPath -Jobs $jobs
}

# [BEGINNER-GUIDE] 函数 Set-CalendarTitleCell
# 用途：更新工作簿、图表、对象或运行状态。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
# ── 日历布局、分位数和工作簿 ──
function Set-CalendarTitleCell {
    param(
        [object]$Cell,
        [string]$Text,
        [string]$Pollutant
    )
    $Cell.Value2 = $Text
    # 正式日历标题固定使用“方正小标宋简体＋Times New Roman”。
    # 除整格设置外，后面再对污染物前后文字段显式设置字体和粗体，
    # 避免混合字体和下标处理后中文段的Bold属性在Excel导出时丢失。
    $Cell.Font.Name = "方正小标宋简体"
    $Cell.Font.Size = 16
    $Cell.Font.Bold = $true
    $Cell.Font.Color = 0
    $Cell.Font.Subscript = $false

    if ($Pollutant -eq "PM2.5") {
        $tokenIndex = $Text.IndexOf("PM2.5", [StringComparison]::Ordinal)
        if ($tokenIndex -ge 0) {
            $pollutantRun = $Cell.Characters($tokenIndex + 1, 5)
            $pollutantRun.Font.Name = "Times New Roman"
            $pollutantRun.Font.Size = 16
            $pollutantRun.Font.Bold = $true
            $pollutantRun.Font.Subscript = $false
            Release-ComObject $pollutantRun
            $subscript = $Cell.Characters($tokenIndex + 3, 3)
            $subscript.Font.Subscript = $true
            Release-ComObject $subscript
        }
    }
    elseif ($Pollutant -eq "O3") {
        $tokenIndex = $Text.IndexOf("O3", [StringComparison]::Ordinal)
        if ($tokenIndex -ge 0) {
            $pollutantRun = $Cell.Characters($tokenIndex + 1, 2)
            $pollutantRun.Font.Name = "Times New Roman"
            $pollutantRun.Font.Size = 16
            $pollutantRun.Font.Bold = $true
            $pollutantRun.Font.Subscript = $false
            Release-ComObject $pollutantRun
            $subscript = $Cell.Characters($tokenIndex + 2, 1)
            $subscript.Font.Subscript = $true
            Release-ComObject $subscript
        }
    }

    $tokenLength = if ($Pollutant -eq "PM2.5") { 5 } else { 2 }
    $tokenIndex = $Text.IndexOf($Pollutant, [StringComparison]::Ordinal)
    if ($tokenIndex -gt 0) {
        $prefixRun = $Cell.Characters(1, $tokenIndex)
        $prefixRun.Font.Name = "方正小标宋简体"
        $prefixRun.Font.Size = 16
        $prefixRun.Font.Bold = $true
        $prefixRun.Font.Subscript = $false
        Release-ComObject $prefixRun
    }
    $suffixLength = $Text.Length - ($tokenIndex + $tokenLength)
    if ($tokenIndex -ge 0 -and $suffixLength -gt 0) {
        $suffixRun = $Cell.Characters($tokenIndex + $tokenLength + 1, $suffixLength)
        $suffixRun.Font.Name = "方正小标宋简体"
        $suffixRun.Font.Size = 16
        $suffixRun.Font.Bold = $true
        $suffixRun.Font.Subscript = $false
        Release-ComObject $suffixRun
    }
}

# [BEGINNER-GUIDE] 函数 Set-CalendarDateCell
# 用途：更新工作簿、图表、对象或运行状态。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Set-CalendarDateCell {
    param(
        [object]$Cell,
        [datetime]$DateValue
    )
    [string]$text = "$($DateValue.Day)日"
    $Cell.Value2 = $text
    $Cell.Font.Size = 12
    $Cell.Font.Bold = $false
    $Cell.Font.Color = 0

    $digits = $Cell.Characters(1, $text.Length - 1)
    $digits.Font.Name = "Times New Roman"
    $digits.Font.Size = 12
    Release-ComObject $digits

    $suffix = $Cell.Characters($text.Length, 1)
    $suffix.Font.Name = "宋体"
    $suffix.Font.Size = 12
    Release-ComObject $suffix
}

# [BEGINNER-GUIDE] 函数 Set-CalendarValueFont
# 用途：更新工作簿、图表、对象或运行状态。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Set-CalendarValueFont {
    param([object]$Cell)
    $Cell.Font.Name = "Times New Roman"
    $Cell.Font.Size = 14
    $Cell.Font.Bold = $false
    $Cell.Font.Color = 0
}

# [BEGINNER-GUIDE] 函数 Ensure-CalendarSixthWeekFormat
# 用途：封装当前脚本中的一组相关 PowerShell 操作。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Ensure-CalendarSixthWeekFormat {
    param(
        [object]$Sheet,
        [int]$FirstColumn,
        [int]$DateStartRow,
        [int]$WeekCount
    )
    if ($WeekCount -lt 6) {
        return
    }

    $source = $Sheet.Range(
        $Sheet.Cells.Item($DateStartRow + 8, $FirstColumn),
        $Sheet.Cells.Item($DateStartRow + 9, $FirstColumn + 6)
    )
    $target = $Sheet.Range(
        $Sheet.Cells.Item($DateStartRow + 10, $FirstColumn),
        $Sheet.Cells.Item($DateStartRow + 11, $FirstColumn + 6)
    )
    try {
        [void]$source.Copy()
        [void]$target.PasteSpecial(-4122) # xlPasteFormats
        $Sheet.Application.CutCopyMode = 0
        $Sheet.Rows.Item($DateStartRow + 10).RowHeight = $Sheet.Rows.Item($DateStartRow + 8).RowHeight
        $Sheet.Rows.Item($DateStartRow + 11).RowHeight = $Sheet.Rows.Item($DateStartRow + 9).RowHeight
    }
    finally {
        Release-ComObject $target
        Release-ComObject $source
    }
}

# [BEGINNER-GUIDE] 函数 Get-PercentileInc
# 用途：读取或查找后续步骤需要的数据/对象。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Get-PercentileInc {
    param(
        [double[]]$Values,
        [double]$Probability
    )
    if ($Values.Count -eq 0) {
        throw "PERCENTILE.INC至少需要一个有效数值。"
    }
    if ($Probability -lt 0.0 -or $Probability -gt 1.0) {
        throw "PERCENTILE.INC的概率必须位于0到1之间。"
    }

    [double[]]$sorted = @($Values | Sort-Object)
    if ($sorted.Count -eq 1) {
        return $sorted[0]
    }

    $position = ($sorted.Count - 1) * $Probability
    $lowerIndex = [int][math]::Floor($position)
    $upperIndex = [int][math]::Ceiling($position)
    if ($lowerIndex -eq $upperIndex) {
        return $sorted[$lowerIndex]
    }

    $weight = $position - $lowerIndex
    return $sorted[$lowerIndex] + (
        ($sorted[$upperIndex] - $sorted[$lowerIndex]) * $weight
    )
}

# [BEGINNER-GUIDE] 函数 Write-CalendarPanel
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Write-CalendarPanel {
    param(
        [object]$Sheet,
        [object]$Values,
        [int]$Year,
        [int]$Month,
        [int]$FirstColumn,
        [int]$DateStartRow,
        [string]$Pollutant,
        [bool]$IncludeLeadingDays = $false
    )
    $panelRange = $Sheet.Range(
        $Sheet.Cells.Item($DateStartRow, $FirstColumn),
        $Sheet.Cells.Item($DateStartRow + 11, $FirstColumn + 6)
    )
    $panelRange.ClearContents()
    $panelRange.Interior.Pattern = -4142
    $panelRange.Font.Color = 0
    $panelRange.Font.Bold = $false
    Release-ComObject $panelRange

    $sum = 0.0
    $count = 0
    $monthValues = [System.Collections.Generic.List[double]]::new()
    $first = Get-Date -Year $Year -Month $Month -Day 1
    $offset = if ([int]$first.DayOfWeek -eq 0) { 6 } else { [int]$first.DayOfWeek - 1 }
    $days = [datetime]::DaysInMonth($Year, $Month)
    $weekCount = [int][math]::Ceiling(($offset + $days) / 7.0)
    Ensure-CalendarSixthWeekFormat -Sheet $Sheet -FirstColumn $FirstColumn -DateStartRow $DateStartRow -WeekCount $weekCount
    $gridStart = $first.AddDays(-$offset)
    $last = $first.AddMonths(1).AddDays(-1)
    for ($calendarDate = $gridStart; $calendarDate -le $last; $calendarDate = $calendarDate.AddDays(1)) {
        if (-not $IncludeLeadingDays -and $calendarDate -lt $first) {
            continue
        }
        $position = [int](($calendarDate - $gridStart).TotalDays)
        $week = [int][math]::Floor($position / 7)
        $column = [int]($FirstColumn + ($position % 7))
        $dateRow = [int]($DateStartRow + $week * 2)
        $valueRow = $dateRow + 1
        $key = $calendarDate.ToString("yyyy-MM-dd")
        $dateCell = $Sheet.Cells.Item($dateRow, $column)
        Set-CalendarDateCell -Cell $dateCell -DateValue $calendarDate
        Release-ComObject $dateCell
        $value = Get-PropertyValue $Values $key
        if ($null -ne $value) {
            $number = [double]$value
            $valueCell = $Sheet.Cells.Item($valueRow, $column)
            $valueCell.Value2 = $number
            Set-CalendarValueFont -Cell $valueCell
            $valueCell.Interior.Pattern = 1
            if ($Pollutant -eq "PM2.5") {
                if ($number -le 35) { $valueCell.Interior.Color = 5287936 }
                elseif ($number -le 75) { $valueCell.Interior.Color = 65535 }
                elseif ($number -le 115) { $valueCell.Interior.Color = 49407 }
                elseif ($number -le 150) { $valueCell.Interior.Color = 255 }
                elseif ($number -le 250) { $valueCell.Interior.Color = 10498160 }
                else { $valueCell.Interior.Color = 2293886 }
            }
            else {
                if ($number -le 100) { $valueCell.Interior.Color = 5287936 }
                elseif ($number -le 160) { $valueCell.Interior.Color = 65535 }
                elseif ($number -le 215) { $valueCell.Interior.Color = 49407 }
                elseif ($number -le 265) { $valueCell.Interior.Color = 255 }
                elseif ($number -le 800) { $valueCell.Interior.Color = 10498160 }
                else { $valueCell.Interior.Color = 2293886 }
            }
            if ($calendarDate.Year -eq $Year -and $calendarDate.Month -eq $Month) {
                $sum += $number
                $count++
                $monthValues.Add($number)
            }
            Release-ComObject $valueCell
        }
    }

    if ($count -gt 0) {
        # 所有坐标显式转为整数，避免COM把计算结果当作浮点参数。
        $averagePosition = [int]($offset + $days)
        $averageWeek = [int][math]::Floor($averagePosition / 7)
        $averageColumn = [int]($FirstColumn + ($averagePosition % 7))
        $averageDateRow = [int]($DateStartRow + $averageWeek * 2)
        $averageValueRow = [int]($averageDateRow + 1)
        $labelCell = $Sheet.Cells.Item($averageDateRow, $averageColumn)
        $averageCell = $Sheet.Cells.Item($averageValueRow, $averageColumn)
        $summaryValue = if ($Pollutant -eq "O3") {
            Get-PercentileInc -Values $monthValues.ToArray() -Probability 0.9
        }
        else {
            $sum / $count
        }
        $labelCell.Value2 = "平均值"
        $averageCell.Value2 = [math]::Round($summaryValue, 1)
        $labelCell.Font.Name = "宋体"
        $labelCell.Font.Size = 14
        $averageCell.Font.Name = "Times New Roman"
        $averageCell.Font.Size = 14
        $labelCell.Font.Color = 255
        $averageCell.Font.Color = 255
        $labelCell.Font.Bold = $true
        $averageCell.Font.Bold = $true
        $averageCell.NumberFormat = "0.0"
        Release-ComObject $labelCell
        Release-ComObject $averageCell
    }
}

# [BEGINNER-GUIDE] 函数 Get-CalendarLayout
# 用途：读取或查找后续步骤需要的数据/对象。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Get-CalendarLayout {
    param([object]$Sheet)

    $pm25Titles = @()
    $o3Titles = @()
    $used = $Sheet.UsedRange
    try {
        $firstRow = [int]$used.Row
        $firstColumn = [int]$used.Column
        $lastRow = $firstRow + [int]$used.Rows.Count - 1
        $lastColumn = $firstColumn + [int]$used.Columns.Count - 1
        for ($row = $firstRow; $row -le $lastRow; $row++) {
            for ($column = $firstColumn; $column -le $lastColumn; $column++) {
                $cell = $Sheet.Cells.Item($row, $column)
                try {
                    $text = [string]$cell.Text
                    $compact = $text -replace "\s", ""
                    if ($compact -match "PM.*日历图") {
                        $pm25Titles += [pscustomobject]@{ Row = $row; Column = $column }
                    }
                    elseif ($compact -match "O.*日历图") {
                        $o3Titles += [pscustomobject]@{ Row = $row; Column = $column }
                    }
                }
                finally {
                    Release-ComObject $cell
                }
            }
        }
    }
    finally {
        Release-ComObject $used
    }

    $pm25Titles = @($pm25Titles | Sort-Object Row, Column)
    $o3Titles = @($o3Titles | Sort-Object Row, Column)
    if ($pm25Titles.Count -lt 2 -or $o3Titles.Count -lt 2) {
        throw "日历工作表[$($Sheet.Name)]中未找到两组PM2.5、O3日历标题。"
    }

    return [pscustomobject]@{
        PriorPm25 = $pm25Titles[0]
        CurrentPm25 = $pm25Titles[$pm25Titles.Count - 1]
        PriorO3 = $o3Titles[0]
        CurrentO3 = $o3Titles[$o3Titles.Count - 1]
    }
}

# [BEGINNER-GUIDE] 函数 Get-CalendarWorksheet
# 用途：读取或查找后续步骤需要的数据/对象。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Get-CalendarWorksheet {
    param(
        [object]$Workbook,
        [int]$Month
    )
    $candidateNames = @("${Month}月", "Sheet2 (2)", "Sheet2")
    foreach ($candidateName in $candidateNames) {
        try {
            $candidate = $Workbook.Worksheets.Item($candidateName)
            if ($null -ne $candidate) {
                return $candidate
            }
        }
        catch {
            continue
        }
    }
    throw "日历模板中找不到[${Month}月]工作表，也找不到兼容的旧日历工作表。"
}

# [BEGINNER-GUIDE] 函数 Write-CalendarWorkbook
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Write-CalendarWorkbook {
    param([object]$Workbook, [object]$Payload, [string]$RunDir)
    $cutoff = [datetime]::Parse([string]$Payload.cutoff)
    $month = $cutoff.Month
    $sheet = Get-CalendarWorksheet -Workbook $Workbook -Month $month
    try {
        $priorYear = $cutoff.Year - 1
        $layout = Get-CalendarLayout -Sheet $sheet
        $priorPm25Title = $sheet.Cells.Item($layout.PriorPm25.Row, $layout.PriorPm25.Column)
        $priorO3Title = $sheet.Cells.Item($layout.PriorO3.Row, $layout.PriorO3.Column)
        $currentPm25Title = $sheet.Cells.Item($layout.CurrentPm25.Row, $layout.CurrentPm25.Column)
        $currentO3Title = $sheet.Cells.Item($layout.CurrentO3.Row, $layout.CurrentO3.Column)
        Set-CalendarTitleCell $priorPm25Title "${priorYear}年${month}月PM2.5日历图" "PM2.5"
        Set-CalendarTitleCell $priorO3Title "${priorYear}年${month}月O3日历图" "O3"
        Set-CalendarTitleCell $currentPm25Title "$($cutoff.Year)年${month}月PM2.5日历图" "PM2.5"
        Set-CalendarTitleCell $currentO3Title "$($cutoff.Year)年${month}月O3日历图" "O3"
        foreach ($titleCell in @($priorPm25Title, $priorO3Title, $currentPm25Title, $currentO3Title)) {
            Release-ComObject $titleCell
        }

        foreach ($titlePosition in @(
            $layout.PriorPm25,
            $layout.PriorO3,
            $layout.CurrentPm25,
            $layout.CurrentO3
        )) {
            $weekdayRange = $sheet.Range(
                $sheet.Cells.Item($titlePosition.Row + 1, $titlePosition.Column),
                $sheet.Cells.Item($titlePosition.Row + 1, $titlePosition.Column + 6)
            )
            $weekdayRange.Font.Name = "仿宋"
            $weekdayRange.Font.Size = 14
            $weekdayRange.Font.Bold = $false
            $weekdayRange.Font.Color = 0
            Release-ComObject $weekdayRange
        }

        Write-CalendarPanel $sheet $Payload.calendar.prior_pm25 $priorYear $month `
            $layout.PriorPm25.Column ($layout.PriorPm25.Row + 3) "PM2.5"
        Write-CalendarPanel $sheet $Payload.calendar.prior_o3 $priorYear $month `
            $layout.PriorO3.Column ($layout.PriorO3.Row + 3) "O3"
        Write-CalendarPanel $sheet $Payload.calendar.current_pm25 $cutoff.Year $month `
            $layout.CurrentPm25.Column ($layout.CurrentPm25.Row + 3) "PM2.5"
        Write-CalendarPanel $sheet $Payload.calendar.current_o3 $cutoff.Year $month `
            $layout.CurrentO3.Column ($layout.CurrentO3.Row + 3) "O3"

        # 不再假定旧模板是“2025在上、2026在下”。新版模板可把四块日历
        # 横向放在同一行（2025在左、当年在右），导出范围按实际标题坐标计算。
        $panelPositions = @(
            [pscustomobject]@{ Position = $layout.PriorPm25; Year = $priorYear },
            [pscustomobject]@{ Position = $layout.PriorO3; Year = $priorYear },
            [pscustomobject]@{ Position = $layout.CurrentPm25; Year = $cutoff.Year },
            [pscustomobject]@{ Position = $layout.CurrentO3; Year = $cutoff.Year }
        )
        $exportTopRow = ($panelPositions | ForEach-Object { $_.Position.Row } | Measure-Object -Minimum).Minimum
        $exportLeftColumn = ($panelPositions | ForEach-Object { $_.Position.Column } | Measure-Object -Minimum).Minimum
        $exportRightColumn = ($panelPositions | ForEach-Object { $_.Position.Column + 6 } | Measure-Object -Maximum).Maximum
        $exportBottomRow = ($panelPositions | ForEach-Object {
            $panelFirst = Get-Date -Year $_.Year -Month $month -Day 1
            $panelOffset = if ([int]$panelFirst.DayOfWeek -eq 0) { 6 } else { [int]$panelFirst.DayOfWeek - 1 }
            $panelAveragePosition = $panelOffset + [datetime]::DaysInMonth($_.Year, $month)
            $panelAverageWeek = [int][math]::Floor($panelAveragePosition / 7)
            $_.Position.Row + 3 + $panelAverageWeek * 2 + 1
        } | Measure-Object -Maximum).Maximum
        $exportRange = $sheet.Range(
            $sheet.Cells.Item($exportTopRow, $exportLeftColumn),
            $sheet.Cells.Item($exportBottomRow, $exportRightColumn)
        )
        $exportAddress = [string]$exportRange.Address()
        Release-ComObject $exportRange
        $script:CalendarExportWorksheetName = [string]$sheet.Name
        $script:CalendarExportAddress = $exportAddress
        # 先保留Excel导出的安全回退图；最终文件保存后再由WPS覆盖第1张图，
        # 以使用WPS对“方正小标宋简体＋Times New Roman”混合粗体的渲染效果。
        Export-RangePng $sheet $exportAddress (Join-Path $RunDir "1_PM2.5_O3日历图.png") 4.0
    }
    finally { Release-ComObject $sheet }
}

# [BEGINNER-GUIDE] 函数 Write-NoiseRawData
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
# ── 噪声站点原始值、年度计算与输出 ──
function Write-NoiseRawData {
    param(
        [object]$Worksheet,
        [object[]]$Records,
        [string]$TempDir
    )
    $headers = @(
        "城市", "区县", "站点", "唯一编码", "站点类型", "时间",
        "Ld(dB)", "VDR(d)(%)", "Ln(dB)", "VDR(n)(%)", "Ln-max(dB)",
        "VDR(%)", "Ldn(dB)", "L5(dB)", "L10(dB)", "L50(dB)",
        "L90(dB)", "L95(dB)", "Lmin(dB)", "Lmax(dB)", "SD(无量纲)",
        "风速(m/s)", "降水量(mm)"
    )
    # UsedRange 在这个旧模板中会低估真实数据末行，不能据此清理。
    # A列每条站点记录都有城市名，向上查找可准确覆盖模板残留行。
    $bottomCell = $Worksheet.Cells.Item($Worksheet.Rows.Count, 1)
    $oldLastCell = $bottomCell.End(-4162)  # xlUp
    $usedRange = $Worksheet.UsedRange
    $usedRows = $usedRange.Rows
    $usedLastRow = [int]$usedRange.Row + [int]$usedRows.Count - 1
    $oldLastRow = [math]::Max(
        [math]::Max(2, [int]$oldLastCell.Row),
        $usedLastRow
    )
    Write-Trace "清理模板旧台账：oldLastRow=$oldLastRow。"
    Release-ComObject $usedRows
    Release-ComObject $usedRange
    Release-ComObject $oldLastCell
    Release-ComObject $bottomCell
    [void]$Worksheet.Range("A2:Z$oldLastRow").ClearContents()

    $rowCount = @($Records).Count
    if ($rowCount -eq 0) {
        throw "每周噪声台账没有可写入的日均值记录。"
    }
    # PowerShell 的二维 SAFEARRAY 经 COM 写入复杂模板时会发生静默错位。
    # 改用 Excel 原生文本导入，确保每一条记录、每一列严格对应。
    $tsvPath = Join-Path $TempDir "噪声周表_标准化导入台账.tsv"
    $builder = [System.Text.StringBuilder]::new()
    foreach ($record in $Records) {
        $fields = foreach ($header in $headers) {
            $property = $record.PSObject.Properties[$header]
            $rawValue = if ($null -eq $property) { $null } else { $property.Value }
            $value = Convert-ToExcelValue $header $rawValue
            if ($null -eq $value) {
                ""
            }
            elseif ($value -is [double] -or $value -is [float] -or
                    $value -is [decimal] -or $value -is [int]) {
                ([Convert]::ToDouble($value)).ToString(
                    "G17",
                    [Globalization.CultureInfo]::InvariantCulture
                )
            }
            else {
                ([string]$value) -replace "[`r`n`t]", " "
            }
        }
        [void]$builder.AppendLine(($fields -join "`t"))
    }
    [IO.File]::WriteAllText(
        $tsvPath,
        $builder.ToString(),
        [Text.UTF8Encoding]::new($true)
    )
    Write-Trace "标准化导入台账已生成：$tsvPath，共${rowCount}条。"

    $destination = $Worksheet.Range("A2")
    $query = $Worksheet.QueryTables.Add("TEXT;$tsvPath", $destination)
    $query.TextFilePlatform = 65001
    $query.TextFileParseType = 1
    $query.TextFileTextQualifier = 1
    $query.TextFileTabDelimiter = $true
    $query.TextFileCommaDelimiter = $false
    $query.TextFileSemicolonDelimiter = $false
    $query.TextFileSpaceDelimiter = $false
    $query.AdjustColumnWidth = $false
    $query.PreserveFormatting = $true
    $query.RefreshStyle = 0
    [void]$query.Refresh($false)
    $query.Delete()
    Release-ComObject $query
    Release-ComObject $destination
    Write-Trace "Excel原生导入完成。"
    $lastRow = $rowCount + 1
    if ($oldLastRow -gt $lastRow) {
        [void]$Worksheet.Range("A$($lastRow + 1):Z$oldLastRow").ClearContents()
    }
    $Worksheet.Range("F2:F$lastRow").NumberFormat = "yyyy-mm-dd"
    $Worksheet.Range("X2").Formula = "=MONTH(F2)"
    $Worksheet.Range("Y2").Formula = "=YEAR(F2)"
    $Worksheet.Range("Z2").Formula = '=IF(E2=4,IF(I2>45,"不达标","达标"),IF(E2=5,IF(I2>50,"不达标","达标"),IF(E2=6,IF(I2>55,"不达标","达标"),IF(E2=7,IF(I2>55,"不达标","达标"),""))))'
    $formulaRange = $Worksheet.Range("X2:Z$lastRow")
    try {
        [void]$formulaRange.FillDown()
    }
    finally {
        Release-ComObject $formulaRange
    }
    $Worksheet.Range("X2:Y$lastRow").NumberFormat = "0"
    return $lastRow
}

# [BEGINNER-GUIDE] 函数 Write-YearSection
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Write-YearSection {
    param(
        [object]$Worksheet,
        [int]$StartRow,
        [int]$Year,
        [int]$CutoffMonth,
        [string[]]$Sites,
        [int]$RawLastRow
    )
    $titleRow = $StartRow
    $headerRow = $StartRow + 1
    $firstSiteRow = $StartRow + 2
    $lastSiteRow = $firstSiteRow + $Sites.Count - 1
    $totalRow = $lastSiteRow + 1

    $Worksheet.Range("Z$titleRow:AM$totalRow").ClearContents()
    $Worksheet.Range("Z$titleRow").Value2 = "${Year}年噪声超标情况（天）"
    $Worksheet.Range("Z$titleRow:AM$titleRow").Merge()
    $Worksheet.Range("Z$headerRow").Value2 = "站点"
    for ($month = 1; $month -le 12; $month++) {
        $column = 26 + $month
        $Worksheet.Cells.Item($headerRow, $column).Value2 = "${month}月"
    }
    $Worksheet.Range("AM$headerRow").Value2 = "总计"

    for ($index = 0; $index -lt $Sites.Count; $index++) {
        $row = $firstSiteRow + $index
        $Worksheet.Cells.Item($row, 26).Value2 = $Sites[$index]
        for ($month = 1; $month -le 12; $month++) {
            $column = 26 + $month
            $formula = '=COUNTIFS(' +
                "'达标天数统计（原始数据）'!`$C`$2:`$C`$$RawLastRow,`$Z$row," +
                "'达标天数统计（原始数据）'!`$X`$2:`$X`$$RawLastRow,$month," +
                "'达标天数统计（原始数据）'!`$Y`$2:`$Y`$$RawLastRow,$Year," +
                "'达标天数统计（原始数据）'!`$Z`$2:`$Z`$$RawLastRow,""不达标"")"
            $Worksheet.Cells.Item($row, $column).Formula = $formula
        }
        $Worksheet.Cells.Item($row, 39).Formula = "=SUM(AA$row:AL$row)"
    }
    $Worksheet.Range("Z$totalRow").Value2 = "总计"
    for ($column = 27; $column -le 39; $column++) {
        $letter = $Worksheet.Cells.Item(1, $column).Address($false, $false) -replace '\d', ''
        $Worksheet.Cells.Item($totalRow, $column).Formula =
            "=SUM($letter$firstSiteRow`:$letter$lastSiteRow)"
    }

    $range = $Worksheet.Range("Z$titleRow:AM$totalRow")
    $range.HorizontalAlignment = -4108
    $range.VerticalAlignment = -4108
    Set-TableBorders $range
    $Worksheet.Range("Z$titleRow:AM$headerRow").Font.Bold = $true
    $Worksheet.Range("Z$titleRow:AM$titleRow").Interior.Color = 13434828
    $Worksheet.Range("Z$headerRow:AM$headerRow").Interior.Color = 13434828
    Release-ComObject $range
    return @{
        FirstSiteRow = $firstSiteRow
        LastSiteRow = $lastSiteRow
        TotalRow = $totalRow
    }
}

# [BEGINNER-GUIDE] 函数 Write-NoiseCalculationArea
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Write-NoiseCalculationArea {
    param(
        [object]$Worksheet,
        [datetime]$Cutoff,
        [string[]]$Sites,
        [int]$RawLastRow
    )
    $year = $Cutoff.Year
    # 原模板 A:AH 内含数据透视表，不能直接清空或改写。
    # 将可追溯公式放到模板右侧未使用的 BK:CA，避免破坏原透视表。
    [void]$Worksheet.Range("BK1:CA26").ClearContents()
    $Worksheet.Range("BK1:CA1").Merge()
    $Worksheet.Range("BK1").Value = "${year}年噪声达标率公式核对区"
    $headers = @(
        "站点", "1月不达标", "2月不达标", "3月不达标", "4月不达标",
        "5月不达标", "6月不达标", "7月不达标", "8月不达标",
        "9月不达标", "10月不达标", "11月不达标", "12月不达标",
        "不达标总计", "计算分母天数", "按口径达标天数", "达标率"
    )
    for ($column = 63; $column -le 79; $column++) {
        $headerIndex = $column - 63
        $headerText = [string]$headers[$headerIndex]
        $headerCell = $Worksheet.Cells.Item(2, $column)
        try {
            # QueryTable 导入后 Value2 对字符串偶发 InvalidCastException；
            # 普通 Value 走 Excel 自身的文本转换路径，更稳定。
            $headerCell.Value = $headerText
        }
        finally {
            Release-ComObject $headerCell
        }
    }
    for ($index = 0; $index -lt $Sites.Count; $index++) {
        $row = 3 + $index
        $siteName = [string]$Sites[$index]
        $siteCell = $Worksheet.Cells.Item($row, 63)
        try {
            $siteCell.Value = $siteName
        }
        finally {
            Release-ComObject $siteCell
        }
        for ($month = 1; $month -le 12; $month++) {
            $column = 63 + $month
            $Worksheet.Cells.Item($row, $column).Formula =
                '=COUNTIFS(' +
                "'达标天数统计（原始数据）'!`$C`$2:`$C`$$RawLastRow,`$BK$row," +
                "'达标天数统计（原始数据）'!`$X`$2:`$X`$$RawLastRow,$month," +
                "'达标天数统计（原始数据）'!`$Y`$2:`$Y`$$RawLastRow,$year," +
                "'达标天数统计（原始数据）'!`$Z`$2:`$Z`$$RawLastRow,""不达标"")"
        }
        $Worksheet.Cells.Item($row, 76).Formula = "=SUM(BL$row`:BW$row)"
        # 平台完全没有站点行时视为断网缺测，不进入该站点分母；已有行但
        # Ln为空仍保持原口径，计入分母并由状态列决定是否不达标。
        $Worksheet.Cells.Item($row, 77).Formula =
            '=COUNTIFS(' +
            "'达标天数统计（原始数据）'!`$C`$2:`$C`$$RawLastRow,`$BK$row," +
            "'达标天数统计（原始数据）'!`$Y`$2:`$Y`$$RawLastRow,$year)"
        $Worksheet.Cells.Item($row, 78).Formula = "=BY$row-BX$row"
        $Worksheet.Cells.Item($row, 79).Formula = "=IFERROR(BZ$row/BY$row,0)"
    }
    $range = $Worksheet.Range("BK1:CA$($Sites.Count + 2)")
    $range.HorizontalAlignment = -4108
    $range.VerticalAlignment = -4108
    Set-TableBorders $range
    $Worksheet.Range("BK1:CA2").Font.Bold = $true
    $Worksheet.Range("CA3:CA$($Sites.Count + 2)").NumberFormat = "0.0%"
    $Worksheet.Columns.Item("BK").ColumnWidth = 20
    Release-ComObject $range
}

# [BEGINNER-GUIDE] 函数 Write-FinalNoiseTable
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Write-FinalNoiseTable {
    param(
        [object]$Worksheet,
        [int]$Year,
        [object]$NoiseRates
    )
    $Worksheet.Range("AY15").Value = "${Year}年中心城区噪声达标率统计表"
    $Worksheet.Range("AY16").Value = "中心城区"
    $Worksheet.Range("AZ16").Value = "达标率"
    $Worksheet.Range("AY17").Value = "珠山区"
    $Worksheet.Range("AY18").Value = "昌江区"
    $Worksheet.Range("AY19").Value = "高新区"
    $Worksheet.Range("AY20").Value = "昌南新区"
    # Python payload 是最终业务结果；右侧公式区只负责独立核对，不驱动最终值。
    $districtRows = @{
        "珠山区" = 17
        "昌江区" = 18
        "高新区" = 19
        "昌南新区" = 20
    }
    foreach ($district in $districtRows.Keys) {
        $property = $NoiseRates.PSObject.Properties[$district]
        if ($null -eq $property) {
            throw "噪声达标率载荷缺少地区：$district。"
        }
        $Worksheet.Cells.Item($districtRows[$district], 52).Value2 =
            [double]$property.Value / 100.0
    }
    $Worksheet.Range("AZ17:AZ20").NumberFormat = "0.0%"
    $range = $Worksheet.Range("AY15:AZ20")
    $range.HorizontalAlignment = -4108
    $range.VerticalAlignment = -4108
    Set-TableBorders $range
    $Worksheet.Range("AY15:AZ16").Font.Bold = $true
    Release-ComObject $range
}

if (-not (Test-Path -LiteralPath $PayloadPath)) {
    throw "找不到每周图表数据台账：$PayloadPath"
}
$payload = Get-Content -LiteralPath $PayloadPath -Raw -Encoding UTF8 | ConvertFrom-Json
$runDir = [string]$payload.run_dir
$script:TracePath = Join-Path $runDir "每周图表写入跟踪.log"
[IO.File]::WriteAllText(
    $script:TracePath,
    "",
    [Text.UTF8Encoding]::new($true)
)
$noiseTemplate = [string]$payload.noise_template
$noiseOutput = [string]$payload.noise_output
$airTemplate = [string]$payload.air_template
$airOutput = [string]$payload.air_output
$masterTemplate = [string]$payload.master_template
$masterOutput = [string]$payload.master_output
$chartDiagnosticsEnabled = $env:JZH_WEEKLY_CHART_DIAGNOSTICS -eq "1"
$chartDiagnosticsPath = Join-Path $runDir "周图截图链诊断.txt"
if (-not (Test-Path -LiteralPath $noiseTemplate)) {
    throw "找不到噪声原模板：$noiseTemplate"
}
if (-not (Test-Path -LiteralPath $airTemplate)) {
    throw "找不到空气质量原模板：$airTemplate"
}
if (-not (Test-Path -LiteralPath $masterTemplate)) {
    throw "找不到日历图原模板：$masterTemplate"
}
if (-not (Test-Path -LiteralPath $runDir)) {
    [void](New-Item -ItemType Directory -Path $runDir -Force)
}
Copy-Item -LiteralPath $noiseTemplate -Destination $noiseOutput -Force
Copy-Item -LiteralPath $airTemplate -Destination $airOutput -Force
Copy-Item -LiteralPath $masterTemplate -Destination $masterOutput -Force
if ($chartDiagnosticsEnabled) {
    "每周图表最终工作簿到PNG截图链诊断`r`n" |
        Set-Content -LiteralPath $chartDiagnosticsPath -Encoding UTF8
}

$excel = $null
$workbook = $null
$airWorkbook = $null
$masterWorkbook = $null
$rawSheet = $null
$finalSheet = $null
try {
    Write-Trace "开始打开每周图表模板。"
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AskToUpdateLinks = $false
    $excel.AutomationSecurity = 3
    $excel.ScreenUpdating = $false
    $excel.EnableEvents = $false

    if ($env:JZH_WEEKLY_SKIP_AIR -ne "1") {
        Write-Trace "开始写入空气质量周图模板。"
        $airWorkbook = $excel.Workbooks.Open($airOutput, 0, $false)
        $excel.Calculation = -4135
        Write-CityWeeklyCharts $airWorkbook $payload
        Write-StationWeeklyCharts $airWorkbook $payload
        Write-CountyWeeklyTable $airWorkbook $payload
        if ($chartDiagnosticsEnabled) {
            Write-DistanceChartDiagnostics $airWorkbook "A_BEFORE_SAVE" $chartDiagnosticsPath
        }
        $airWorkbook.Save()
        if ($chartDiagnosticsEnabled) {
            Write-DistanceChartDiagnostics $airWorkbook "B_AFTER_SAVE" $chartDiagnosticsPath
        }
        $airWorkbook.Close($false)
        Release-ComObject $airWorkbook
        $airWorkbook = $null
        Write-Trace "空气质量周图模板已保存，准备从最终文件重新打开并导出第2至第6张图。"

        $airWorkbook = $excel.Workbooks.Open($airOutput, 0, $true)
        if ($chartDiagnosticsEnabled) {
            Write-DistanceChartDiagnostics $airWorkbook "C_REOPEN_FINAL_XLSX" $chartDiagnosticsPath
        }
        Export-AirWeeklyRangePictures $airWorkbook $runDir
        $airWorkbook.Close($false)
        Release-ComObject $airWorkbook
        $airWorkbook = $null
        Write-Trace "已从重新打开的最终空气质量工作簿导出第2、5张区域图。"

        Export-AirWeeklyNativeCharts $airOutput $runDir
        Write-Trace "已使用WPS/KET从最终空气质量工作簿导出第3、4、6张原生图表。"

        Write-Trace "开始写入PM2.5、O3日历图模板。"
        $masterWorkbook = $excel.Workbooks.Open($masterOutput, 0, $false)
        $excel.Calculation = -4135
        Write-CalendarWorkbook $masterWorkbook $payload $runDir
        $masterWorkbook.Save()
        $masterWorkbook.Close($true)
        Release-ComObject $masterWorkbook
        $masterWorkbook = $null
        Write-Trace "日历工作簿已保存；待Excel完全退出后由WPS重新导出第1张图。"
    }

    Write-Trace "开始打开噪声模板。"
    $workbook = $excel.Workbooks.Open($noiseOutput, 0, $false)
    $excel.Calculation = -4135
    $rawSheet = $workbook.Worksheets.Item("达标天数统计（原始数据）")
    $finalSheet = $workbook.Worksheets.Item("年累计达标天统计")

    $records = @($payload.noise_records)
    $rawLastRow = Write-NoiseRawData $rawSheet $records $runDir
    Write-Trace "原始数据写入完成：rawLastRow=$rawLastRow，类型=$($rawLastRow.GetType().FullName)"
    $rawSheet.Range("X2:Z$rawLastRow").Calculate()
    Start-Sleep -Milliseconds 800
    $sites = @(
        "昌江区高新区",
        "昌江区西郊街道",
        "昌江区新枫街道",
        "景兴大道",
        "珠山区里村街道",
        "珠山区新厂街道",
        "珠山区新村街道"
    )
    $cutoff = [datetime]::Parse([string]$payload.cutoff)
    # 原模板Z:AM是数据透视表，不覆盖、不清空。独立核对公式写在右侧
    # BK:CA，最终区县表再引用逐站达标率。
    Write-NoiseCalculationArea $finalSheet $cutoff $sites $rawLastRow
    Write-FinalNoiseTable $finalSheet $cutoff.Year $payload.noise_rates
    Write-Trace "公式区域和最终表写入完成。"

    $finalSheet.Range("BK1:CA$($sites.Count + 2)").Calculate()
    $finalSheet.Range("AZ17:AZ20").Calculate()
    $workbook.Save()
    Write-Trace "公式计算并保存完成。"

    $expected = $payload.noise_rates
    $districtRows = @{
        "珠山区" = 17
        "昌江区" = 18
        "高新区" = 19
        "昌南新区" = 20
    }
    $checkLines = [System.Collections.Generic.List[string]]::new()
    $checkLines.Add("中心城区`tPython核对值(%)`tExcel公式值(%)`t差值") | Out-Null
    foreach ($district in $districtRows.Keys) {
        $property = $expected.PSObject.Properties[$district]
        $expectedValue = if ($null -eq $property) { $null } else { [double]$property.Value }
        $actualValue = [double]$finalSheet.Cells.Item($districtRows[$district], 52).Value2 * 100.0
        $difference = if ($null -eq $expectedValue) { [double]::NaN } else { $actualValue - $expectedValue }
        $checkLines.Add(
            "$district`t$([math]::Round($expectedValue, 6))`t$([math]::Round($actualValue, 6))`t$([math]::Round($difference, 9))"
        ) | Out-Null
        if ($null -ne $expectedValue -and [math]::Abs($difference) -gt 0.0001) {
            throw "噪声达标率核对失败：$district，Python=$expectedValue%，Excel=$actualValue%。"
        }
    }
    $checkLines | Set-Content -LiteralPath (Join-Path $runDir "噪声周表公式核对.tsv") -Encoding UTF8
    Write-Trace "Python与Excel核对通过，准备导出图片。"
    Export-RangePng $finalSheet "AY15:AZ20" (Join-Path $runDir "7_中心城区噪声达标率统计表.png") 4.0
    $workbook.Save()
    Write-Output "噪声周表模板已更新：$noiseOutput"
    Write-Output "噪声周表图片已生成：$(Join-Path $runDir '7_中心城区噪声达标率统计表.png')"
}
catch {
    Write-Trace "失败：$($_.Exception.Message)"
    Write-Trace "位置：$($_.InvocationInfo.PositionMessage)"
    Write-Trace "堆栈：$($_.ScriptStackTrace)"
    throw
}
finally {
    if ($null -ne $masterWorkbook) {
        try { $masterWorkbook.Close($true) } catch {}
    }
    if ($null -ne $airWorkbook) {
        try { $airWorkbook.Close($true) } catch {}
    }
    if ($null -ne $workbook) {
        try { $workbook.Close($true) } catch {}
    }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch {}
    }
    Release-ComObject $finalSheet
    Release-ComObject $rawSheet
    Release-ComObject $masterWorkbook
    Release-ComObject $airWorkbook
    Release-ComObject $workbook
    Release-ComObject $excel
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

# 日历图由主Excel更新进程退出后的独立WPS进程导出，避免两个COM宿主
# 共享窗口或剪贴板状态。这里仅把最终参数交给Python入口。
if ($env:JZH_WEEKLY_SKIP_AIR -ne "1") {
    if (
        [string]::IsNullOrWhiteSpace($script:CalendarExportWorksheetName) -or
        [string]::IsNullOrWhiteSpace($script:CalendarExportAddress)
    ) {
        throw "日历图WPS导出缺少工作表名称或区域地址。"
    }
    $calendarExportManifest = [ordered]@{
        workbook_path = $masterOutput
        worksheet_name = $script:CalendarExportWorksheetName
        address = $script:CalendarExportAddress
        output_path = Join-Path $runDir "1_PM2.5_O3日历图.png"
        scale = 4.0
    }
    $calendarExportManifestPath = Join-Path $runDir "日历图WPS导出.json"
    [IO.File]::WriteAllText(
        $calendarExportManifestPath,
        ($calendarExportManifest | ConvertTo-Json -Depth 3),
        [Text.UTF8Encoding]::new($false)
    )
    Write-Trace "主更新流程完成，已写出独立WPS日历图导出参数。"
}











