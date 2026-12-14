param(
    [Parameter(Mandatory = $true)]
    [string]$PayloadPath,
    [string]$RuntimeStatePath = "",
    [string]$RuntimeToken = ""
)

$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"

$xlScreen = 1
$xlPicture = -4147
$xlCalculationAutomatic = -4105
$xlCenter = -4108
$xlCalculationDone = 0
$xlLineStyleNone = -4142

if (-not ("NoiseExcelNativeMethods" -as [type])) {
    Add-Type @"
using System;
using System.Runtime.InteropServices;
public static class NoiseExcelNativeMethods {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
}
"@
}

$excelProcessId = 0

# [BEGINNER-GUIDE] 函数 Write-Phase
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
# ── 阶段日志、原生图表配色、计算等待和图片导出 ──
function Write-Phase {
    param([string]$Name)
    $script:phase = $Name
    Write-Output ("[阶段] {0} {1}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss.fff"), $Name)
    if (-not [string]::IsNullOrWhiteSpace($RuntimeStatePath)) {
        try {
            $state = [ordered]@{
                token = $RuntimeToken
                powershell_pid = [int]$PID
                excel_pid = [int]$script:excelProcessId
                phase = $Name
                updated_at = (Get-Date).ToString("o")
            }
            $json = $state | ConvertTo-Json -Compress
            [IO.File]::WriteAllText(
                $RuntimeStatePath,
                $json,
                (New-Object Text.UTF8Encoding($false))
            )
        }
        catch {
            Write-Output ("[阶段日志警告] 无法写入运行状态：{0}" -f $_.Exception.Message)
        }
    }
}

# [BEGINNER-GUIDE] 函数 Release-ComObject
# 用途：封装当前脚本中的一组相关 PowerShell 操作。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Release-ComObject {
    param([object]$Object)
    if ($null -ne $Object) {
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Object) } catch {}
    }
}

# [BEGINNER-GUIDE] 函数 Get-AnnualChartPalette
# 用途：读取或查找后续步骤需要的数据/对象。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Get-AnnualChartPalette {
    param([object]$Sheet)
    $charts = $Sheet.ChartObjects()
    $chartObject = $null
    $chart = $null
    $series = $null
    try {
        if ($charts.Count -lt 1) {
            throw "全年结果工作表缺少模板图表。"
        }
        $chartObject = $charts.Item(1)
        $chart = $chartObject.Chart
        $series = $chart.SeriesCollection(1)
        $otherColor = [int]$series.Format.Fill.ForeColor.RGB
        $provinceColor = $null
        $targetCityColor = $null
        for ($index = 1; $index -le 12; $index += 1) {
            $categoryCell = $Sheet.Cells.Item(4 + $index, 1)
            $point = $null
            try {
                $region = [string]$categoryCell.Value2
                if ($region -eq "全省" -or $region -eq "景德镇市") {
                    $point = $series.Points($index)
                    $color = [int]$point.Format.Fill.ForeColor.RGB
                    if ($region -eq "全省") {
                        $provinceColor = $color
                    }
                    else {
                        $targetCityColor = $color
                    }
                }
            }
            finally {
                Release-ComObject $point
                Release-ComObject $categoryCell
            }
        }
        if ($null -eq $provinceColor -or $null -eq $targetCityColor) {
            throw "模板图表中未找到全省或景德镇市的原始填充颜色。"
        }
        return [pscustomobject]@{
            Other = $otherColor
            Province = [int]$provinceColor
            TargetCity = [int]$targetCityColor
        }
    }
    finally {
        Release-ComObject $series
        Release-ComObject $chart
        Release-ComObject $chartObject
        Release-ComObject $charts
    }
}

# [BEGINNER-GUIDE] 函数 Set-Value
# 用途：更新工作簿、图表、对象或运行状态。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Set-Value {
    param([object]$Sheet, [int]$Row, [int]$Column, [object]$Value)
    $cell = $Sheet.Cells.Item($Row, $Column)
    try {
        if ($null -eq $Value -or [string]$Value -eq "") {
            [void]$cell.ClearContents()
        }
        elseif ($Value -is [datetime]) {
            $cell.Value2 = $Value.ToOADate()
        }
        elseif ($Value -is [string]) {
            [void]($cell.Value = [string]$Value)
        }
        elseif (
            $Value -is [decimal] -or
            $Value -is [double] -or
            $Value -is [single] -or
            $Value -is [int] -or
            $Value -is [long]
        ) {
            $cell.Value2 = [double]$Value
        }
        else {
            $cell.Value2 = $Value
        }
    }
    catch {
        $valueType = if ($null -eq $Value) { "null" } else { $Value.GetType().FullName }
        throw "写入单元格 R${Row}C${Column} 失败（类型 $valueType，值 $Value）：$($_.Exception.Message)"
    }
    finally { Release-ComObject $cell }
}

# [BEGINNER-GUIDE] 函数 Wait-ForCalculation
# 用途：封装当前脚本中的一组相关 PowerShell 操作。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Wait-ForCalculation {
    param([object]$Excel)
    $Excel.CalculateFullRebuild()
    $deadline = (Get-Date).AddMinutes(3)
    while ($Excel.CalculationState -ne $xlCalculationDone -and (Get-Date) -lt $deadline) {
        Start-Sleep -Milliseconds 250
    }
    if ($Excel.CalculationState -ne $xlCalculationDone) {
        throw "Excel 计算超过三分钟仍未完成。"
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
        [string]$OutputPath
    )
    $Sheet.Activate() | Out-Null
    $activeWindow = $null
    try {
        $activeWindow = $Excel.ActiveWindow
        $activeWindow.DisplayGridlines = $false
    }
    catch {}
    finally { Release-ComObject $activeWindow }
    $range = $Sheet.Range($Address)
    try {
        $range.Select() | Out-Null
        $lastError = $null
        for ($attempt = 1; $attempt -le 3; $attempt += 1) {
            $chartObjects = $null
            $temporaryChart = $null
            $temporaryChartInner = $null
            $shapes = $null
            $shape = $null
            try {
                if (Test-Path -LiteralPath $OutputPath) {
                    Remove-Item -LiteralPath $OutputPath -Force
                }
                $range.CopyPicture($xlScreen, $xlPicture) | Out-Null
                Start-Sleep -Milliseconds 800
                $scale = 2.5
                $width = [double]$range.Width * $scale
                $height = [double]$range.Height * $scale
                $chartObjects = $Sheet.ChartObjects()
                $temporaryChart = $chartObjects.Add(
                    [double]$range.Left,
                    [double]$range.Top,
                    $width,
                    $height
                )
                $temporaryChartInner = $temporaryChart.Chart
                # 临时图表只是图片导出容器，关闭其默认外框；粘贴内容自身的
                # 原有边框仍保留，避免最终 PNG 出现内外两层边框。
                $temporaryChartInner.ChartArea.Border.LineStyle = $xlLineStyleNone
                $temporaryChartInner.Paste() | Out-Null
                $shapes = $temporaryChartInner.Shapes
                $shape = $shapes.Item($shapes.Count)
                $shape.Left = 0
                $shape.Top = 0
                $shape.Width = $width
                $shape.Height = $height
                Start-Sleep -Milliseconds 800
                [void]$temporaryChartInner.Export($OutputPath, "PNG")
                $deadline = (Get-Date).AddSeconds(5)
                while ((Get-Date) -lt $deadline) {
                    if (
                        (Test-Path -LiteralPath $OutputPath) -and
                        (Get-Item -LiteralPath $OutputPath).Length -gt 0
                    ) {
                        return
                    }
                    Start-Sleep -Milliseconds 200
                }
                throw "Excel 返回成功，但图片文件没有落盘。"
            }
            catch {
                $lastError = $_.Exception.Message
                if ($attempt -lt 3) {
                    Start-Sleep -Seconds 1
                    try { $Sheet.Activate() | Out-Null } catch {}
                    try { $range.Select() | Out-Null } catch {}
                }
            }
            finally {
                if ($null -ne $temporaryChart) {
                    try { $temporaryChart.Delete() | Out-Null } catch {}
                }
                Release-ComObject $shape
                Release-ComObject $shapes
                Release-ComObject $temporaryChartInner
                Release-ComObject $temporaryChart
                Release-ComObject $chartObjects
            }
        }
        throw "Excel 连续3次无法导出图片：$OutputPath；最后错误：$lastError"
    }
    finally { Release-ComObject $range }
}

# [BEGINNER-GUIDE] 函数 Export-NativeChart
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Export-NativeChart {
    param([object]$Sheet, [string]$OutputPath)
    $charts = $Sheet.ChartObjects()
    $chartObject = $null
    $chart = $null
    try {
        $chartObject = $charts.Item(1)
        $chart = $chartObject.Chart
        $lastError = $null
        for ($attempt = 1; $attempt -le 3; $attempt += 1) {
            try {
                if (Test-Path -LiteralPath $OutputPath) {
                    Remove-Item -LiteralPath $OutputPath -Force
                }
                [void]$chart.Export($OutputPath, "PNG")
                $deadline = (Get-Date).AddSeconds(5)
                while ((Get-Date) -lt $deadline) {
                    if (
                        (Test-Path -LiteralPath $OutputPath) -and
                        (Get-Item -LiteralPath $OutputPath).Length -gt 0
                    ) {
                        return
                    }
                    Start-Sleep -Milliseconds 200
                }
                throw "Excel 返回成功，但图片文件没有落盘。"
            }
            catch {
                $lastError = $_.Exception.Message
                if ($attempt -lt 3) { Start-Sleep -Seconds 1 }
            }
        }
        throw "Excel 连续3次无法导出原生图表：$OutputPath；最后错误：$lastError"
    }
    finally {
        Release-ComObject $chart
        Release-ComObject $chartObject
        Release-ComObject $charts
    }
}

# [BEGINNER-GUIDE] 函数 Get-LastRow
# 用途：读取或查找后续步骤需要的数据/对象。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Get-LastRow {
    param([object]$Sheet)
    $rows = $null
    $cells = $null
    $lastCell = $null
    $endCell = $null
    try {
        $rows = $Sheet.Rows
        $cells = $Sheet.Cells
        $lastCell = $cells.Item($rows.Count, 1)
        $endCell = $lastCell.End(-4162)
        return [int]$endCell.Row
    }
    finally {
        Release-ComObject $endCell
        Release-ComObject $lastCell
        Release-ComObject $cells
        Release-ComObject $rows
    }
}

$excel = $null
$book = $null
$weekSheet = $null
$annualSheet = $null
$assessmentSheet = $null
$workbooks = $null
$worksheets = $null
    $phase = "初始化"
try {
    $payload = Get-Content -LiteralPath $PayloadPath -Raw -Encoding UTF8 | ConvertFrom-Json
    $workbookAlreadyExists = Test-Path -LiteralPath ([string]$payload.output_workbook)
    if (-not $workbookAlreadyExists) {
        Copy-Item -LiteralPath ([string]$payload.template) -Destination ([string]$payload.output_workbook)
    }

    $excel = New-Object -ComObject Excel.Application
    $nativeExcelPid = [uint32]0
    [void][NoiseExcelNativeMethods]::GetWindowThreadProcessId(
        [IntPtr]([int64]$excel.Hwnd),
        [ref]$nativeExcelPid
    )
    $excelProcessId = [int]$nativeExcelPid
    Write-Phase "Excel实例已启动（PID=$excelProcessId）"
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $true
    $workbooks = $excel.Workbooks
    $book = $workbooks.Open([string]$payload.output_workbook)
    Release-ComObject $workbooks
    $workbooks = $null
    $worksheets = $book.Worksheets
    $weekSheet = $worksheets.Item("噪声情况表（手动）")
    $annualSheet = $worksheets.Item("全年结果")
    $assessmentSheet = $worksheets.Item("考核余量统计")
    Release-ComObject $worksheets
    $worksheets = $null
    try { $excel.Calculation = $xlCalculationAutomatic } catch {}

    $phase = "写入一周站点夜间达标与声源表"
    # 1. 一周7站点夜间达标与声源表
    $statusColumns = @(4, 6, 8, 10, 12, 14, 16)
    $sourceColumns = @(5, 7, 9, 11, 13, 15, 17)
    $placeholderReferenceCell = $weekSheet.Cells.Item(6, 5)
    $placeholderReferenceFont = $null
    try {
        $placeholderReferenceFont = $placeholderReferenceCell.Font
        $placeholderFontName = [string]$placeholderReferenceFont.Name
    }
    finally {
        Release-ComObject $placeholderReferenceFont
        Release-ComObject $placeholderReferenceCell
    }
    for ($dayIndex = 0; $dayIndex -lt 7; $dayIndex += 1) {
        $row = 6 + $dayIndex
        $dayData = $payload.week.days[$dayIndex]
        Set-Value $weekSheet $row 2 ([datetime]::Parse([string]$dayData.date))
        Set-Value $weekSheet $row 3 ([string]$dayData.weekday)
        for ($siteIndex = 0; $siteIndex -lt 7; $siteIndex += 1) {
            $cell = $dayData.cells[$siteIndex]
            $statusValue = [string]$cell.status
            $confirmedSource = [string]$cell.source
            Set-Value $weekSheet $row $statusColumns[$siteIndex] $statusValue
            $sourceCell = $weekSheet.Cells.Item($row, $sourceColumns[$siteIndex])
            try {
                # 正式图1以固定周表/全年台账为人工声源唯一入口。
                # 每次出图均按“日期+站点”覆盖，避免旧日报工作簿残留过期声源。
                if ($statusValue -eq "达标") {
                    [void]($sourceCell.Value = "——")
                }
                elseif ($statusValue -eq "不达标") {
                    if ([string]::IsNullOrWhiteSpace($confirmedSource)) {
                        [void]$sourceCell.ClearContents()
                    }
                    else {
                        [void]($sourceCell.Value = [string]$confirmedSource)
                    }
                }
                else {
                    [void]$sourceCell.ClearContents()
                }
                # 保持声源列统一居中，不改变模板的其他版式。
                $sourceCell.HorizontalAlignment = $xlCenter
                $sourceCell.VerticalAlignment = $xlCenter
                $sourceCell.WrapText = $false
                $sourceCell.ShrinkToFit = $true
                if ($statusValue -eq "达标") {
                    # 仅统一占位符字体；真实声源继续保留原单元格字体。
                    $sourceCell.Font.Name = $placeholderFontName
                }
            }
            finally { Release-ComObject $sourceCell }
        }
    }
    for ($siteIndex = 0; $siteIndex -lt 7; $siteIndex += 1) {
        $rate = $payload.week.rates[$siteIndex]
        Set-Value $weekSheet 13 $statusColumns[$siteIndex] $rate
        $rateCell = $weekSheet.Cells.Item(13, $statusColumns[$siteIndex])
        $rateCell.NumberFormatLocal = "0.0%"
        Release-ComObject $rateCell
    }

    $phase = "写入全省功能区年累计夜间达标率"
    # 2. 全省功能区年累计夜间达标率
    # 在覆盖数据前读取模板原有颜色，模板更换后也能自动沿用新配色。
    $annualPalette = Get-AnnualChartPalette $annualSheet
    $annualClearRange = $annualSheet.Range("A5:V16")
    [void]$annualClearRange.ClearContents()
    Release-ComObject $annualClearRange
    for ($index = 0; $index -lt $payload.annual.rows.Count; $index += 1) {
        $row = 5 + $index
        $item = $payload.annual.rows[$index]
        for ($column = 1; $column -le 22; $column += 1) {
            Set-Value $annualSheet $row $column $item.values[$column - 1]
        }
        $rowRange = $annualSheet.Range("A${row}:V${row}")
        try {
            $rowRange.Interior.Pattern = -4142
            $rowRange.Font.Color = 0
            $rowRange.Font.Bold = $false
            if ([string]$item.region -eq "景德镇市") {
                $rowRange.Interior.Color = 65535
                $rowRange.Font.Color = 255
                $rowRange.Font.Bold = $true
            }
        }
        finally { Release-ComObject $rowRange }
    }
    $titleCell = $annualSheet.Range("B19")
    $titleCell.Value2 = "截至$([datetime]::Parse([string]$payload.cutoff).ToString('yyyy年M月d日'))累计达标率(%)"
    Release-ComObject $titleCell

    $charts = $annualSheet.ChartObjects()
    $annualChartObject = $charts.Item(1)
    $chart = $null
    $chartSourceRange = $null
    try {
        $chart = $annualChartObject.Chart
        $chartSourceRange = $annualSheet.Range("A4:A16,U4:U16")
        [void]$chart.SetSourceData($chartSourceRange)
        # 模板标题位于 B19:I19，图表内部标题原本为空。标题放回单元格，
        # 可完整保留模板的宋体16号、非加粗格式和上下间距。
        $chart.HasTitle = $true
        $chart.ChartTitle.Text = ""
        $series = $chart.SeriesCollection(1)
        try {
            for ($index = 1; $index -le $payload.annual.rows.Count; $index += 1) {
                $point = $series.Points($index)
                try {
                    $region = [string]$payload.annual.rows[$index - 1].region
                    if ($region -eq "景德镇市") {
                        $point.Format.Fill.ForeColor.RGB = $annualPalette.TargetCity
                    }
                    elseif ($region -eq "全省") {
                        $point.Format.Fill.ForeColor.RGB = $annualPalette.Province
                    }
                    else {
                        $point.Format.Fill.ForeColor.RGB = $annualPalette.Other
                    }
                }
                finally { Release-ComObject $point }
            }
        }
        finally { Release-ComObject $series }
    }
    finally {
        Release-ComObject $chartSourceRange
        Release-ComObject $chart
        Release-ComObject $annualChartObject
        Release-ComObject $charts
    }

    $phase = "写入噪声考核余量表"
    # 3. 本年已超标天数、上年后续超标天数及考核余量
    $assessmentClearRange = $assessmentSheet.Range("I6:Q13")
    try { [void]$assessmentClearRange.ClearContents() }
    finally { Release-ComObject $assessmentClearRange }
    for ($index = 0; $index -lt 7; $index += 1) {
        $rightRow = 6 + $index
        $item = $payload.assessment.rows[$index]

        Set-Value $assessmentSheet $rightRow 9 ([string]$item.site)
        Set-Value $assessmentSheet $rightRow 10 ([int]$item.invalid)
        Set-Value $assessmentSheet $rightRow 11 ([int]$item.failed)
        Set-Value $assessmentSheet $rightRow 12 ([int]$item.passed)
        Set-Value $assessmentSheet $rightRow 13 $item.rate
        Set-Value $assessmentSheet $rightRow 14 ([string]$item.target)
        Set-Value $assessmentSheet $rightRow 15 ([int]$item.remaining)
        Set-Value $assessmentSheet $rightRow 16 ([int]$item.historical_fail)
        Set-Value $assessmentSheet $rightRow 17 ([string]$item.completion)
    }
    $city = $payload.assessment.city
    Set-Value $assessmentSheet 13 9 "景德镇市"
    Set-Value $assessmentSheet 13 10 ([int]$city.invalid)
    Set-Value $assessmentSheet 13 11 ([int]$city.failed)
    Set-Value $assessmentSheet 13 12 ([int]$city.passed)
    Set-Value $assessmentSheet 13 13 $city.rate
    Set-Value $assessmentSheet 13 14 ([string]$city.target)
    Set-Value $assessmentSheet 13 15 ([int]$city.remaining)
    Set-Value $assessmentSheet 13 16 ([int]$city.historical_fail)
    Set-Value $assessmentSheet 13 17 ([string]$city.completion)
    $titleCell = $assessmentSheet.Cells.Item(4, 9)
    $titleCell.Value2 = "截至$([datetime]::Parse([string]$payload.cutoff).ToString('yyyy年M月d日'))噪声达标情况及考核余量"
    Release-ComObject $titleCell
    $historyHeader = $assessmentSheet.Cells.Item(5, 16)
    $historyHeader.Value = "$([datetime]::Parse([string]$payload.assessment.previous_cutoff).ToString('yyyy年M月d日'))`n以后超标天"
    Release-ComObject $historyHeader
    for ($row = 6; $row -le 13; $row += 1) {
        $rateCell = $assessmentSheet.Cells.Item($row, 13)
        $rateCell.NumberFormatLocal = "0.0%"
        Release-ComObject $rateCell
        $completionCell = $assessmentSheet.Cells.Item($row, 17)
        try {
            if ([string]$completionCell.Value2 -eq "完成") {
                $completionCell.Interior.Color = 5287936
            }
            else {
                $completionCell.Interior.Color = 65535
            }
        }
        finally { Release-ComObject $completionCell }
    }

    $phase = "核验噪声模板关键结果"
    for ($dayIndex = 0; $dayIndex -lt 7; $dayIndex += 1) {
        $row = 6 + $dayIndex
        for ($siteIndex = 0; $siteIndex -lt 7; $siteIndex += 1) {
            $expectedStatus = [string]$payload.week.days[$dayIndex].cells[$siteIndex].status
            $actualStatusCell = $weekSheet.Cells.Item($row, $statusColumns[$siteIndex])
            $actualSourceCell = $weekSheet.Cells.Item($row, $sourceColumns[$siteIndex])
            try {
                $actualStatus = [string]$actualStatusCell.Value2
                $actualSource = [string]$actualSourceCell.Value2
                $sourceIsValid = (
                    ($expectedStatus -eq "达标" -and $actualSource -eq "——") -or
                    ($expectedStatus -eq "不达标") -or
                    (
                        $expectedStatus -ne "达标" -and
                        $expectedStatus -ne "不达标" -and
                        [string]::IsNullOrEmpty($actualSource)
                    )
                )
                if ($actualStatus -ne $expectedStatus -or -not $sourceIsValid) {
                    throw "周表写入核验失败：第$($dayIndex + 1)天、第$($siteIndex + 1)站。"
                }
            }
            finally {
                Release-ComObject $actualSourceCell
                Release-ComObject $actualStatusCell
            }
        }
    }
    $cityNameCell = $assessmentSheet.Cells.Item(13, 9)
    $cityFailedCell = $assessmentSheet.Cells.Item(13, 11)
    try {
        if ([string]$cityNameCell.Value2 -ne "景德镇市") {
            throw "考核余量表城市汇总行写入失败。"
        }
        if ([int][double]$cityFailedCell.Value2 -ne [int]$city.failed) {
            throw "考核余量表全市不达标天数与计算载荷不一致。"
        }
    }
    finally {
        Release-ComObject $cityFailedCell
        Release-ComObject $cityNameCell
    }
    if ($payload.annual.rows.Count -le 0) {
        throw "全省功能区年累计结果为空。"
    }
    for ($index = 0; $index -lt $payload.annual.rows.Count; $index += 1) {
        $row = 5 + $index
        $expectedRegion = [string]$payload.annual.rows[$index].region
        $expectedNightRate = [double]$payload.annual.rows[$index].night_rate
        $actualRegionCell = $annualSheet.Cells.Item($row, 1)
        $actualRateCell = $annualSheet.Cells.Item($row, 21)
        try {
            $actualRegion = [string]$actualRegionCell.Value2
            $actualNightRate = [double]$actualRateCell.Value2
            if (
                $actualRegion -ne $expectedRegion -or
                [math]::Abs($actualNightRate - $expectedNightRate) -gt 0.000001
            ) {
                throw "全省功能区结果写入核验失败：第$($index + 1)行。"
            }
        }
        finally {
            Release-ComObject $actualRegionCell
            Release-ComObject $actualRateCell
        }
    }
    for ($index = 0; $index -lt 7; $index += 1) {
        $row = 6 + $index
        $item = $payload.assessment.rows[$index]
        $siteCell = $assessmentSheet.Cells.Item($row, 9)
        $failedCell = $assessmentSheet.Cells.Item($row, 11)
        $remainingCell = $assessmentSheet.Cells.Item($row, 15)
        try {
            if (
                [string]$siteCell.Value2 -ne [string]$item.site -or
                [int][double]$failedCell.Value2 -ne [int]$item.failed -or
                [int][double]$remainingCell.Value2 -ne [int]$item.remaining
            ) {
                throw "考核余量结果写入核验失败：第$($index + 1)站。"
            }
        }
        finally {
            Release-ComObject $siteCell
            Release-ComObject $failedCell
            Release-ComObject $remainingCell
        }
    }

    $phase = "同步两段审核日报原始数据"
    # 同步原始数据工作表，保留核查链路。
    foreach ($pair in @(
        @("2026年X月X日原始值（已经超标了多少）", [string]$payload.source_files.assessment_current, "本年混合口径（审核+原始）"),
        @("2025年X月X日后原始值（历史超标了多少）", [string]$payload.source_files.assessment_previous, "上年后续审核数据")
    )) {
        $targetSheet = $null
        $targetWorksheets = $null
        $sourceWorkbooks = $null
        $sourceBook = $null
        $sourceSheet = $null
        $sourceWorksheets = $null
        $targetClearRange = $null
        $sourceRange = $null
        $targetRange = $null
        try {
            $targetWorksheets = $book.Worksheets
            try {
                $targetSheet = $targetWorksheets.Item([string]$pair[0])
            }
            catch {
                # 首次生成后工作表会改成正式名称；功能2再次生成时复用它。
                $targetSheet = $targetWorksheets.Item([string]$pair[2])
            }
            Release-ComObject $targetWorksheets
            $lastTarget = Get-LastRow $targetSheet
            if ($lastTarget -ge 2) {
                $targetClearRange = $targetSheet.Range("A2:J${lastTarget}")
                [void]$targetClearRange.ClearContents()
                Release-ComObject $targetClearRange
                $targetClearRange = $null
            }
            # 12 月 31 日截止时上年后续段为空，保留标题并清掉模板中的旧明细。
            $sourcePath = [string]$pair[1]
            if ([string]::IsNullOrWhiteSpace($sourcePath)) {
                if ([string]$pair[2] -ne "上年后续审核数据" -or [string]$payload.cutoff -notmatch '-12-31$') {
                    throw "缺少业务材料：$($pair[2])"
                }
                $targetSheet.Name = [string]$pair[2]
                continue
            }
            $sourceWorkbooks = $excel.Workbooks
            $sourceBook = $sourceWorkbooks.Open($sourcePath, 0, $true)
            Release-ComObject $sourceWorkbooks
            $sourceWorkbooks = $null
            $sourceWorksheets = $sourceBook.Worksheets
            $sourceSheet = $sourceWorksheets.Item(1)
            Release-ComObject $sourceWorksheets
            $sourceWorksheets = $null
            $lastSource = Get-LastRow $sourceSheet
            $sourceRange = $sourceSheet.Range("A1:J${lastSource}")
            $targetRange = $targetSheet.Range("A1")
            $sourceRange.Copy($targetRange) | Out-Null
            $targetSheet.Name = [string]$pair[2]
        }
        finally {
            if ($null -ne $sourceBook) { $sourceBook.Close($false) }
            Release-ComObject $targetRange
            Release-ComObject $sourceRange
            Release-ComObject $targetClearRange
            Release-ComObject $sourceSheet
            Release-ComObject $sourceWorksheets
            Release-ComObject $sourceBook
            Release-ComObject $sourceWorkbooks
            Release-ComObject $targetWorksheets
            Release-ComObject $targetSheet
        }
    }

    $phase = "Excel完整重算并保存"
    Wait-ForCalculation $excel
    [void]$book.Save()
    Write-Phase "Workbook保存完成"

    $image1 = Join-Path ([string]$payload.output_dir) "图1_一周站点夜间达标及声源.png"
    $image2 = Join-Path ([string]$payload.output_dir) "图2_全省功能区夜间累计达标率.png"
    $image3 = Join-Path ([string]$payload.output_dir) "图3_噪声考核余量.png"
    $phase = "导出图1"
    Export-RangePicture $excel $weekSheet "B4:Q13" $image1
    $phase = "导出图2"
    Export-RangePicture $excel $annualSheet "B19:I36" $image2
    $phase = "导出图3"
    Export-RangePicture $excel $assessmentSheet "I4:Q13" $image3
    $phase = "核验三张图片"
    foreach ($imagePath in @($image1, $image2, $image3)) {
        if (
            -not (Test-Path -LiteralPath $imagePath) -or
            (Get-Item -LiteralPath $imagePath).Length -le 0
        ) {
            throw "图片不存在或为空：$imagePath"
        }
    }
}
catch {
    Write-Error ("处理阶段 [{0}] 失败：{1}" -f $phase, $_.Exception.Message)
    throw
}
finally {
    Write-Phase "COM对象释放开始"
    Release-ComObject $assessmentSheet
    $assessmentSheet = $null
    Release-ComObject $annualSheet
    $annualSheet = $null
    Release-ComObject $weekSheet
    $weekSheet = $null
    Release-ComObject $worksheets
    $worksheets = $null
    Release-ComObject $workbooks
    $workbooks = $null
    Write-Phase "COM子对象释放完成"

    if ($null -ne $book) {
        Write-Phase "Workbook.Close开始"
        try { $book.Close($true) }
        catch { Write-Output ("[收尾警告] Workbook.Close异常：{0}" -f $_.Exception.Message) }
        Write-Phase "Workbook.Close完成"
        Release-ComObject $book
        $book = $null
    }
    if ($null -ne $excel) {
        Write-Phase "Excel.Quit开始"
        try { $excel.Quit() }
        catch { Write-Output ("[收尾警告] Excel.Quit异常：{0}" -f $_.Exception.Message) }
        Write-Phase "Excel.Quit完成"
        Release-ComObject $excel
        $excel = $null
    }
    Write-Phase "COM对象释放完成"
    Write-Phase "GC开始"
    [GC]::Collect(0, [GCCollectionMode]::Optimized, $false)
    Write-Phase "GC完成（未等待终结器）"
    Write-Phase "PowerShell准备退出"
}
