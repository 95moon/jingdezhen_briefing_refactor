# [BEGINNER-GUIDE] 函数 Release-NativeChartComObject
# 用途：封装当前脚本中的一组相关 PowerShell 操作。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
# ── COM 对象释放、图表与区域图片导出。区分已打开对象和最终文件 ──
function Release-NativeChartComObject {
    param([object]$Object)
    if ($null -ne $Object -and [Runtime.InteropServices.Marshal]::IsComObject($Object)) {
        try {
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Object)
        }
        catch {
        }
    }
}

# [BEGINNER-GUIDE] 函数 Export-NativeChartObjectPng
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Export-NativeChartObjectPng {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Worksheet,

        [Parameter(Mandatory = $true)]
        [int]$ChartIndex,

        [Parameter(Mandatory = $true)]
        [string]$OutputPath
    )
    $chartObject = $null
    try {
        $Worksheet.Activate() | Out-Null
        $chartObjects = $Worksheet.ChartObjects()
        if ($chartObjects.Count -lt $ChartIndex) {
            throw "Worksheet $($Worksheet.Name) does not contain native chart #$ChartIndex."
        }
        $chartObject = $chartObjects.Item($ChartIndex)
        $chartObject.Activate() | Out-Null
        try { [void]$chartObject.Chart.Refresh() } catch {}
        Start-Sleep -Milliseconds 250
        if (Test-Path -LiteralPath $OutputPath) {
            Remove-Item -LiteralPath $OutputPath -Force
        }
        # WPS/KET can return False after writing a valid PNG, so validate the file.
        [void]$chartObject.Chart.Export($OutputPath, "PNG")
        Start-Sleep -Milliseconds 250
        if (
            -not (Test-Path -LiteralPath $OutputPath) -or
            (Get-Item -LiteralPath $OutputPath).Length -le 1000
        ) {
            throw "Native chart PNG export failed: $($Worksheet.Name)#$ChartIndex"
        }
        Write-Output "Native chart exported: $($Worksheet.Name)#$ChartIndex -> $OutputPath"
    }
    finally {
        Release-NativeChartComObject $chartObject
        Release-NativeChartComObject $chartObjects
    }
}

# [BEGINNER-GUIDE] 函数 Export-NativeChartsFromFinalWorkbook
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Export-NativeChartsFromFinalWorkbook {
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkbookPath,

        [Parameter(Mandatory = $true)]
        [object[]]$Jobs
    )
    if (-not (Test-Path -LiteralPath $WorkbookPath)) {
        throw "Final workbook was not found: $WorkbookPath"
    }
    $application = $null
    $workbook = $null
    try {
        try {
            # KET honors invertSolidFillFmt from the final workbook XML and keeps
            # the template's negative-fill color in the exported PNG.
            $application = New-Object -ComObject Ket.Application
        }
        catch {
            throw "WPS/KET is required to preserve the native negative-fill color: $($_.Exception.Message)"
        }
        $application.Visible = $false
        $application.DisplayAlerts = $false
        try { $application.AskToUpdateLinks = $false } catch {}
        try { $application.EnableEvents = $false } catch {}
        try { $application.ScreenUpdating = $true } catch {}
        try { $application.AutomationSecurity = 3 } catch {}
        try {
            $workbook = $application.Workbooks.Open($WorkbookPath, 0, $true)
        }
        catch {
            $workbook = $application.Workbooks.Open($WorkbookPath)
        }
        foreach ($job in $Jobs) {
            $worksheet = $null
            try {
                $worksheet = $workbook.Worksheets.Item([string]$job.WorksheetName)
                Export-NativeChartObjectPng `
                    -Worksheet $worksheet `
                    -ChartIndex ([int]$job.ChartIndex) `
                    -OutputPath ([string]$job.OutputPath)
            }
            finally {
                Release-NativeChartComObject $worksheet
            }
        }
    }
    finally {
        if ($null -ne $workbook) {
            try { $workbook.Close($false) } catch {}
        }
        if ($null -ne $application) {
            try { $application.Quit() } catch {}
        }
        Release-NativeChartComObject $workbook
        Release-NativeChartComObject $application
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}

# [BEGINNER-GUIDE] 函数 Export-NativeRangePicturePng
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Export-NativeRangePicturePng {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Worksheet,

        [Parameter(Mandatory = $true)]
        [string]$Address,

        [Parameter(Mandatory = $true)]
        [string]$OutputPath,

        [double]$Scale = 4.0
    )
    $sourceRange = $null
    $chartObjects = $null
    $chartObject = $null
    $chart = $null
    $picture = $null
    $application = $Worksheet.Application
    $wasVisible = [bool]$application.Visible
    try {
        $Worksheet.Activate() | Out-Null
        $sourceRange = $Worksheet.Range($Address)
        try {
            $sourceRange.CopyPicture(1, -4147)
        }
        catch {
            # WPS偶尔不能在完全隐藏的窗口中复制区域；仅在回退分支短暂显示。
            $application.Visible = $true
            Start-Sleep -Milliseconds 500
            $Worksheet.Activate() | Out-Null
            $sourceRange.Select() | Out-Null
            $sourceRange.CopyPicture(1, -4147)
        }
        Start-Sleep -Milliseconds 900

        $chartObjects = $Worksheet.ChartObjects()
        $chartObject = $chartObjects.Add($sourceRange.Left, $sourceRange.Top, `
            [math]::Max(420, $sourceRange.Width * $Scale), `
            [math]::Max(220, $sourceRange.Height * $Scale))
        $chart = $chartObject.Chart
        $chartObject.Activate() | Out-Null
        $chart.Paste() | Out-Null
        Start-Sleep -Milliseconds 700
        if ($chart.Shapes.Count -gt 0) {
            $picture = $chart.Shapes.Item(1)
            $picture.LockAspectRatio = 0
            $picture.Left = 0
            $picture.Top = 0
            $picture.Width = $chartObject.Width
            $picture.Height = $chartObject.Height
        }
        if (Test-Path -LiteralPath $OutputPath) {
            Remove-Item -LiteralPath $OutputPath -Force
        }
        # 与原生图表一致，WPS可能返回False但仍已正确写出PNG，按文件校验。
        [void]$chart.Export($OutputPath, "PNG")
        Start-Sleep -Milliseconds 250
        if (
            -not (Test-Path -LiteralPath $OutputPath) -or
            (Get-Item -LiteralPath $OutputPath).Length -le 1000
        ) {
            throw "WPS range PNG export failed: $($Worksheet.Name)!$Address"
        }
    }
    finally {
        if ($null -ne $chartObject) {
            try { $chartObject.Delete() } catch {}
        }
        try { $application.Visible = $wasVisible } catch {}
        Release-NativeChartComObject $picture
        Release-NativeChartComObject $chart
        Release-NativeChartComObject $chartObject
        Release-NativeChartComObject $chartObjects
        Release-NativeChartComObject $sourceRange
    }
}

# [BEGINNER-GUIDE] 函数 Export-NativeRangePicturePngFromFinalWorkbook
# 用途：把处理结果保存或导出到目标位置。
# 关键输入：；具体业务含义结合函数体中的 Excel、文件或进程操作理解。
# 阅读方法：先看 try/catch 和 COM 对象释放，再看函数最后返回或写出的结果。
function Export-NativeRangePicturePngFromFinalWorkbook {
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkbookPath,

        [Parameter(Mandatory = $true)]
        [string]$WorksheetName,

        [Parameter(Mandatory = $true)]
        [string]$Address,

        [Parameter(Mandatory = $true)]
        [string]$OutputPath,

        [double]$Scale = 4.0
    )
    if (-not (Test-Path -LiteralPath $WorkbookPath)) {
        throw "Final workbook was not found: $WorkbookPath"
    }
    $application = $null
    $workbook = $null
    $worksheet = $null
    $outputDirectory = [IO.Path]::GetDirectoryName($OutputPath)
    $temporaryPath = Join-Path $outputDirectory "WPS_日历图_暂存.png"
    try {
        try {
            $application = New-Object -ComObject Ket.Application
        }
        catch {
            throw "WPS/KET is required to export the calendar picture: $($_.Exception.Message)"
        }
        $application.Visible = $false
        $application.DisplayAlerts = $false
        try { $application.AskToUpdateLinks = $false } catch {}
        try { $application.EnableEvents = $false } catch {}
        try { $application.ScreenUpdating = $true } catch {}
        try { $application.AutomationSecurity = 3 } catch {}
        try {
            $workbook = $application.Workbooks.Open($WorkbookPath, 0, $true)
        }
        catch {
            $workbook = $application.Workbooks.Open($WorkbookPath)
        }
        $worksheet = $workbook.Worksheets.Item($WorksheetName)
        Export-NativeRangePicturePng `
            -Worksheet $worksheet `
            -Address $Address `
            -OutputPath $temporaryPath `
            -Scale $Scale
        Move-Item -LiteralPath $temporaryPath -Destination $OutputPath -Force
        Write-Output "WPS range picture exported: $WorksheetName!$Address -> $OutputPath"
    }
    finally {
        if (Test-Path -LiteralPath $temporaryPath) {
            Remove-Item -LiteralPath $temporaryPath -Force
        }
        if ($null -ne $workbook) {
            try { $workbook.Close($false) } catch {}
        }
        if ($null -ne $application) {
            try { $application.Quit() } catch {}
        }
        Release-NativeChartComObject $worksheet
        Release-NativeChartComObject $workbook
        Release-NativeChartComObject $application
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}
