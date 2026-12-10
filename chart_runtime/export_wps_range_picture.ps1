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

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$OutputEncoding = [System.Text.UTF8Encoding]::new($false)
. (Join-Path $PSScriptRoot "native_chart_export.ps1")

Export-NativeRangePicturePngFromFinalWorkbook `
    -WorkbookPath $WorkbookPath `
    -WorksheetName $WorksheetName `
    -Address $Address `
    -OutputPath $OutputPath `
    -Scale $Scale
