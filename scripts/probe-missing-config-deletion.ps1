<#
.SYNOPSIS
Measures whether the installed Excel permits deleting a VeryHidden configuration
worksheet, which decides whether the R9.3 `MissingConfig` live case is constructible.

.DESCRIPTION
The R9.3 fixture matrix has a `MissingConfig` row: the configuration sheet is deleted
and Fix must refuse with zero mutations. Live Excel refuses to delete the last visible
worksheet, but a VeryHidden worksheet may or may not be deletable. This disposable probe
creates a workbook shaped like an initialised one - one visible sheet named `Gantt Data`
plus one VeryHidden `_GanttCreatorConfig` - and measures both deletions:

- deleting `_GanttCreatorConfig` (the case the matrix needs);
- deleting the last visible sheet (the control, which must be refused).

It prints one JSON object with the Excel version/build, both outcomes, and the HRESULT
of each failure formatted as `0xXXXXXXXX`. Record the JSON in the R9.3 work item. The
probe never saves a workbook and never touches customer data.

.PARAMETER OutputPath
Optional file path that also receives the JSON. The console always receives it.

.EXAMPLE
pwsh -NoProfile -File scripts/probe-missing-config-deletion.ps1
#>
[CmdletBinding()]
param(
    [string]$OutputPath
)

$ErrorActionPreference = 'Stop'

$excel = $null
$workbook = $null
$result = [ordered]@{
    excelVersion = ''
    excelBuild = ''
    configDeleted = $false
    configHresult = ''
    configMessage = ''
    visibleDeleteRefused = $false
    visibleHresult = ''
    visibleMessage = ''
}

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $result.excelVersion = [string]$excel.Version
    $result.excelBuild = [string]$excel.Build

    $workbook = $excel.Workbooks.Add()
    while ($workbook.Worksheets.Count -gt 1) {
        $workbook.Worksheets.Item($workbook.Worksheets.Count).Delete()
    }

    $gantt = $workbook.Worksheets.Item(1)
    $gantt.Name = 'Gantt Data'

    $config = $workbook.Worksheets.Add(
        [System.Reflection.Missing]::Value,
        $gantt,
        [System.Reflection.Missing]::Value,
        [System.Reflection.Missing]::Value)
    $config.Name = '_GanttCreatorConfig'
    # xlSheetVeryHidden
    $config.Visible = -1

    try {
        $config.Delete()
        $result.configDeleted = $true
    }
    catch {
        $failure = $_.Exception
        $result.configHresult = '0x{0:X8}' -f $failure.HResult
        $result.configMessage = $failure.Message
    }

    $visible = $workbook.Worksheets.Item(1)
    try {
        $visible.Delete()
    }
    catch {
        $failure = $_.Exception
        $result.visibleDeleteRefused = $true
        $result.visibleHresult = '0x{0:X8}' -f $failure.HResult
        $result.visibleMessage = $failure.Message
    }
}
finally {
    if ($null -ne $workbook) {
        $workbook.Close($false)
    }

    if ($null -ne $excel) {
        $excel.Quit()
    }

    foreach ($proxy in @($workbook, $excel)) {
        if ($null -ne $proxy) {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($proxy)
        }
    }
}

$json = $result | ConvertTo-Json -Compress
Write-Output $json
if ($OutputPath) {
    Set-Content -LiteralPath $OutputPath -Value $json -Encoding utf8NoBOM
}
