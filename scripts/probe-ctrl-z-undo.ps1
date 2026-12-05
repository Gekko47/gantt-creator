#Requires -Version 7.0
<#
.SYNOPSIS
    Spike for plan §8: does Application.OnUndo reach the add-in's XLL macro?

.DESCRIPTION
    Answers three questions before any production code registers OnUndo:
      Q1. Does Excel accept OnUndo("Undo Gantt paste", "GanttCreatorUndoPaste") without throwing?
      Q2. Does Application.Run resolve the XLL macro name directly?
      Q3. Does Application.Undo invoke the macro, proved by the add-in's own technical record?

    The probe owns no add-in state. It registers the packed XLL into a scratch Excel instance,
    measures, closes without saving, and writes no evidence file unless -OutputPath is given.
    This is the gate for the optional Ctrl+Z route, not a unit test.
#>

param(
    [string] $XllPath = '',
    [string] $OutputPath = '',
    [string] $LogPath = ''
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$procedureName = 'GanttCreatorUndoPaste'

if ([string]::IsNullOrWhiteSpace($XllPath)) {
    $XllPath = Join-Path $PSScriptRoot '../src/GanttCreator.AddIn/bin/Release/net10.0-windows/publish/GanttCreator.AddIn-AddIn64-packed.xll'
}
if ([string]::IsNullOrWhiteSpace($LogPath)) {
    $LogPath = Join-Path $env:LOCALAPPDATA 'GanttCreator/logs/gantt-creator-addin.log'
}
if (-not (Test-Path -LiteralPath $XllPath)) {
    throw "Add-in not found: $XllPath. Run scripts/build-release.ps1 or dotnet build -c Release first."
}

$logLengthBefore = if (Test-Path -LiteralPath $LogPath) { (Get-Item -LiteralPath $LogPath).Length } else { 0 }

$excel = $null
$workbook = $null
$result = [ordered]@{
    XllPath        = $XllPath
    ProcedureName  = $procedureName
    RegisterXll      = $null
    OnUndoAccepted   = $null
    OnUndoError      = ''
    RunResolved      = $null
    RunForm          = ''
    RunError         = ''
    QualifiedResolved = $null
    QualifiedForm    = ''
    QualifiedError   = ''
    UndoInvoked      = $null
    UndoError        = ''
}

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    try {
        $null = $excel.RegisterXLL($XllPath)
        $result.RegisterXll = $true
    }
    catch {
        $result.RegisterXll = $false
        $result.OnUndoError = "RegisterXLL failed: $($_.Exception.Message)"
        throw
    }

    $workbook = $excel.Workbooks.Add()
    $sheet = $workbook.Worksheets.Item(1)

    # Q1 and Q2 need only the registration and the name.
    try {
        $excel.OnUndo('Undo Gantt paste', $procedureName)
        $result.OnUndoAccepted = $true
    }
    catch {
        $result.OnUndoAccepted = $false
        $result.OnUndoError = $_.Exception.Message
    }

    # Q2: an XLL procedure may only be addressable in its qualified form. Both forms are measured,
    # because the answer decides what any future OnUndo registration would have to name.
    try {
        $excel.Run($procedureName)
        $result.RunResolved = $true
        $result.RunForm = 'bare'
    }
    catch {
        $result.RunResolved = $false
        $result.RunError = $_.Exception.Message
    }

    $qualified = "'" + $XllPath + "'!" + $procedureName
    try {
        $excel.Run($qualified)
        $result.QualifiedResolved = $true
        $result.QualifiedForm = $qualified
    }
    catch {
        $result.QualifiedResolved = $false
        $result.QualifiedError = $_.Exception.Message
    }

    # Q3: an undoable action has to exist before Undo() has anything to reverse. With OnUndo
    # registered, Excel runs the named macro instead of its own undo. The registration names the
    # form that Q2 proved resolvable.
    $undoTarget = if ($result.QualifiedResolved) { $qualified } else { $procedureName }
    $sheet.Range('A1').Value2 = 'ctrl-z spike'
    try {
        $excel.OnUndo('Undo Gantt paste', $undoTarget)
        $excel.Undo()
        $result.UndoInvoked = $true
        $result.UndoError = "registered as $undoTarget"
    }
    catch {
        $result.UndoInvoked = $false
        $result.UndoError = $_.Exception.Message
    }
}
finally {
    if ($null -ne $workbook) {
        $workbook.Close($false)
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook)
    }
    if ($null -ne $excel) {
        $excel.Quit()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

# Q3 is only proved by the add-in's own record: OnUndo accepting a name does not prove Excel
# called it.
$invocationRecorded = $false
if (Test-Path -LiteralPath $LogPath) {
    $stream = [System.IO.File]::Open($LogPath, 'Open', 'Read', 'ReadWrite')
    try {
        $null = $stream.Seek($logLengthBefore, 'Begin')
        $reader = New-Object System.IO.StreamReader($stream)
        $tail = $reader.ReadToEnd()
        $reader.Dispose()
    }
    finally {
        $stream.Dispose()
    }
    $invocationRecorded = $tail -match 'gantt\.undo\.ctrlz invoked=true'
}

$result.InvocationRecorded = $invocationRecorded
$resolvable = $result.RunResolved -or $result.QualifiedResolved
$result.Verdict = if ($result.OnUndoAccepted -and $resolvable -and $invocationRecorded) {
    'PASS: OnUndo resolves the XLL macro and Ctrl+Z invokes it.'
}
else {
    'FAIL: do not register OnUndo in production; the ribbon Undo paste remains the only route.'
}

$json = $result | ConvertTo-Json -Depth 3
if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
    Set-Content -LiteralPath $OutputPath -Value $json -Encoding utf8
}
$json
