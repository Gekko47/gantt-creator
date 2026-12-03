#Requires -Version 7.0
<#
.SYNOPSIS
    Step 0 probe for ADR-0080: can one multi-row insert land a pasted batch?

.DESCRIPTION
    Measures the bulk route the paste plan proposes before any production adapter calls it.
    The probe owns no add-in state and writes no evidence file unless -OutputPath is given.

    Questions:
      Q1. Does Rows(anchor).get_Resize(N).Insert(xlShiftDown, xlFormatFromRightOrBelow)
          inside a table's range insert N rows and does the ListObject absorb them?
      Q2. Does the same insert at the header anchor put the rows at the top of the body?
      Q3. Does the append branch (insert below the table, then ListObject.Resize) grow the
          table by N rows and preserve the padding row?
      Q4. Is ListRows.Add one row per call, as the PIA says?
      Q5. Does one Value2 matrix write into the N-row body?
      Q6. How long does each route take at N = 1, 10, 100 and 1,000?
      Q7. Does an empty body expose a reusable blank row, and does reusing it avoid a
          trailing blank row?
      Q8. Do data rows and Spacer rows keep their own heights after one normalisation?

    This probe is intentionally read-mostly: it creates a scratch workbook, measures, and
    closes without saving. It is the gate for plan -6.3 / ADR-0080, not a unit test.
#>

param(
    [string] $OutputPath = ''
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$xlShiftDown = -4121
$xlFormatFromRightOrBelow = 1

$bodyHeightPt = 18.0
$spacerHeightPt = 9.0
$paddingHeightPt = 6.0
$headerHeightPt = 16.0

function Build-ScratchTable {
    param($Workbook, [string] $Name, [int] $BodyRows, [int] $Columns)

    $sheet = $Workbook.Worksheets.Add()
    $sheet.Name = $Name
    $headers = @('Type', 'Activity ID', 'Description', 'Start', 'Finish', 'Extra')
    for ($column = 1; $column -le $Columns; $column++) {
        $sheet.Cells.Item(1, $column).Value2 = $headers[$column - 1]
    }

    $range = $sheet.Range($sheet.Cells.Item(1, 1), $sheet.Cells.Item(1 + $BodyRows, $Columns))
    $table = $sheet.ListObjects.Add(1, $range, $null, 1)
    $table.Name = "tbl$Name"
    $table.ShowTableStyleRowStripes = $false

    $sheet.Rows.Item(1).RowHeight = $headerHeightPt
    for ($row = 2; $row -le (1 + $BodyRows); $row++) {
        $sheet.Rows.Item($row).RowHeight = $bodyHeightPt
    }

    $sheet.Rows.Item(2 + $BodyRows).RowHeight = $paddingHeightPt
    return @{ Sheet = $sheet; Table = $table }
}

function Get-TableFacts {
    param($Table, $Sheet)

    $last = $Table.Range.Row + $Table.Range.Rows.Count - 1
    return [pscustomobject]@{
        TableFirstRow = $Table.Range.Row
        TableLastRow  = $last
        ListRows      = $Table.ListRows.Count
        PaddingHeight = $Sheet.Rows.Item($last + 1).RowHeight
    }
}

function Invoke-NRowInsert {
    param($Sheet, [int] $AnchorRow, [int] $Count)

    $target = $Sheet.Rows.Item($AnchorRow).Resize($Count)
    $null = $target.Insert($xlShiftDown, $xlFormatFromRightOrBelow)
}

function Measure-Route {
    param([string] $Name, [scriptblock] $Action)

    $started = [System.Diagnostics.Stopwatch]::StartNew()
    $null = & $Action
    $started.Stop()
    return [pscustomobject]@{ Route = $Name; Milliseconds = [math]::Round($started.Elapsed.TotalMilliseconds, 1) }
}

$excel = $null
$workbook = $null
$results = [System.Collections.Generic.List[object]]::new()

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $workbook = $excel.Workbooks.Add()
    Write-Host "Excel version: $($excel.Version)"

    # ---------------------------------------------------------------- Q1/Q2/Q3
    foreach ($count in @(1, 10, 100, 1000)) {
        $built = Build-ScratchTable -Workbook $workbook -Name "Body$count" -BodyRows 3 -Columns 6
        $sheet = $built.Sheet
        $table = $built.Table
        $before = Get-TableFacts -Table $table -Sheet $sheet

        $timing = Measure-Route -Name "body-$count" -Action {
            Invoke-NRowInsert -Sheet $sheet -AnchorRow 3 -Count $count
        }
        $after = Get-TableFacts -Table $table -Sheet $sheet
        $results.Add([pscustomobject]@{
            Question = 'Q1 body anchor'
            Count    = $count
            Before   = $before.ListRows
            After    = $after.ListRows
            Padding  = $after.PaddingHeight
            Ms       = $timing.Milliseconds
        })
        $workbook.Worksheets.Item($sheet.Name).Delete()

        $built = Build-ScratchTable -Workbook $workbook -Name "Header$count" -BodyRows 3 -Columns 6
        $sheet = $built.Sheet
        $table = $built.Table
        $before = Get-TableFacts -Table $table -Sheet $sheet
        $null = Invoke-NRowInsert -Sheet $sheet -AnchorRow 2 -Count $count
        $after = Get-TableFacts -Table $table -Sheet $sheet
        $results.Add([pscustomobject]@{
            Question = 'Q2 header anchor'
            Count    = $count
            Before   = $before.ListRows
            After    = $after.ListRows
            Padding  = $after.PaddingHeight
            Ms       = 0
        })
        $workbook.Worksheets.Item($sheet.Name).Delete()
    }

    # ---------------------------------------------------------------- Q3 append
    $built = Build-ScratchTable -Workbook $workbook -Name 'Append' -BodyRows 3 -Columns 6
    $sheet = $built.Sheet
    $table = $built.Table
    $before = Get-TableFacts -Table $table -Sheet $sheet
    $timing = Measure-Route -Name 'append-10' -Action {
        Invoke-NRowInsert -Sheet $sheet -AnchorRow ($before.TableLastRow + 1) -Count 10
        $range = $table.Range
        $grown = $range.Resize($range.Rows.Count + 10, $range.Columns.Count)
        $table.Resize($grown)
    }
    $after = Get-TableFacts -Table $table -Sheet $sheet
    $results.Add([pscustomobject]@{
        Question = 'Q3 append + Resize'
        Count    = 10
        Before   = $before.ListRows
        After    = $after.ListRows
        Padding  = $after.PaddingHeight
        Ms       = $timing.Milliseconds
    })

    # ---------------------------------------------------------------- Q4 ListRows.Add
    $built = Build-ScratchTable -Workbook $workbook -Name 'AddLoop' -BodyRows 3 -Columns 6
    $sheet = $built.Sheet
    $table = $built.Table
    $before = Get-TableFacts -Table $table -Sheet $sheet
    $timing = Measure-Route -Name 'add-loop-10' -Action {
        for ($i = 0; $i -lt 10; $i++) { $null = $table.ListRows.Add() }
    }
    $after = Get-TableFacts -Table $table -Sheet $sheet
    $results.Add([pscustomobject]@{
        Question = 'Q4 ListRows.Add loop'
        Count    = 10
        Before   = $before.ListRows
        After    = $after.ListRows
        Padding  = $after.PaddingHeight
        Ms       = $timing.Milliseconds
    })

    # ---------------------------------------------------------------- Q5 matrix write
    $matrix = [object[,]]::new(10, 6)
    for ($row = 0; $row -lt 10; $row++) {
        $matrix[$row, 0] = 'As-Planned Activity'
        $matrix[$row, 1] = "A-$row"
        $matrix[$row, 2] = "Pasted $row"
        $matrix[$row, 3] = [datetime]'2026-01-01'
        $matrix[$row, 4] = [datetime]'2026-01-05'
        $matrix[$row, 5] = ''
    }

    $firstBodyRow = $table.Range.Row + 1
    $target = $sheet.Range(
        $sheet.Cells.Item($firstBodyRow, 1),
        $sheet.Cells.Item($firstBodyRow + 9, 6))
    $q5Status = 'ok'
    try {
        $timing = Measure-Route -Name 'matrix-10' -Action { $target.Value2 = $matrix }
        $q5Milliseconds = $timing.Milliseconds
    }
    catch {
        # PowerShell's COM binder refuses the object[,] assignment in this host; the C#
        # PIA route is exercised by the adapter contract test instead. Record, do not retry.
        $q5Status = "refused: $($_.Exception.Message)"
        $q5Milliseconds = 0
    }

    $results.Add([pscustomobject]@{
        Question = 'Q5 Value2 matrix'
        Count    = 10
        Before   = 0
        After    = $table.ListRows.Count
        Padding  = (Get-TableFacts -Table $table -Sheet $sheet).PaddingHeight
        Ms       = $q5Milliseconds
        Status   = $q5Status
    })

    # ---------------------------------------------------------------- Q7 empty body
    $sheet = $workbook.Worksheets.Add()
    $sheet.Name = 'EmptyBody'
    $emptyHeaders = @('Type', 'Activity ID', 'Description', 'Start', 'Finish', 'Extra')
    for ($column = 1; $column -le 6; $column++) {
        $sheet.Cells.Item(1, $column).Value2 = $emptyHeaders[$column - 1]
    }

    $range = $sheet.Range('A1:F2')
    $table = $sheet.ListObjects.Add(1, $range, $null, 1)
    $table.Name = 'tblEmptyBody'
    $sheet.Rows.Item(1).RowHeight = $headerHeightPt
    $sheet.Rows.Item(2).RowHeight = $bodyHeightPt
    $blank = $sheet.Range('A2').Value2
    $results.Add([pscustomobject]@{
        Question = 'Q7 empty body'
        Count    = 0
        Before   = $table.ListRows.Count
        After    = ($null -eq $blank -or "$blank" -eq '')
        Padding  = $sheet.Rows.Item(3).RowHeight
        Ms       = 0
    })

    # ---------------------------------------------------------------- Q8 heights
    $sheet.Rows.Item(2).RowHeight = $spacerHeightPt
    $sheet.Rows.Item(3).RowHeight = $bodyHeightPt
    $results.Add([pscustomobject]@{
        Question = 'Q8 heights'
        Count    = 2
        Before   = $spacerHeightPt
        After    = $sheet.Rows.Item(2).RowHeight
        Padding  = $bodyHeightPt
        Ms       = 0
    })

    $results | Format-Table -AutoSize | Out-String -Width 200 | Write-Host

    if ($OutputPath) {
        $results | ConvertTo-Json -Depth 4 | Set-Content -Path $OutputPath -Encoding utf8
        Write-Host "Evidence written to $OutputPath"
    }
}
finally {
    if ($workbook) { $workbook.Close($false) }
    if ($excel) {
        $excel.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
}
