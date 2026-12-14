#requires -Version 7
<#
.SYNOPSIS
    Validates the committed R10.6 exploratory checklist.

.DESCRIPTION
    Pins the agent-doable slice of R10.6: the checklist at
    docs/evidence/R10.6-exploratory-checklist.md must carry the fifteen
    numbered cases (E1-E15) exactly as the R10.6 work item fixes them, in
    order, each with a non-empty action and expected observation, and it
    must keep the human role and the clean-PC exit demonstration owed explicit.
    The checklist records the owner-confirmed exploratory run complete
    and tested (2026-12-14); the Phase 10 exit demonstration replayed
    by a second human remains owed and is not claimed by this check.

    Exit 0 when the checklist is complete; exit 2 naming every failure
    otherwise.
#>
[CmdletBinding()]
param(
    [string]$ChecklistPath
)

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($ChecklistPath)) {
    $ChecklistPath = Join-Path $repoRoot 'docs\evidence\R10.6-exploratory-checklist.md'
}

$expectedCases = @(
    @{ Id = 'E1';  Title = 'First run' }
    @{ Id = 'E2';  Title = 'Authoring' }
    @{ Id = 'E3';  Title = 'Paste' }
    @{ Id = 'E4';  Title = 'Invalid input' }
    @{ Id = 'E5';  Title = 'Refresh' }
    @{ Id = 'E6';  Title = 'Columns' }
    @{ Id = 'E7';  Title = 'Hierarchy' }
    @{ Id = 'E8';  Title = 'Labels and style' }
    @{ Id = 'E9';  Title = 'Copy editable' }
    @{ Id = 'E10'; Title = 'Send to PowerPoint' }
    @{ Id = 'E11'; Title = 'PNG' }
    @{ Id = 'E12'; Title = 'Cancel' }
    @{ Id = 'E13'; Title = 'Save and reopen' }
    @{ Id = 'E14'; Title = 'Second chart' }
    @{ Id = 'E15'; Title = 'Install cycle' }
)

$requiredMarkers = @(
    'exploratory run complete and tested'
    'release-owner'
    'Gekko'
    'clean-PC exit demonstration owed'
    'R10.6-exploratory-run-'
    'must not be back-dated or fabricated'
)

$failures = New-Object System.Collections.Generic.List[string]

if (-not (Test-Path -LiteralPath $ChecklistPath)) {
    Write-Host "check-r10.6-exploratory-checklist: checklist not found: $ChecklistPath"
    exit 2
}

$text = Get-Content -LiteralPath $ChecklistPath -Raw -Encoding utf8
$lines = $text -split "`r?`n"

$cases = New-Object System.Collections.Generic.List[object]
foreach ($line in $lines) {
    if ($line -match '^\|\s*(E\d+)\s+([^|]+?)\s*\|\s*([^|]*?)\s*\|\s*([^|]*?)\s*\|') {
        $cases.Add([pscustomobject]@{
            Id       = $Matches[1]
            Title    = $Matches[2].Trim()
            Action   = $Matches[3].Trim()
            Expected = $Matches[4].Trim()
        })
    }
}

if ($cases.Count -ne $expectedCases.Count) {
    $failures.Add("expected $($expectedCases.Count) cases (E1-E15), found $($cases.Count)")
}

for ($i = 0; $i -lt [Math]::Min($cases.Count, $expectedCases.Count); $i++) {
    $expected = $expectedCases[$i]
    $actual = $cases[$i]
    if ($actual.Id -ne $expected.Id) {
        $failures.Add("case at position $($i + 1): expected $($expected.Id), found $($actual.Id)")
        continue
    }
    if ($actual.Title -ne $expected.Title) {
        $failures.Add("$($expected.Id): expected title '$($expected.Title)', found '$($actual.Title)'")
    }
    if ([string]::IsNullOrWhiteSpace($actual.Action)) {
        $failures.Add("$($expected.Id): action cell is empty")
    }
    if ([string]::IsNullOrWhiteSpace($actual.Expected)) {
        $failures.Add("$($expected.Id): expected-observation cell is empty")
    }
}

$normalizedText = $text -replace '\s+', ' '
foreach ($marker in $requiredMarkers) {
    if ($normalizedText.IndexOf($marker, [System.StringComparison]::OrdinalIgnoreCase) -lt 0) {
        $failures.Add("missing required marker: $marker")
    }
}

if ($failures.Count -gt 0) {
    foreach ($failure in $failures) {
        Write-Host "check-r10.6-exploratory-checklist: $failure"
    }
    exit 2
}

Write-Host "check-r10.6-exploratory-checklist: OK ($($cases.Count) cases E1-E15, exploratory run complete and tested recorded; clean-PC exit demonstration owed recorded)."
exit 0
