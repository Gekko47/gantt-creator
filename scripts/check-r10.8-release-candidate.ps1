#requires -Version 7
<#
.SYNOPSIS
    Validates the committed R10.8 release-candidate go/no-go record.

.DESCRIPTION
    Pins the agent-doable slice of R10.8: the record at
    docs/evidence/R10.8-release-candidate.md must carry the twelve
    checklist items exactly as the R10.8 work item fixes them, in order,
    each with a non-empty artifact reference and an observed result from
    the closed yes/no set, and it must keep the no-go decision, the human
    release-owner role, and the blocked clean-machine exit explicit.
    No tag is created or claimed by this check.

    Exit 0 when the record is complete; exit 2 naming every failure
    otherwise.
#>
[CmdletBinding()]
param(
    [string]$RecordPath
)

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($RecordPath)) {
    $RecordPath = Join-Path $repoRoot 'docs\evidence\R10.8-release-candidate.md'
}

$expectedItems = @(
    @{ Id = '1';  Title = 'Clean tree' }
    @{ Id = '2';  Title = 'Tag target' }
    @{ Id = '3';  Title = 'Version identity' }
    @{ Id = '4';  Title = 'Checksums' }
    @{ Id = '5';  Title = 'Signed artifact' }
    @{ Id = '6';  Title = 'Evidence catalog' }
    @{ Id = '7';  Title = 'Matrix coverage' }
    @{ Id = '8';  Title = 'SBOM and notices' }
    @{ Id = '9';  Title = 'Exploratory run' }
    @{ Id = '10'; Title = 'Known limitations' }
    @{ Id = '11'; Title = 'CI' }
    @{ Id = '12'; Title = 'Exit demonstration' }
)

$requiredMarkers = @(
    'Decision: no-go'
    'no tag has been created'
    'release-owner'
    'Gekko'
    'blocked on a clean Windows 11 machine'
    'OD1/L23'
    'v<semver>-rc.<n>'
    'R11.4'
    'Phase 10 is not marked closed'
)

$failures = New-Object System.Collections.Generic.List[string]

if (-not (Test-Path -LiteralPath $RecordPath)) {
    Write-Host "check-r10.8-release-candidate: record not found: $RecordPath"
    exit 2
}

$text = Get-Content -LiteralPath $RecordPath -Raw -Encoding utf8
$lines = $text -split "`r?`n"

$items = New-Object System.Collections.Generic.List[object]
foreach ($line in $lines) {
    if ($line -match '^\|\s*(\d+)\s+([^|]+?)\s*\|\s*([^|]*?)\s*\|\s*([^|]*?)\s*\|') {
        $items.Add([pscustomobject]@{
            Id       = $Matches[1]
            Title    = $Matches[2].Trim()
            Artifact = $Matches[3].Trim()
            Result   = $Matches[4].Trim()
        })
    }
}

if ($items.Count -ne $expectedItems.Count) {
    $failures.Add("expected $($expectedItems.Count) items (1-12), found $($items.Count)")
}

for ($i = 0; $i -lt [Math]::Min($items.Count, $expectedItems.Count); $i++) {
    $expected = $expectedItems[$i]
    $actual = $items[$i]
    if ($actual.Id -ne $expected.Id) {
        $failures.Add("item at position $($i + 1): expected $($expected.Id), found $($actual.Id)")
        continue
    }
    if ($actual.Title -ne $expected.Title) {
        $failures.Add("$($expected.Id): expected title '$($expected.Title)', found '$($actual.Title)'")
    }
    if ([string]::IsNullOrWhiteSpace($actual.Artifact)) {
        $failures.Add("$($expected.Id): artifact-reference cell is empty")
    }
    if ($actual.Result -ne 'yes' -and $actual.Result -ne 'no') {
        $failures.Add("$($expected.Id): observed result '$($actual.Result)' is not yes or no")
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
        Write-Host "check-r10.8-release-candidate: $failure"
    }
    exit 2
}

Write-Host "check-r10.8-release-candidate: OK ($($items.Count) items 1-12, no-go decision and blocked clean-machine exit recorded)."
exit 0
