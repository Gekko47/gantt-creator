#requires -Version 7
<#
.SYNOPSIS
    NuGet package vulnerability scan. CI entry point (W15).

.DESCRIPTION
    W15 moved this scan out of verify.ps1. `dotnet list package --vulnerable`
    reads advisory data from the configured NuGet sources, so it needs network
    access and can block for a machine that has none. The local branch-final
    gate is required to work offline; CI has network, so CI runs the scan and
    the local gate stays offline-capable.

    `dotnet list` exits 0 whether or not it finds a vulnerability, so the exit
    code alone cannot enforce anything. With -FailOnVulnerability the script
    reads the report and exits 2 when any project reports a vulnerable package;
    without it the script stays informational and exits 0 on a completed scan.
    Either way the dotnet exit code propagates when the command itself failed.

    Exit codes: 0 scan completed and clean (or informational mode); 2 at least
    one vulnerable package was reported; the dotnet exit code when the command
    itself failed.
#>

[CmdletBinding()]
param(
    [string]$Solution = 'GanttCreator.slnx',

    [switch]$FailOnVulnerability,

    # The report to read instead of running dotnet. The positive test feeds a
    # captured vulnerable report through this; production leaves it unset.
    [string[]]$Report
)

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent $PSScriptRoot
Set-Location $repoRoot

if ($null -eq $Report)
{
    $report = dotnet list $Solution package --vulnerable --include-transitive
    $dotnetExit = $LASTEXITCODE
}
else
{
    $report = $Report
    $dotnetExit = 0
}

$report | ForEach-Object { Write-Host $_ }

if ($dotnetExit -ne 0)
{
    Write-Error "dotnet list package --vulnerable failed with exit code $dotnetExit."
    exit $dotnetExit
}

# The header row of the table is the only place these words appear together, so
# a data row is any line that names a package and carries a severity. A line with
# no severity column value is a header or a project heading, not a finding.
$vulnerable = @(
    $report |
        Where-Object { $_ -match '^\s*>\s+\S' -and $_ -notmatch '(?i)severity' } |
        Where-Object { $_ -match '(?i)\b(critical|high|moderate|low)\b' }
)

if ($vulnerable.Count -gt 0)
{
    Write-Warning "Vulnerable package(s) reported: $($vulnerable.Count)."
    if ($FailOnVulnerability)
    {
        exit 2
    }
}

exit 0
