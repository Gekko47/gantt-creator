#requires -Version 7
<#
.SYNOPSIS
    Release build with warnings-as-errors (W8 local/CI parity entry point).

.DESCRIPTION
    Single source of truth for the Release build command shared by
    verify-quick.ps1 step 9, verify.ps1 step 9, and the GitHub CI
    'Build Release (warnings as errors)' step. Inline `dotnet build` in
    ci.yml is forbidden by scripts/ci-parity.Tests.ps1 (W8); this entry
    point is the replacement, so local and CI cannot drift.

    R10.2: `-Version` stamps the release version identity (Version,
    FileVersion, InformationalVersion via scripts/release-version.ps1)
    and forces `-p:ContinuousIntegrationBuild=true` so the compiler
    normalises the source path map; that is the release harness's
    contract, not the everyday developer build. Without `-Version` the
    command is unchanged and keeps the Directory.Build.props `0.0.0`
    default. `-DryRun` prints the resolved `dotnet build` argument list
    to the pipeline and exits 0 without invoking dotnet; it is the test
    seam for the property mapping. A malformed `-Version` exits 2.

    `-OutputPath` passes `-p:ExcelDnaPublishPath` (trailing separator
    normalised exactly once). Measured 2026-12-11: Excel-DNA packs the
    XLL at BUILD time (ExcelDnaPack target, BeforeTargets=PostBuildEvent)
    into OutDir\publish\ by default, and a publish-time PublishDir does
    not relocate the packed XLL -- only ExcelDnaPublishPath at build
    time does. The determinism harness therefore passes the arm path to
    both this script and publish-addin.ps1.

    Exit 0 on clean; the dotnet exit code on failure; 2 on a bad version.
#>

[CmdletBinding()]
param(
    [string]$Solution      = 'GanttCreator.slnx',
    [string]$Configuration = 'Release',
    [string]$Version       = '',
    [string]$OutputPath    = '',
    [switch]$DryRun
)

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent $PSScriptRoot
Set-Location $repoRoot

. (Join-Path $PSScriptRoot 'release-version.ps1')

$dotnetArgs = @('build', $Solution, '-c', $Configuration, '--no-restore', '-warnaserror')
if ($Version) {
    try {
        $releaseVersion = Get-ReleaseVersionProperties -Version $Version
    } catch {
        Write-Error $_.Exception.Message -ErrorAction Continue
        exit 2
    }
    $dotnetArgs += $releaseVersion.Properties
    $dotnetArgs += '-p:ContinuousIntegrationBuild=true'
}
if ($OutputPath) {
    $dotnetArgs += "-p:ExcelDnaPublishPath=$(Resolve-PublishDir -OutputPath $OutputPath)"
}

if ($DryRun) {
    Write-Output "dotnet $($dotnetArgs -join ' ')"
    exit 0
}

dotnet @dotnetArgs
exit $LASTEXITCODE
