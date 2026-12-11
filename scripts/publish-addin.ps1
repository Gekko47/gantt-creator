#requires -Version 7
<#
.SYNOPSIS
    Publishes the AddIn and produces the packed XLL (W8 local/CI parity entry point).

.DESCRIPTION
    Single source of truth for the AddIn publish command shared by
    verify-quick.ps1, verify.ps1, and the GitHub CI
    'Publish AddIn (packed XLL artifact)' step. Inline `dotnet publish`
    in ci.yml is forbidden by scripts/ci-parity.Tests.ps1 (W8); this
    entry point is the replacement, so local and CI cannot drift.

    Before publishing, this clears Office processes that a previous
    Office-integration run left holding the packed XLL. ExcelDnaPack fails
    first with "Existing output .xll file ... could not be deleted.
    (Perhaps loaded in Excel?)", which fails the whole gate on a
    precondition the gate itself created. The sweep is keyed on the PID
    *and* the start time recorded in the previous run's owned-PID manifest,
    so a recycled PID or a user-owned Excel is never touched; anything not
    positively identified is skipped.

    R10.2: `-Version` stamps the same three version properties as
    build-release.ps1 (via scripts/release-version.ps1); `-OutputPath`
    passes `-p:PublishDir` with the trailing separator the SDK requires
    (a missing separator is added exactly once); `-DryRun` prints the
    resolved `dotnet publish` argument list to the pipeline and exits 0
    without the Office sweep and without invoking dotnet -- it is the
    test seam for the property mapping. `-SkipOfficeSweep` skips only
    the stale-process sweep (the determinism harness's local
    convenience). A malformed `-Version` exits 2. Without `-Version`
    and `-OutputPath` the command is unchanged.

    Exit 0 on clean; the dotnet exit code on failure; 2 on a bad version.
#>

[CmdletBinding()]
param(
    [string]$Configuration = 'Release',
    [string]$Version       = '',
    [string]$OutputPath    = '',
    [switch]$DryRun,
    [switch]$SkipOfficeSweep
)

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent $PSScriptRoot
Set-Location $repoRoot

. (Join-Path $PSScriptRoot 'release-version.ps1')

$dotnetArgs = @('publish', 'src/GanttCreator.AddIn/GanttCreator.AddIn.csproj', '-c', $Configuration, '--no-build')
if ($Version) {
    try {
        $releaseVersion = Get-ReleaseVersionProperties -Version $Version
    } catch {
        Write-Error $_.Exception.Message -ErrorAction Continue
        exit 2
    }
    $dotnetArgs += $releaseVersion.Properties
}
if ($OutputPath) {
    $dotnetArgs += "-p:PublishDir=$(Resolve-PublishDir -OutputPath $OutputPath)"
}

if ($DryRun) {
    Write-Output "dotnet $($dotnetArgs -join ' ')"
    exit 0
}

function Read-OwnedPidManifest {
    <#
    .SYNOPSIS
        Reads the fixture's owned-PID manifest into ProcessId -> StartTimeUtcTicks.
    .DESCRIPTION
        Each record is one complete JSON object on its own line, so every line is
        parsed independently. Parsing the whole file as one JSON document fails on
        concatenated objects, which silently emptied this signal.
    #>
    param([string]$Path)

    $result = @{}
    if (-not $Path -or -not (Test-Path -LiteralPath $Path)) { return $result }

    foreach ($line in @(Get-Content -LiteralPath $Path -ErrorAction SilentlyContinue)) {
        if (-not $line -or $line.Trim().Length -eq 0) { continue }
        try {
            $record = $line | ConvertFrom-Json -ErrorAction Stop
            if ($null -eq $record -or $null -eq $record.ProcessId) { continue }
            $result[[int]$record.ProcessId] = [long]$record.StartTimeUtcTicks
        } catch {
            # A single unreadable line must not discard the rest of the manifest.
            # It is a partial-record problem, not a run-fatal one: the process it
            # names simply loses its manifest ownership signal and is skipped.
            Write-Verbose "Skipping unparseable owned-PID manifest line: $($_.Exception.Message)"
        }
    }

    return $result
}

# Returns whether the manifest record still identifies the live process. A PID
# alone is not identity: Windows recycles process IDs, so a stale manifest entry
# can name an unrelated process. A record with no start time fails safe and is
# NOT owned.
function Test-ManifestProcessIdentity {
    param(
        [Parameter(Mandatory)][hashtable]$Manifest,
        [Parameter(Mandatory)][int]$ProcessId
    )

    if (-not $Manifest.ContainsKey($ProcessId)) { return $false }

    $recordedTicks = $Manifest[$ProcessId]
    if ($recordedTicks -le 0) { return $false }

    try {
        $live = Get-Process -Id $ProcessId -ErrorAction Stop
        $liveTicks = $live.StartTime.ToUniversalTime().Ticks
    } catch {
        return $false
    }

    return ($liveTicks -eq $recordedTicks)
}

$ownedPidsPath = Join-Path $PSScriptRoot '_artifacts\office-evidence\owned-office-pids.json'
$staleManifest = if ($SkipOfficeSweep) { @{} } else { Read-OwnedPidManifest $ownedPidsPath }
if ($staleManifest.Count -gt 0) {
    $cleared = 0
    foreach ($processId in @($staleManifest.Keys)) {
        if (-not (Test-ManifestProcessIdentity -Manifest $staleManifest -ProcessId $processId)) { continue }

        $process = Get-Process -Id $processId -ErrorAction SilentlyContinue
        if ($null -eq $process) { continue }
        if ($process.ProcessName -notin @('EXCEL', 'POWERPNT')) { continue }

        & taskkill /PID $processId /T /F 2>$null | Out-Null
        if ($LASTEXITCODE -eq 0) { $cleared++ }
    }

    if ($cleared -gt 0) {
        Write-Host "publish-addin: cleared $cleared harness-owned Office process(es) left by a previous run" -ForegroundColor Yellow
    }
}

dotnet @dotnetArgs
exit $LASTEXITCODE
