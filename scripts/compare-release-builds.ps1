#requires -Version 7
<#
.SYNOPSIS
    R10.2 determinism harness: two clean Release builds, compared by hash.

.DESCRIPTION
    Performs, in order (R10.2 work item):

    1. Tree check -- `git status --short` must be empty; exit 2 otherwise.
       The harness runs only on a committed tree, because uncommitted
       source changes make the two builds incomparable by definition.
    2. Version check -- `-Version` must match
       `^\d+\.\d+\.\d+(-[0-9A-Za-z.-]+)?$` and must not be `0.0.0`
       (the Directory.Build.props default must never ship); exit 3
       otherwise.
    3. Arm A -- remove `src/**/bin` and `src/**/obj`, locked restore,
       then build-release.ps1 and publish-addin.ps1 into `<Root>/arm-a`.
    4. Arm B -- the same clean, restore and build/publish into
       `<Root>/arm-b`.
    5. Hashes -- SHA-256 of the shipped set in each arm, sorted by
       relative path ordinal. The shipped set is the `shipped` list in
       `docs/evidence/R10.7-approved-inventory.json` when that file
       exists; until R10.7 lands it, the v1 fallback is exactly
       `GanttCreator.AddIn-AddIn64-packed.xll`.
    6. Comparison -- a path present in one arm only, or a differing hash,
       is a variance. An exact-path allowlist entry
       (`-AllowedVariancePath`, default the committed
       `docs/evidence/R10.2-variance-allowlist.json`; a missing file is
       an empty list) records the variance as allowed; any other
       variance is printed with both hashes and exits 4. A malformed
       allowlist exits 2.
    7. Manifest -- on pass only, `checksums.sha256` and `version.json`
       are written from arm A to the `release-manifest` directory beside
       `-Root` (at the default root: `scripts/_artifacts/release-manifest/`)
       via write-checksum-manifest.ps1; `variance.txt` beside the arms
       lists every compared path, both hashes, and its
       match/allowed/denied state. A failed comparison publishes no
       manifest.

    `-SkipBuild` with `-ArmAPath`/`-ArmBPath` is the fixture seam for
    the Pester suite: it skips steps 1, 3 and 4 and hashes every file
    under the two fixture trees. It is never a release path.

    Measured 2026-12-11: with warm MSBuild nodes reused across
    invocations carrying different global-property sets, one project
    per arm (alternating AddIn/Raster) was evaluated without the
    ContinuousIntegrationBuild path map, so its PDB path, MVID and PE
    timestamp varied while Core/Office stayed identical. The harness
    therefore shuts the build servers down once before arm A and
    invokes build-release.ps1 / publish-addin.ps1 as fresh
    `pwsh -File` subprocesses (the verify-quick.ps1 invocation shape),
    so both arms evaluate under identical property sets on clean
    nodes. With that discipline the managed DLLs were byte-identical
    across arms in the measurement run.

    The harness never downloads anything and adds no dependency.

    Exit 0 on pass; 2 dirty tree / malformed allowlist / bad fixture
    arguments; 3 bad version; 4 unlisted variance; otherwise the first
    failing dotnet exit code.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Version,
    [string]$Configuration       = 'Release',
    [string]$Root                = 'scripts/_artifacts/release-determinism',
    [string]$AllowedVariancePath = 'docs/evidence/R10.2-variance-allowlist.json',
    [switch]$SkipOfficeSweep,
    [switch]$SkipBuild,
    [string]$ArmAPath            = '',
    [string]$ArmBPath            = ''
)

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent $PSScriptRoot
Set-Location $repoRoot

. (Join-Path $PSScriptRoot 'release-version.ps1')

function Refuse {
    param(
        [Parameter(Mandatory)][string]$Message,
        [Parameter(Mandatory)][int]$Code
    )
    Write-Error $Message -ErrorAction Continue
    exit $Code
}

function Get-ArmHashes {
    param(
        [Parameter(Mandatory)][string]$ArmDir,
        [Parameter(Mandatory)][string[]]$RelativePaths
    )
    $map = @{}
    foreach ($relative in $RelativePaths) {
        $full = Join-Path $ArmDir ($relative.Replace('/', [System.IO.Path]::DirectorySeparatorChar))
        if (Test-Path -LiteralPath $full -PathType Leaf) {
            $map[$relative] = (Get-FileHash -LiteralPath $full -Algorithm SHA256 -ErrorAction Stop).Hash.ToLowerInvariant()
        } else {
            $map[$relative] = $null
        }
    }
    return $map
}

function Get-TreeRelativePaths {
    param([Parameter(Mandatory)][string]$ArmDir)
    if (-not (Test-Path -LiteralPath $ArmDir)) { return @() }
    return @(
        Get-ChildItem -LiteralPath $ArmDir -Recurse -File |
            ForEach-Object {
                [System.IO.Path]::GetRelativePath($ArmDir, $_.FullName).Replace('\', '/')
            }
    )
}

# Step 1 -- tree check (skipped only by the fixture seam).
if (-not $SkipBuild) {
    $dirty = @(git status --short)
    if ($dirty.Count -gt 0) {
        Refuse "compare-release-builds: working tree is not clean; commit or stash first:`n$($dirty -join "`n")" 2
    }
}

# Step 2 -- version check.
try {
    $releaseVersion = Get-ReleaseVersionProperties -Version $Version
} catch {
    Refuse "compare-release-builds: $($_.Exception.Message)" 3
}
if ($Version -eq '0.0.0') {
    Refuse 'compare-release-builds: version 0.0.0 is the Directory.Build.props default and must never ship a release.' 3
}

# Allowlist: a missing file is an empty list; a malformed one exits 2.
$allowed = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
if (Test-Path -LiteralPath $AllowedVariancePath -PathType Leaf) {
    try {
        $parsed = Get-Content -LiteralPath $AllowedVariancePath -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
    } catch {
        Refuse "compare-release-builds: allowlist is not valid JSON: $AllowedVariancePath ($($_.Exception.Message))" 2
    }
    foreach ($entry in @($parsed)) {
        if ($entry -and $entry.path) { $null = $allowed.Add([string]$entry.path) }
    }
}

$rootFull = if ([System.IO.Path]::IsPathRooted($Root)) { $Root } else { Join-Path $repoRoot $Root }
$armA = Join-Path $rootFull 'arm-a'
$armB = Join-Path $rootFull 'arm-b'

if ($SkipBuild) {
    if (-not $ArmAPath -or -not $ArmBPath) {
        Refuse 'compare-release-builds: -SkipBuild requires -ArmAPath and -ArmBPath.' 2
    }
    $armA = $ArmAPath
    $armB = $ArmBPath
    $shipped = @(
        Get-TreeRelativePaths $armA
        Get-TreeRelativePaths $armB
    ) | Sort-Object -Unique
} else {
    # Steps 3-4 -- two clean builds. Fresh build servers and subprocess
    # invocations per the measured node-reuse variance above.
    $null = dotnet build-server shutdown 2>$null

    foreach ($arm in @($armA, $armB)) {
        $stale = @(
            Get-ChildItem -LiteralPath (Join-Path $repoRoot 'src') -Recurse -Directory |
                Where-Object { $_.Name -in @('bin', 'obj') }
        )
        foreach ($dir in $stale) {
            Remove-Item -LiteralPath $dir.FullName -Recurse -Force -ErrorAction Stop
        }

        dotnet restore GanttCreator.slnx --locked-mode "-p:Configuration=$Configuration"
        if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

        # Excel-DNA packs at build time, so the arm path goes to the build
        # (ExcelDnaPublishPath) as well as to the publish (PublishDir).
        pwsh -NoProfile -File (Join-Path $PSScriptRoot 'build-release.ps1') -Version $Version -Configuration $Configuration -OutputPath $arm
        if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

        $publishArgs = @(
            '-NoProfile', '-File', (Join-Path $PSScriptRoot 'publish-addin.ps1'),
            '-Version', $Version, '-Configuration', $Configuration, '-OutputPath', $arm
        )
        if ($SkipOfficeSweep) { $publishArgs += '-SkipOfficeSweep' }
        pwsh @publishArgs
        if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
    }

    # Step 5 -- the shipped set: R10.7 inventory when it exists, else v1.
    $shipped = @('GanttCreator.AddIn-AddIn64-packed.xll')
    $inventoryPath = Join-Path $repoRoot 'docs/evidence/R10.7-approved-inventory.json'
    if (Test-Path -LiteralPath $inventoryPath -PathType Leaf) {
        $inventory = Get-Content -LiteralPath $inventoryPath -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
        if ($inventory -and $inventory.shipped) {
            $shipped = @($inventory.shipped | ForEach-Object { [string]$_ })
        }
    }
}

$hashesA = Get-ArmHashes -ArmDir $armA -RelativePaths $shipped
$hashesB = Get-ArmHashes -ArmDir $armB -RelativePaths $shipped

# Step 6 -- comparison.
$allPaths = [System.Collections.Generic.List[string]]::new()
foreach ($key in @($hashesA.Keys) + @($hashesB.Keys)) {
    if (-not $allPaths.Contains($key)) { $allPaths.Add($key) }
}
$allPaths.Sort([System.StringComparer]::Ordinal)

$denied = @()
$varianceLines = foreach ($path in $allPaths) {
    $hashA = $hashesA[$path]
    $hashB = $hashesB[$path]
    $state = if ($hashA -and $hashB -and $hashA -eq $hashB) {
        'match'
    } elseif ($allowed.Contains($path)) {
        'allowed'
    } else {
        $denied += $path
        'denied'
    }
    "$path $(if ($hashA) { $hashA } else { '-' }) $(if ($hashB) { $hashB } else { '-' }) $state"
}

$null = New-Item -ItemType Directory -Path $rootFull -Force -ErrorAction Stop
$variancePath = Join-Path $rootFull 'variance.txt'
[System.IO.File]::WriteAllText($variancePath, (($varianceLines -join "`n") + "`n"), [System.Text.UTF8Encoding]::new($false))

if ($denied.Count -gt 0) {
    foreach ($path in $denied) {
        $hashA = $hashesA[$path]; if (-not $hashA) { $hashA = '<missing>' }
        $hashB = $hashesB[$path]; if (-not $hashB) { $hashB = '<missing>' }
        Write-Error "compare-release-builds: unlisted variance: $path arm-a=$hashA arm-b=$hashB" -ErrorAction Continue
    }
    exit 4
}

# Step 7 -- manifest from arm A (pass only).
$manifestDir = Join-Path (Split-Path -Parent $rootFull) 'release-manifest'
$armAFiles = @(
    foreach ($relative in $shipped) {
        $full = Join-Path $armA ($relative.Replace('/', [System.IO.Path]::DirectorySeparatorChar))
        if (Test-Path -LiteralPath $full -PathType Leaf) { $full }
    }
)
& (Join-Path $PSScriptRoot 'write-checksum-manifest.ps1') -Root $armA -Path $armAFiles -OutputPath (Join-Path $manifestDir 'checksums.sha256')
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

$commit = (git rev-parse HEAD).Trim()
$versionJson = [ordered]@{
    version              = $releaseVersion.Version
    fileVersion          = $releaseVersion.FileVersion
    informationalVersion = $releaseVersion.InformationalVersion
    configuration        = $Configuration
    commit               = $commit
    builtAtUtc           = (Get-Date).ToUniversalTime().ToString('o')
} | ConvertTo-Json
$versionJson = ($versionJson -replace "`r`n", "`n") + "`n"
[System.IO.File]::WriteAllText((Join-Path $manifestDir 'version.json'), $versionJson, [System.Text.UTF8Encoding]::new($false))

Write-Output "compare-release-builds: PASS ($($allPaths.Count) path(s) compared, $variancePath)"
exit 0
