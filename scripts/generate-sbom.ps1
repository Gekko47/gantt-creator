#requires -Version 7
<#
.SYNOPSIS
    Generates the R10.7 CycloneDX 1.5 SBOM from the committed lock files.

.DESCRIPTION
    Source: every src/**/packages.lock.json and tests/**/packages.lock.json
    under -RepoRoot (or the explicit -LockFilePath list). For each target
    framework's dependencies, each non-Project package's `resolved` version
    is taken; packages are deduplicated by id@version (NuGet ids are
    case-insensitive, so the dedupe key lowercases the id and the first
    casing seen in ordinal path/framework/package order is kept). The
    committed lock files are the source, not obj/project.assets.json, so
    the SBOM can be produced from a fresh clone without a restore. No
    network, no new package, no external tool.

    Output (default scripts/_artifacts/release-manifest/sbom.cdx.json,
    gitignored): bomFormat CycloneDX, specVersion 1.5, version 1, a
    deterministic serialNumber (urn:uuid: of the first 16 bytes of the
    SHA-256 over the ordinal-sorted id@version lines joined by LF with a
    trailing LF, so two runs are byte-identical), metadata.tools naming
    this script (no timestamp; the evidence manifest carries run times),
    and one library component per package sorted by bom-ref ordinal.
    The file is UTF-8 without BOM, LF line endings, trailing newline.

    Structural validation runs inside the script (exit 2 on failure):
    bomFormat, specVersion, version, serialNumber shape, non-empty
    components, every component carrying type/name/version/bom-ref/purl
    with bom-ref == purl == pkg:nuget/<name>@<version>, no duplicate
    bom-ref, components sorted by bom-ref, and the component set equal
    to the lock-file set exactly. This is the OD5 option (a) contract:
    the offline structural validator plus lock-file equality, no full
    JSON-schema validator.

    -ValidatePath validates an existing SBOM file against the lock-file
    set instead of writing one.

    Exit 0 on success; exit 2 on any refusal (missing or unparseable
    lock file, a package entry with no resolved version, an empty
    package set, or a structural-validation failure).
#>

[CmdletBinding()]
param(
    [string]$RepoRoot,
    [string[]]$LockFilePath,
    [string]$OutputPath,
    [string]$ValidatePath
)

$ErrorActionPreference = 'Stop'

$scriptRoot = Split-Path -Parent $PSCommandPath
if ([string]::IsNullOrWhiteSpace($RepoRoot)) {
    $RepoRoot = Split-Path -Parent $scriptRoot
}
if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Join-Path $RepoRoot 'scripts/_artifacts/release-manifest/sbom.cdx.json'
}

function Refuse {
    param([Parameter(Mandatory)][string]$Message)
    Write-Error $Message -ErrorAction Continue
    exit 2
}

function Get-Prop {
    param(
        [Parameter(Mandatory)][object]$InputObject,
        [Parameter(Mandatory)][string]$Name
    )
    $prop = $InputObject.PSObject.Properties[$Name]
    if ($null -eq $prop) { $null } else { $prop.Value }
}

function Get-SortedOrdinal {
    # An empty lock-file dependency object yields no property names at all;
    # that must sort to an empty array, not fail parameter binding.
    param([AllowEmptyCollection()][AllowNull()][string[]]$Values)
    $list = [System.Collections.Generic.List[string]]::new()
    if ($null -ne $Values) {
        foreach ($value in $Values) {
            if ($null -ne $value) { $list.Add($value) }
        }
    }
    $list.Sort([System.StringComparer]::Ordinal)
    return $list.ToArray()
}

function Get-LockPackageSet {
    # Returns an ordered map of lowercase-id@version -> first-seen id casing,
    # plus the version. Refuses (exit 2) on any malformed lock file.
    $paths = @()
    if ($LockFilePath -and $LockFilePath.Count -gt 0) {
        foreach ($candidate in $LockFilePath) {
            if (-not (Test-Path -LiteralPath $candidate -PathType Leaf)) {
                Refuse "generate-sbom: lock file not found: $candidate"
            }
            $paths += (Resolve-Path -LiteralPath $candidate -ErrorAction Stop).Path
        }
    }
    else {
        foreach ($tree in @('src', 'tests')) {
            $treePath = Join-Path $RepoRoot $tree
            if (-not (Test-Path -LiteralPath $treePath)) {
                Refuse "generate-sbom: lock-file tree not found: $treePath"
            }
            $paths += @(Get-ChildItem -LiteralPath $treePath -Recurse -Filter 'packages.lock.json' -File -ErrorAction Stop |
                    ForEach-Object { $_.FullName })
        }
        if ($paths.Count -eq 0) {
            Refuse "generate-sbom: no packages.lock.json found under $RepoRoot (src/, tests/)."
        }
    }
    # @() around every sorter call: a one-element result otherwise unrolls
    # to a scalar string, and indexing that yields characters, not items.
    $paths = @(Get-SortedOrdinal -Values ([string[]]$paths))

    $packages = [ordered]@{}
    foreach ($path in $paths) {
        try {
            $lock = Get-Content -LiteralPath $path -Raw -Encoding utf8 -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
        }
        catch {
            Refuse "generate-sbom: lock file is not valid JSON: $path ($($_.Exception.Message))"
        }
        $dependencies = Get-Prop -InputObject $lock -Name 'dependencies'
        if ($null -eq $dependencies) {
            Refuse "generate-sbom: lock file has no dependencies: $path"
        }
        # Pipeline enumeration, not .Properties.Name: @($null) would invent a
        # phantom empty-string name for an empty dependency object.
        $frameworkNames = @($dependencies.PSObject.Properties | ForEach-Object { $_.Name })
        $frameworks = @(Get-SortedOrdinal -Values ([string[]]$frameworkNames))
        foreach ($framework in $frameworks) {
            $entries = $dependencies.PSObject.Properties[$framework].Value
            if ($null -eq $entries) { continue }
            $idNames = @($entries.PSObject.Properties | ForEach-Object { $_.Name })
            $ids = @(Get-SortedOrdinal -Values ([string[]]$idNames))
            foreach ($id in $ids) {
                $entry = $entries.PSObject.Properties[$id].Value
                $type = Get-Prop -InputObject $entry -Name 'type'
                if ($type -eq 'Project') { continue }
                $resolved = Get-Prop -InputObject $entry -Name 'resolved'
                if ([string]::IsNullOrWhiteSpace([string]$resolved)) {
                    Refuse "generate-sbom: package '$id' in $path has no resolved version."
                }
                $key = $id.ToLowerInvariant() + '@' + [string]$resolved
                if (-not $packages.Contains($key)) {
                    $packages[$key] = [pscustomobject]@{ Id = $id; Version = [string]$resolved }
                }
            }
        }
    }

    if ($packages.Count -eq 0) {
        Refuse 'generate-sbom: the lock files resolve to an empty package set.'
    }
    return $packages
}

function Get-BomRef {
    param([Parameter(Mandatory)][string]$Id, [Parameter(Mandatory)][string]$Version)
    "pkg:nuget/$Id@$Version"
}

function Test-SbomStructure {
    param(
        [Parameter(Mandatory)][object]$Bom,
        [Parameter(Mandatory)][string[]]$ExpectedRefs
    )
    $failures = [System.Collections.Generic.List[string]]::new()

    if ((Get-Prop -InputObject $Bom -Name 'bomFormat') -ne 'CycloneDX') {
        $failures.Add('bomFormat is not CycloneDX')
    }
    if ((Get-Prop -InputObject $Bom -Name 'specVersion') -ne '1.5') {
        $failures.Add('specVersion is not 1.5')
    }
    if ((Get-Prop -InputObject $Bom -Name 'version') -ne 1) {
        $failures.Add('version is not 1')
    }
    $serialNumber = [string](Get-Prop -InputObject $Bom -Name 'serialNumber')
    if ($serialNumber -notmatch '^urn:uuid:[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$') {
        $failures.Add("serialNumber is not a urn:uuid: '$serialNumber'")
    }

    $components = @(Get-Prop -InputObject $Bom -Name 'components')
    if ($components.Count -eq 0) {
        $failures.Add('components is empty')
        return $failures.ToArray()
    }

    $refs = [System.Collections.Generic.List[string]]::new()
    foreach ($component in $components) {
        $type = [string](Get-Prop -InputObject $component -Name 'type')
        $name = [string](Get-Prop -InputObject $component -Name 'name')
        $version = [string](Get-Prop -InputObject $component -Name 'version')
        $bomRef = [string](Get-Prop -InputObject $component -Name 'bom-ref')
        $purl = [string](Get-Prop -InputObject $component -Name 'purl')
        $label = if ($name) { $name } else { '<unnamed>' }
        if ([string]::IsNullOrWhiteSpace($type)) { $failures.Add("component '$label' has no type") }
        elseif ($type -ne 'library') { $failures.Add("component '$label' type is '$type', not 'library'") }
        if ([string]::IsNullOrWhiteSpace($name)) { $failures.Add("component '$label' has no name") }
        if ([string]::IsNullOrWhiteSpace($version)) { $failures.Add("component '$label' has no version") }
        if ([string]::IsNullOrWhiteSpace($bomRef)) { $failures.Add("component '$label' has no bom-ref") }
        if ([string]::IsNullOrWhiteSpace($purl)) { $failures.Add("component '$label' has no purl") }
        if ($bomRef -and $purl -and $bomRef -ne $purl) {
            $failures.Add("component '$label' bom-ref '$bomRef' differs from purl '$purl'")
        }
        if ($name -and $version -and $bomRef -and $bomRef -ne (Get-BomRef -Id $name -Version $version)) {
            $failures.Add("component '$label' bom-ref '$bomRef' is not pkg:nuget/$name@$version")
        }
        if ($bomRef) { $refs.Add($bomRef) }
    }

    $seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
    foreach ($ref in $refs) {
        if (-not $seen.Add($ref)) {
            $failures.Add("duplicate bom-ref: $ref")
        }
    }

    $sortedRefs = @(Get-SortedOrdinal -Values $refs.ToArray())
    for ($i = 0; $i -lt $refs.Count; $i++) {
        if ($refs[$i] -ne $sortedRefs[$i]) {
            $failures.Add('components are not sorted by bom-ref (ordinal)')
            break
        }
    }

    $expected = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
    foreach ($expectedRef in $ExpectedRefs) { $null = $expected.Add($expectedRef) }
    foreach ($ref in $refs) {
        if (-not $expected.Contains($ref)) {
            $failures.Add("extra component not in the lock files: $ref")
        }
    }
    foreach ($expectedRef in $ExpectedRefs) {
        if (-not $seen.Contains($expectedRef)) {
            $failures.Add("missing component from the lock files: $expectedRef")
        }
    }

    return $failures.ToArray()
}

$packages = Get-LockPackageSet
$expectedRefs = [System.Collections.Generic.List[string]]::new()
$packageByRef = [ordered]@{}
foreach ($key in $packages.Keys) {
    $package = $packages[$key]
    $ref = Get-BomRef -Id $package.Id -Version $package.Version
    $expectedRefs.Add($ref)
    $packageByRef[$ref] = $package
}

if (-not [string]::IsNullOrWhiteSpace($ValidatePath)) {
    if (-not (Test-Path -LiteralPath $ValidatePath -PathType Leaf)) {
        Refuse "generate-sbom: SBOM file not found: $ValidatePath"
    }
    try {
        $existing = Get-Content -LiteralPath $ValidatePath -Raw -Encoding utf8 -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
    }
    catch {
        Refuse "generate-sbom: SBOM file is not valid JSON: $ValidatePath ($($_.Exception.Message))"
    }
    $validateFailures = @(Test-SbomStructure -Bom $existing -ExpectedRefs $expectedRefs.ToArray())
    if ($validateFailures.Count -gt 0) {
        foreach ($failure in $validateFailures) {
            Write-Error "generate-sbom: $failure" -ErrorAction Continue
        }
        exit 2
    }
    Write-Host "generate-sbom: OK ($ValidatePath validates against $($expectedRefs.Count) lock-file package(s))."
    exit 0
}

$lines = [System.Collections.Generic.List[string]]::new()
foreach ($key in $packages.Keys) {
    $package = $packages[$key]
    $lines.Add("$($package.Id)@$($package.Version)")
}
$sortedLines = @(Get-SortedOrdinal -Values $lines.ToArray())
$hashBytes = [System.Security.Cryptography.SHA256]::HashData(
    [System.Text.Encoding]::UTF8.GetBytes(($sortedLines -join "`n") + "`n"))
$guidBytes = [byte[]]::new(16)
[System.Array]::Copy($hashBytes, $guidBytes, 16)
$serialNumber = 'urn:uuid:' + [System.Guid]::new($guidBytes).ToString()

$sortedRefs = @(Get-SortedOrdinal -Values $expectedRefs.ToArray())
$components = foreach ($ref in $sortedRefs) {
    $package = $packageByRef[$ref]
    [ordered]@{
        type    = 'library'
        'bom-ref' = $ref
        name    = $package.Id
        version = $package.Version
        purl    = $ref
    }
}

$bom = [ordered]@{
    bomFormat    = 'CycloneDX'
    specVersion  = '1.5'
    serialNumber = $serialNumber
    version      = 1
    metadata     = [ordered]@{
        tools = @([ordered]@{ vendor = 'GanttCreator'; name = 'generate-sbom.ps1' })
    }
    components   = @($components)
}

$json = $bom | ConvertTo-Json -Depth 10
$parsed = $json | ConvertFrom-Json -ErrorAction Stop
$failures = @(Test-SbomStructure -Bom $parsed -ExpectedRefs $expectedRefs.ToArray())
if ($failures.Count -gt 0) {
    foreach ($failure in $failures) {
        Write-Error "generate-sbom: $failure" -ErrorAction Continue
    }
    exit 2
}

$content = ($json -replace "`r`n", "`n") + "`n"
$outputFull = if ([System.IO.Path]::IsPathRooted($OutputPath)) {
    $OutputPath
} else {
    Join-Path (Get-Location).Path $OutputPath
}
$outputDir = Split-Path -Parent $outputFull
if ($outputDir -and -not (Test-Path -LiteralPath $outputDir)) {
    $null = New-Item -ItemType Directory -Path $outputDir -Force
}
[System.IO.File]::WriteAllText($outputFull, $content, [System.Text.UTF8Encoding]::new($false))

Write-Host "generate-sbom: wrote $($components.Count) component(s) to $outputFull"
exit 0
