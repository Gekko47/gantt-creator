#requires -Version 7
<#
.SYNOPSIS
    Cross-checks the publish directory, the R10.7 SBOM and the approved
    release inventory (exit 2 on any mismatch).

.DESCRIPTION
    Inputs: the publish directory (-PublishDir, default
    src/GanttCreator.AddIn/bin/Release/net10.0-windows/publish/), the SBOM
    (-SbomPath, default scripts/_artifacts/release-manifest/sbom.cdx.json,
    written by scripts/generate-sbom.ps1), and the approved inventory
    (-InventoryPath, default docs/evidence/R10.7-approved-inventory.json)
    with three arrays: shipped (files that leave with the release),
    publishOnly (files the SDK publishes but the release does not ship;
    each entry carries a file and a reason), and packages (each SBOM
    component mapped to delivery packed|loose|host with a reason; a loose
    entry also names its file).

    Checks (exit 2 on any failure):
      1. every shipped file exists in the publish directory and hashes
         successfully;
      2. the publish file set (recursive, '/'-normalised relative paths)
         equals shipped union publishOnly exactly - a missing or extra
         file fails;
      3. every SBOM component has a packages entry and every packages
         entry has an SBOM component (id case-insensitive, version exact);
      4. a loose delivery entry names a file present in the publish
         directory.

    Structural refusals also exit 2: a missing or unparseable input, an
    empty shipped/packages set, a duplicate shipped/publishOnly/packages
    entry, a publishOnly entry without a reason, a packages entry with an
    unknown delivery or without a reason, and a loose entry without a
    file. No network, no new package, no external tool.
#>

[CmdletBinding()]
param(
    [string]$RepoRoot,
    [string]$PublishDir,
    [string]$SbomPath,
    [string]$InventoryPath
)

$ErrorActionPreference = 'Stop'

$scriptRoot = Split-Path -Parent $PSCommandPath
if ([string]::IsNullOrWhiteSpace($RepoRoot)) {
    $RepoRoot = Split-Path -Parent $scriptRoot
}
if ([string]::IsNullOrWhiteSpace($PublishDir)) {
    $PublishDir = Join-Path $RepoRoot 'src/GanttCreator.AddIn/bin/Release/net10.0-windows/publish'
}
if ([string]::IsNullOrWhiteSpace($SbomPath)) {
    $SbomPath = Join-Path $RepoRoot 'scripts/_artifacts/release-manifest/sbom.cdx.json'
}
if ([string]::IsNullOrWhiteSpace($InventoryPath)) {
    $InventoryPath = Join-Path $RepoRoot 'docs/evidence/R10.7-approved-inventory.json'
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

function Read-JsonFile {
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Label)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        Refuse "check-release-inventory: $Label file not found: $Path"
    }
    try {
        Get-Content -LiteralPath $Path -Raw -Encoding utf8 -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
    }
    catch {
        Refuse "check-release-inventory: $Label file is not valid JSON: $Path ($($_.Exception.Message))"
    }
}

function ConvertTo-ForwardSlashPath {
    param([AllowEmptyString()][string]$Path)
    if ($null -eq $Path) { return '' }
    return ($Path -replace '\\', '/')
}

if (-not (Test-Path -LiteralPath $PublishDir -PathType Container)) {
    Refuse "check-release-inventory: publish directory not found: $PublishDir (run scripts/publish-addin.ps1 first)"
}

$inventory = Read-JsonFile -Path $InventoryPath -Label 'approved inventory'
$shippedRaw = @(Get-Prop -InputObject $inventory -Name 'shipped')
$publishOnlyRaw = @(Get-Prop -InputObject $inventory -Name 'publishOnly')
$packagesRaw = @(Get-Prop -InputObject $inventory -Name 'packages')
if ($shippedRaw.Count -eq 0) {
    Refuse 'check-release-inventory: the approved inventory shipped array is empty.'
}
if ($packagesRaw.Count -eq 0) {
    Refuse 'check-release-inventory: the approved inventory packages array is empty.'
}

$failures = [System.Collections.Generic.List[string]]::new()

# --- Approved file set -------------------------------------------------------
$approvedFiles = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
$shippedFiles = [System.Collections.Generic.List[string]]::new()
foreach ($entry in $shippedRaw) {
    $file = ConvertTo-ForwardSlashPath -Path ([string]$entry)
    if ([string]::IsNullOrWhiteSpace($file)) {
        $failures.Add('a shipped entry is empty')
        continue
    }
    if (-not $approvedFiles.Add($file)) {
        $failures.Add("duplicate approved file entry: $file")
    }
    $shippedFiles.Add($file)
}
foreach ($entry in $publishOnlyRaw) {
    $file = ConvertTo-ForwardSlashPath -Path ([string](Get-Prop -InputObject $entry -Name 'file'))
    $reason = [string](Get-Prop -InputObject $entry -Name 'reason')
    if ([string]::IsNullOrWhiteSpace($file)) {
        $failures.Add('a publishOnly entry has no file')
        continue
    }
    if ([string]::IsNullOrWhiteSpace($reason)) {
        $failures.Add("publishOnly entry '$file' has no reason")
    }
    if (-not $approvedFiles.Add($file)) {
        $failures.Add("duplicate approved file entry: $file")
    }
}

# --- Publish directory set ---------------------------------------------------
$publishRoot = (Resolve-Path -LiteralPath $PublishDir -ErrorAction Stop).Path
$publishFiles = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
foreach ($file in @(Get-ChildItem -LiteralPath $publishRoot -Recurse -File -ErrorAction Stop)) {
    $relative = ConvertTo-ForwardSlashPath -Path ($file.FullName.Substring($publishRoot.Length).TrimStart('\', '/'))
    $null = $publishFiles.Add($relative)
}

# Check 1: every shipped file exists and hashes successfully.
foreach ($file in $shippedFiles) {
    $candidate = Join-Path $publishRoot ($file -replace '/', [System.IO.Path]::DirectorySeparatorChar)
    if (-not (Test-Path -LiteralPath $candidate -PathType Leaf)) {
        $failures.Add("shipped file is missing from the publish directory: $file")
        continue
    }
    try {
        $null = Get-FileHash -LiteralPath $candidate -Algorithm SHA256 -ErrorAction Stop
    }
    catch {
        $failures.Add("shipped file does not hash successfully: $file ($($_.Exception.Message))")
    }
}

# Check 2: publish set equals shipped union publishOnly exactly.
foreach ($file in $publishFiles) {
    if (-not $approvedFiles.Contains($file)) {
        $failures.Add("extra publish file not in the approved inventory: $file")
    }
}
foreach ($file in $approvedFiles) {
    if (-not $publishFiles.Contains($file)) {
        $failures.Add("approved file is missing from the publish directory: $file")
    }
}

# --- SBOM <-> packages entries ----------------------------------------------
$bom = Read-JsonFile -Path $SbomPath -Label 'SBOM'
$components = @(Get-Prop -InputObject $bom -Name 'components')
if ($components.Count -eq 0) {
    Refuse 'check-release-inventory: the SBOM has no components.'
}
$sbomKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
foreach ($component in $components) {
    $id = [string](Get-Prop -InputObject $component -Name 'name')
    $version = [string](Get-Prop -InputObject $component -Name 'version')
    if ([string]::IsNullOrWhiteSpace($id) -or [string]::IsNullOrWhiteSpace($version)) {
        $failures.Add('an SBOM component has no name or version')
        continue
    }
    $null = $sbomKeys.Add("$id@$version")
}

$packageKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
foreach ($entry in $packagesRaw) {
    $id = [string](Get-Prop -InputObject $entry -Name 'id')
    $version = [string](Get-Prop -InputObject $entry -Name 'version')
    $delivery = [string](Get-Prop -InputObject $entry -Name 'delivery')
    $reason = [string](Get-Prop -InputObject $entry -Name 'reason')
    $label = if ($id) { "$id@$version" } else { '<unnamed>' }
    if ([string]::IsNullOrWhiteSpace($id) -or [string]::IsNullOrWhiteSpace($version)) {
        $failures.Add('a packages entry has no id or version')
        continue
    }
    if ($delivery -notin @('packed', 'loose', 'host')) {
        $failures.Add("packages entry '$label' has unknown delivery '$delivery' (expected packed, loose or host)")
    }
    if ([string]::IsNullOrWhiteSpace($reason)) {
        $failures.Add("packages entry '$label' has no reason")
    }
    if (-not $packageKeys.Add("$id@$version")) {
        $failures.Add("duplicate packages entry: $label")
    }
    # Check 4: a loose entry names a file present in the publish directory.
    if ($delivery -eq 'loose') {
        $looseFile = ConvertTo-ForwardSlashPath -Path ([string](Get-Prop -InputObject $entry -Name 'file'))
        if ([string]::IsNullOrWhiteSpace($looseFile)) {
            $failures.Add("loose packages entry '$label' names no file")
        }
        elseif (-not $publishFiles.Contains($looseFile)) {
            $failures.Add("loose packages entry '$label' names a file not present in the publish directory: $looseFile")
        }
    }
}

# Check 3: SBOM components and packages entries match exactly.
foreach ($key in $sbomKeys) {
    if (-not $packageKeys.Contains($key)) {
        $failures.Add("SBOM component has no packages entry in the approved inventory: $key")
    }
}
foreach ($key in $packageKeys) {
    if (-not $sbomKeys.Contains($key)) {
        $failures.Add("packages entry has no SBOM component: $key")
    }
}

if ($failures.Count -gt 0) {
    foreach ($failure in $failures) {
        Write-Error "check-release-inventory: $failure" -ErrorAction Continue
    }
    exit 2
}

Write-Host "check-release-inventory: OK ($($publishFiles.Count) publish file(s), $($shippedFiles.Count) shipped, $($sbomKeys.Count) SBOM component(s) matched)."
exit 0
