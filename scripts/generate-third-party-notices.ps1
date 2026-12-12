#requires -Version 7
<#
.SYNOPSIS
    Generates docs/THIRD-PARTY-NOTICES.md from the R10.7 SBOM and the
    restored NuGet global packages folder.

.DESCRIPTION
    Input: the CycloneDX SBOM written by scripts/generate-sbom.ps1
    (default scripts/_artifacts/release-manifest/sbom.cdx.json) plus the
    global packages folder (-PackagesRoot, else $env:NUGET_PACKAGES, else
    %USERPROFILE%\.nuget\packages). For each SBOM component the nuspec at
    <root>/<lowercase id>/<version>/<lowercase id>.nuspec is read offline
    and its licence is extracted in this order: <license
    type="expression">, then <license type="file">, then the legacy
    <licenseUrl>. Licence text is copied or referenced from the nuspec,
    never hand-written from memory.

    Output (default docs/THIRD-PARTY-NOTICES.md, generated and committed
    after human review): a deterministic table
    Package | Version | Licence | Source sorted by package id ordinal.
    Source is the nuspec path relative to the global packages folder, so
    two runs are byte-identical on any machine. No timestamp is emitted.

    A package with none of the three licence forms exits 2 naming the
    package and version, with one recorded exception:
    Microsoft.Office.Interop.PowerPoint@15.0.4420.1018. Its nuspec carries
    no licence element at all (measured in the R9.8 package inspection,
    docs/evidence/R9.8-offline-acceptance.md), so no licence terms can be
    copied from it. For that exact id@version only, the generator emits a
    "Not stated in nuspec - open question" row plus an open-question
    section in the output and a warning; it invents no terms. Any other
    no-licence package still exits 2.

    Exit 0 on success; exit 2 on any refusal (missing SBOM, missing or
    unparseable nuspec, no licence form outside the recorded exception,
    empty component set).
#>

[CmdletBinding()]
param(
    [string]$RepoRoot,
    [string]$SbomPath,
    [string]$PackagesRoot,
    [string]$OutputPath
)

$ErrorActionPreference = 'Stop'

$scriptRoot = Split-Path -Parent $PSCommandPath
if ([string]::IsNullOrWhiteSpace($RepoRoot)) {
    $RepoRoot = Split-Path -Parent $scriptRoot
}
if ([string]::IsNullOrWhiteSpace($SbomPath)) {
    $SbomPath = Join-Path $RepoRoot 'scripts/_artifacts/release-manifest/sbom.cdx.json'
}
if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Join-Path $RepoRoot 'docs/THIRD-PARTY-NOTICES.md'
}
if ([string]::IsNullOrWhiteSpace($PackagesRoot)) {
    if (-not [string]::IsNullOrWhiteSpace($env:NUGET_PACKAGES)) {
        $PackagesRoot = $env:NUGET_PACKAGES
    }
    else {
        $PackagesRoot = Join-Path $env:USERPROFILE '.nuget/packages'
    }
}

# The one recorded no-licence exception (see the header). Keyed by the
# exact lowercase id@version so a future PIA version with no licence
# element refuses instead of silently inheriting this row.
$script:recordedNoLicence = @{
    'microsoft.office.interop.powerpoint@15.0.4420.1018' = $true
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

function ConvertTo-CellText {
    param([AllowEmptyString()][string]$Value)
    if ($null -eq $Value) { return '' }
    return ($Value -replace '\|', '\|' -replace "`r`n", ' ' -replace "`n", ' ' -replace "`r", ' ')
}

if (-not (Test-Path -LiteralPath $SbomPath -PathType Leaf)) {
    Refuse "generate-third-party-notices: SBOM file not found: $SbomPath (run scripts/generate-sbom.ps1 first)"
}
if (-not (Test-Path -LiteralPath $PackagesRoot -PathType Container)) {
    Refuse "generate-third-party-notices: global packages folder not found: $PackagesRoot (run dotnet restore --locked-mode first)"
}

try {
    $bom = Get-Content -LiteralPath $SbomPath -Raw -Encoding utf8 -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
}
catch {
    Refuse "generate-third-party-notices: SBOM file is not valid JSON: $SbomPath ($($_.Exception.Message))"
}

$components = @(Get-Prop -InputObject $bom -Name 'components')
if ($components.Count -eq 0) {
    Refuse 'generate-third-party-notices: the SBOM has no components.'
}

$rows = [System.Collections.Generic.List[object]]::new()
$openQuestions = [System.Collections.Generic.List[string]]::new()
foreach ($component in $components) {
    $id = [string](Get-Prop -InputObject $component -Name 'name')
    $version = [string](Get-Prop -InputObject $component -Name 'version')
    if ([string]::IsNullOrWhiteSpace($id) -or [string]::IsNullOrWhiteSpace($version)) {
        Refuse 'generate-third-party-notices: an SBOM component has no name or version.'
    }
    $lowerId = $id.ToLowerInvariant()
    $relativeNuspec = "$lowerId/$version/$lowerId.nuspec"
    $nuspecPath = Join-Path $PackagesRoot ($relativeNuspec -replace '/', [System.IO.Path]::DirectorySeparatorChar)
    if (-not (Test-Path -LiteralPath $nuspecPath -PathType Leaf)) {
        Refuse "generate-third-party-notices: nuspec not found for $id@$version : $nuspecPath (run dotnet restore --locked-mode first)"
    }
    try {
        [xml]$nuspec = Get-Content -LiteralPath $nuspecPath -Raw -Encoding utf8 -ErrorAction Stop
    }
    catch {
        Refuse "generate-third-party-notices: nuspec is not valid XML for $id@$version : $nuspecPath ($($_.Exception.Message))"
    }
    $metadata = $nuspec.package.metadata
    if ($null -eq $metadata) {
        Refuse "generate-third-party-notices: nuspec has no metadata for $id@$version : $nuspecPath"
    }

    $licence = $null
    $licenseNode = $metadata.license
    if ($null -ne $licenseNode) {
        $licenseType = [string]$licenseNode.type
        $licenseText = [string]$licenseNode.'#text'
        if ($licenseType -eq 'expression' -and -not [string]::IsNullOrWhiteSpace($licenseText)) {
            $licence = $licenseText.Trim()
        }
        elseif ($licenseType -eq 'file' -and -not [string]::IsNullOrWhiteSpace($licenseText)) {
            $licence = 'file: ' + $licenseText.Trim()
        }
    }
    if ($null -eq $licence -and -not [string]::IsNullOrWhiteSpace([string]$metadata.licenseUrl)) {
        $licence = ([string]$metadata.licenseUrl).Trim()
    }

    if ($null -eq $licence) {
        $key = "$lowerId@$version"
        if (-not $script:recordedNoLicence.ContainsKey($key)) {
            Refuse "generate-third-party-notices: package $id@$version has no licence expression, licence file or licenceUrl in $relativeNuspec; notices are never hand-written from memory."
        }
        Write-Warning "generate-third-party-notices: $id@$version has no licence element in its nuspec; recording it as an open question (no licence terms invented)."
        $licence = 'Not stated in nuspec - open question (see below)'
        $openQuestions.Add($id + '@' + $version)
    }

    $rows.Add([pscustomobject]@{
            Id      = $id
            Version = $version
            Licence = $licence
            Source  = $relativeNuspec
        })
}

# True ordinal order by package id, so the output is identical on every
# machine regardless of culture-aware sort defaults.
$rows.Sort([System.Comparison[object]] {
        param($left, $right)
        [System.StringComparer]::Ordinal.Compare([string]$left.Id, [string]$right.Id)
    })
$orderedRows = @($rows)

$lines = [System.Collections.Generic.List[string]]::new()
$lines.Add('# Third-party notices')
$lines.Add('')
$lines.Add('Generated by `scripts/generate-third-party-notices.ps1` from the R10.7 SBOM')
$lines.Add('(`scripts/generate-sbom.ps1`) and the restored NuGet global packages folder.')
$lines.Add('Do not hand-edit: regenerate, then review the diff. Licence values are copied')
$lines.Add('from each package nuspec (expression, then file, then legacy licenceUrl);')
$lines.Add('Source is the nuspec path relative to the global packages folder.')
$lines.Add('')
$lines.Add('| Package | Version | Licence | Source |')
$lines.Add('| --- | --- | --- | --- |')
foreach ($row in $orderedRows) {
    $lines.Add('| ' + (ConvertTo-CellText $row.Id) + ' | ' + (ConvertTo-CellText $row.Version) + ' | ' + (ConvertTo-CellText $row.Licence) + ' | ' + (ConvertTo-CellText $row.Source) + ' |')
}

if ($openQuestions.Count -gt 0) {
    $lines.Add('')
    $lines.Add('## Open licence question')
    $lines.Add('')
    foreach ($openQuestion in $openQuestions) {
        $lines.Add("- $openQuestion`: its nuspec carries no licence expression, licence file or")
        $lines.Add('  licenceUrl (measured in the R9.8 package inspection,')
        $lines.Add('  `docs/evidence/R9.8-offline-acceptance.md`). No licence terms are stated')
        $lines.Add('  here because none can be copied from the nuspec; the applicable terms')
        $lines.Add('  are an open question for the release owner to record from the')
        $lines.Add('  component publisher primary source before release.')
    }
}

$lines.Add('')
$lines.Add('The SkiaSharp MIT notice and the Excel-DNA / PowerPoint interop notices are')
$lines.Add('cross-referenced to the R8.2a font-pinning ADR (`docs/adr/0070-font-pinning.md`),')
$lines.Add('which records the shipped SkiaSharp native-asset position.')
$lines.Add('')

$content = ($lines -join "`n")
$outputFull = if ([System.IO.Path]::IsPathRooted($OutputPath)) {
    $OutputPath
}
else {
    Join-Path (Get-Location).Path $OutputPath
}
$outputDir = Split-Path -Parent $outputFull
if ($outputDir -and -not (Test-Path -LiteralPath $outputDir)) {
    $null = New-Item -ItemType Directory -Path $outputDir -Force
}
[System.IO.File]::WriteAllText($outputFull, $content, [System.Text.UTF8Encoding]::new($false))

Write-Host "generate-third-party-notices: wrote $($orderedRows.Count) notice row(s) to $outputFull"
exit 0
