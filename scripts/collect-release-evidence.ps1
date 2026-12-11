#requires -Version 7
<#
.SYNOPSIS
    Collects the R10.5 release evidence manifest and file catalog.

.DESCRIPTION
    Reads the supported Office matrix, a gate-results JSON document, and
    the R10.2/R10.3/R10.7 artifacts; refuses (exit 2) on any missing or
    failed gate, missing artifact, or checksum mismatch BEFORE any
    catalog is created; otherwise writes evidence.json (schemaVersion 1)
    into -ManifestRoot, creates a version-2 file catalog over that root
    (evidence.cat), signs the catalog through sign-release.ps1, and
    verifies the catalog with Test-FileCatalog.

    Gate-results JSON format: an object with a "gates" array (a bare
    array is also accepted). Each entry carries id, hostId, command,
    startedAtUtc, finishedAtUtc, exitCode and reportPath. A relative
    reportPath resolves against the gate-results file's directory.
    Every supported matrix row needs one G-OFFICE and one G-FONT result
    for its hostId; every host-free gate (G-QUICK, G-FULL, G-LOCKED,
    G-VULN, G-GOLDEN, G-GLYPH, G-DETERMINISM, G-SIGN, G-SBOM, G-OFFLINE)
    needs exactly one result. A gate result is green only with exitCode
    0: a waived or accepted-without-run record is not a green result and
    is never silently treated as one. Untested matrix rows are recorded
    with result "untested", never omitted; unsupported rows are not
    recorded. The checksums file is the R10.2 format
    (<64 lowercase hex>  <path relative to the checksums file's
    directory>); every listed file must exist and hash-match.

    Signing: by default the catalog is signed through sign-release.ps1
    with the certificate forwarded from -CertificatePath /
    GANTTCREATOR_SIGNING_PFX_PATH (the PFX password is never taken as a
    collector parameter or put on a command line; the child process
    inherits GANTTCREATOR_SIGNING_PFX_PASSWORD from the environment,
    exactly as sign-release.ps1 reads it), -TimestampServer /
    GANTTCREATOR_TIMESTAMP_SERVER and -AllowUntrustedChain, and release
    mode requires Get-AuthenticodeSignature Status Valid.
    -AllowUnsignedCatalog is the explicit test/development path (the
    sign-release.ps1 -AllowUnsigned precedent): the catalog is created
    and Test-FileCatalog-verified but not signed, and the run says so.
    It is never the default.

    Exit codes: 0 manifest written, catalogued, signed (or explicitly
    unsigned) and verified; 2 any refusal above. No catalog is created
    on a refusal that precedes the catalog step.

    This collector proves the manifest mechanics only. It does not run
    any gate, and a complete real collection still needs the R10.7
    artifacts and a green result per supported row; the clean
    Windows 11 exit step stays blocked (see
    docs/evidence/R10.5-full-suite-run.md).
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Version,
    [string]$MatrixPath,
    [string]$ManifestRoot,
    [Parameter(Mandatory)][string]$GateResults,
    [Parameter(Mandatory)][string]$Sbom,
    [Parameter(Mandatory)][string]$Notices,
    [Parameter(Mandatory)][string]$Signing,
    [Parameter(Mandatory)][string]$Checksums,
    [string]$OutputPath,
    [string]$CertificatePath = $env:GANTTCREATOR_SIGNING_PFX_PATH,
    [string]$TimestampServer = $env:GANTTCREATOR_TIMESTAMP_SERVER,
    [switch]$AllowUntrustedChain,
    [switch]$AllowUnsignedCatalog
)

$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
if (-not $MatrixPath) {
    $MatrixPath = Join-Path $repoRoot 'docs/SUPPORTED-OFFICE-MATRIX.md'
}
if (-not $ManifestRoot) {
    $ManifestRoot = Join-Path $repoRoot 'scripts/_artifacts/release-manifest'
}

$hostFreeGateIds = @(
    'G-QUICK', 'G-FULL', 'G-LOCKED', 'G-VULN', 'G-GOLDEN',
    'G-GLYPH', 'G-DETERMINISM', 'G-SIGN', 'G-SBOM', 'G-OFFLINE'
)
$hostScopedGateIds = @('G-OFFICE', 'G-FONT')
$knownGateIds = @($hostScopedGateIds) + @($hostFreeGateIds)

function Refuse {
    param([Parameter(Mandatory)][string]$Message)
    Write-Error $Message -ErrorAction Continue
    exit 2
}

function Get-Sha256Hex {
    param([Parameter(Mandatory)][string]$FilePath)
    (Get-FileHash -LiteralPath $FilePath -Algorithm SHA256 -ErrorAction Stop).Hash.ToLowerInvariant()
}

function Resolve-AgainstRepo {
    param([Parameter(Mandatory)][string]$Path)
    if ([System.IO.Path]::IsPathRooted($Path)) { $Path } else { Join-Path $repoRoot $Path }
}

function Get-Prop {
    param(
        [Parameter(Mandatory)][object]$InputObject,
        [Parameter(Mandatory)][string]$Name
    )
    $prop = $InputObject.PSObject.Properties[$Name]
    if ($null -eq $prop) { $null } else { $prop.Value }
}

function ConvertFrom-MatrixCell {
    param([Parameter(Mandatory)][string]$Cell)
    $trimmed = $Cell.Trim()
    if ($trimmed.StartsWith('`') -and $trimmed.EndsWith('`') -and $trimmed.Length -ge 2) {
        $trimmed = $trimmed.Substring(1, $trimmed.Length - 2).Trim()
    }
    $trimmed
}

# --- Version -------------------------------------------------------------
if ($Version -notmatch '^\d+\.\d+\.\d+([-.+][0-9A-Za-z.-]+)?$') {
    Refuse "collect-release-evidence: version '$Version' is not a semver release version."
}

# --- Matrix --------------------------------------------------------------
$matrixFull = Resolve-AgainstRepo -Path $MatrixPath
if (-not (Test-Path -LiteralPath $matrixFull -PathType Leaf)) {
    Refuse "collect-release-evidence: matrix file not found: $MatrixPath"
}
$matrixLines = [System.IO.File]::ReadAllLines($matrixFull)
$headerIndex = @{}
$matrixRows = @()
foreach ($line in $matrixLines) {
    if (-not $line.StartsWith('|')) { continue }
    $cells = @($line.Trim().Trim('|').Split('|') | ForEach-Object { ConvertFrom-MatrixCell -Cell $_ })
    if ($headerIndex.Count -eq 0) {
        if ($cells -contains 'Host ID') {
            for ($i = 0; $i -lt $cells.Count; $i++) { $headerIndex[$cells[$i]] = $i }
        }
        continue
    }
    if ($cells.Count -ne $headerIndex.Count) { continue }
    $isSeparator = $true
    foreach ($cell in $cells) {
        if ($cell -notmatch '^:?-+:?$') { $isSeparator = $false; break }
    }
    if ($isSeparator) { continue }
    $matrixRows += [ordered]@{
        hostId       = $cells[$headerIndex['Host ID']]
        windowsBuild = $cells[$headerIndex['Windows build']]
        officeBuild  = $cells[$headerIndex['Office build']]
        channel      = $cells[$headerIndex['Channel']]
        bitness      = $cells[$headerIndex['Bitness']]
        result       = $cells[$headerIndex['Result']]
    }
}
if ($headerIndex.Count -eq 0 -or $matrixRows.Count -eq 0) {
    Refuse "collect-release-evidence: no matrix table with a 'Host ID' header was found in $MatrixPath."
}
$seenHosts = @{}
foreach ($row in $matrixRows) {
    if ($seenHosts.ContainsKey($row.hostId)) {
        Refuse "collect-release-evidence: duplicate matrix hostId '$($row.hostId)'."
    }
    $seenHosts[$row.hostId] = $true
    if ($row.result -notin @('supported', 'untested', 'unsupported')) {
        Refuse "collect-release-evidence: matrix host '$($row.hostId)' has unknown result '$($row.result)'."
    }
}
$supportedRows = @($matrixRows | Where-Object { $_.result -eq 'supported' })
if ($supportedRows.Count -eq 0) {
    Refuse 'collect-release-evidence: the matrix has no supported row to collect evidence for.'
}
$recordedRows = @($matrixRows | Where-Object { $_.result -ne 'unsupported' })

# --- Gate results ----------------------------------------------------------
if (-not (Test-Path -LiteralPath $GateResults -PathType Leaf)) {
    Refuse "collect-release-evidence: gate results file not found: $GateResults"
}
try {
    $gateDoc = [System.IO.File]::ReadAllText((Resolve-Path -LiteralPath $GateResults).Path) | ConvertFrom-Json -ErrorAction Stop
} catch {
    Refuse "collect-release-evidence: gate results file is not valid JSON: $GateResults ($($_.Exception.Message))"
}
$gateEntries = if ($gateDoc -is [System.Array]) { @($gateDoc) } else { @(Get-Prop -InputObject $gateDoc -Name 'gates') }
if ($gateEntries.Count -eq 0 -or $null -eq $gateEntries[0]) {
    Refuse 'collect-release-evidence: gate results contain no gates array.'
}
$gateResultsDir = Split-Path -Parent (Resolve-Path -LiteralPath $GateResults).Path

$byIdAndHost = @{}
$byId = @{}
foreach ($entry in $gateEntries) {
    $id = [string](Get-Prop -InputObject $entry -Name 'id')
    if (-not $id) {
        Refuse 'collect-release-evidence: a gate result has no id.'
    }
    if ($id -notin $knownGateIds) {
        Refuse "collect-release-evidence: unknown gate id '$id'."
    }
    $exitCodeProp = Get-Prop -InputObject $entry -Name 'exitCode'
    if ($null -eq $exitCodeProp) {
        Refuse "collect-release-evidence: gate $id has no exitCode."
    }
    $hostId = [string](Get-Prop -InputObject $entry -Name 'hostId')
    $key = "$id|$hostId"
    if ($byIdAndHost.ContainsKey($key)) {
        Refuse "collect-release-evidence: duplicate result for gate $id on host '$hostId'."
    }
    $byIdAndHost[$key] = $entry
    if (-not $byId.ContainsKey($id)) { $byId[$id] = @() }
    $byId[$id] += $entry
    if ([int]$exitCodeProp -ne 0) {
        Refuse "collect-release-evidence: gate $id$(if ($hostId) { " on host '$hostId'" }) failed with exitCode $exitCodeProp; a red gate stops the run."
    }
}

function Get-RequiredGate {
    param(
        [Parameter(Mandatory)][string]$Id,
        [Parameter(Mandatory)][string]$HostId
    )
    $key = "$Id|$HostId"
    if (-not $byIdAndHost.ContainsKey($key)) {
        Refuse "collect-release-evidence: missing $Id result for supported host '$HostId'."
    }
    $byIdAndHost[$key]
}

$requiredGates = @()
foreach ($row in $supportedRows) {
    foreach ($id in $hostScopedGateIds) {
        $requiredGates += Get-RequiredGate -Id $id -HostId $row.hostId
    }
}
foreach ($id in $hostFreeGateIds) {
    if (-not $byId.ContainsKey($id) -or $byId[$id].Count -ne 1) {
        Refuse "collect-release-evidence: missing or duplicate host-free gate result $id (exactly one required)."
    }
    $requiredGates += $byId[$id][0]
}

# --- Artifacts -------------------------------------------------------------
foreach ($artifact in @(
        @{ Name = 'sbom'; Path = $Sbom },
        @{ Name = 'notices'; Path = $Notices },
        @{ Name = 'signing'; Path = $Signing },
        @{ Name = 'checksums'; Path = $Checksums }
    )) {
    if (-not (Test-Path -LiteralPath $artifact.Path -PathType Leaf)) {
        Refuse "collect-release-evidence: missing $($artifact.Name) artifact: $($artifact.Path)"
    }
}
try {
    $null = [System.IO.File]::ReadAllText((Resolve-Path -LiteralPath $Signing).Path) | ConvertFrom-Json -ErrorAction Stop
} catch {
    Refuse "collect-release-evidence: signing artifact is not valid JSON: $Signing ($($_.Exception.Message))"
}

$checksumsFull = (Resolve-Path -LiteralPath $Checksums).Path
$checksumsDir = Split-Path -Parent $checksumsFull
$checksumLines = @([System.IO.File]::ReadAllLines($checksumsFull) | Where-Object { $_ -ne '' })
if ($checksumLines.Count -eq 0) {
    Refuse "collect-release-evidence: checksums file has no entries: $Checksums"
}
foreach ($checksumLine in $checksumLines) {
    if ($checksumLine -notmatch '^([0-9a-f]{64})  (.+)$') {
        Refuse "collect-release-evidence: malformed checksums line: $checksumLine"
    }
    $expectedHash = $Matches[1]
    $listedRelativePath = $Matches[2]
    # Same escape check as install-addin.ps1 Test-Bundle: a rooted path or a
    # '..' segment would hash a file outside the checksums directory.
    if ([System.IO.Path]::IsPathRooted($listedRelativePath) -or $listedRelativePath -split '[\\/]' -contains '..') {
        Refuse "collect-release-evidence: checksums entry escapes the checksums directory: $listedRelativePath"
    }
    $relativePath = $listedRelativePath.Replace('/', '\')
    $listedFile = Join-Path $checksumsDir $relativePath
    if (-not (Test-Path -LiteralPath $listedFile -PathType Leaf)) {
        Refuse "collect-release-evidence: checksums entry names a missing file: $listedRelativePath"
    }
    $actualHash = Get-Sha256Hex -FilePath $listedFile
    if ($actualHash -ne $expectedHash) {
        Refuse "collect-release-evidence: checksum mismatch for ${listedRelativePath}: record $expectedHash, file $actualHash."
    }
}

# --- Report hashes -----------------------------------------------------------
$manifestGates = @()
foreach ($entry in $requiredGates) {
    $reportPath = [string](Get-Prop -InputObject $entry -Name 'reportPath')
    $reportSha256 = $null
    if ($reportPath) {
        $reportFull = if ([System.IO.Path]::IsPathRooted($reportPath)) {
            $reportPath
        } else {
            Join-Path $gateResultsDir $reportPath
        }
        if (-not (Test-Path -LiteralPath $reportFull -PathType Leaf)) {
            Refuse "collect-release-evidence: gate $(Get-Prop -InputObject $entry -Name 'id') report file not found: $reportPath"
        }
        $reportSha256 = Get-Sha256Hex -FilePath $reportFull
    }
    $manifestGates += [ordered]@{
        id             = [string](Get-Prop -InputObject $entry -Name 'id')
        hostId         = [string](Get-Prop -InputObject $entry -Name 'hostId')
        command        = [string](Get-Prop -InputObject $entry -Name 'command')
        startedAtUtc   = [string](Get-Prop -InputObject $entry -Name 'startedAtUtc')
        finishedAtUtc  = [string](Get-Prop -InputObject $entry -Name 'finishedAtUtc')
        exitCode       = [int](Get-Prop -InputObject $entry -Name 'exitCode')
        reportPath     = $reportPath
        reportSha256   = $reportSha256
    }
}

# --- Commit ------------------------------------------------------------------
$commit = (& git -C $repoRoot rev-parse HEAD 2>$null)
if ($LASTEXITCODE -ne 0 -or [string]$commit -notmatch '^[0-9a-f]{40}$') {
    Refuse 'collect-release-evidence: could not resolve a 40-hex HEAD commit from the repository.'
}
$commit = ([string]$commit).Trim()

# --- Manifest ------------------------------------------------------------------
$manifestMatrix = @()
foreach ($row in $recordedRows) {
    $gatesForRow = if ($row.result -eq 'supported') {
        @($hostScopedGateIds) + @($hostFreeGateIds)
    } else {
        @()
    }
    $manifestMatrix += [ordered]@{
        hostId       = $row.hostId
        windowsBuild = $row.windowsBuild
        officeBuild  = $row.officeBuild
        channel      = $row.channel
        bitness      = $row.bitness
        result       = $row.result
        gates        = @($gatesForRow)
    }
}

$manifest = [ordered]@{
    schemaVersion  = 1
    releaseVersion = $Version
    commit         = $commit
    generatedAtUtc = [DateTime]::UtcNow.ToString('o')
    matrix         = @($manifestMatrix)
    gates          = @($manifestGates)
    artifacts      = [ordered]@{
        checksums = [ordered]@{ path = $Checksums; sha256 = (Get-Sha256Hex -FilePath $Checksums) }
    }
    sbom           = [ordered]@{ path = $Sbom; sha256 = (Get-Sha256Hex -FilePath $Sbom) }
    notices        = [ordered]@{ path = $Notices; sha256 = (Get-Sha256Hex -FilePath $Notices) }
    signing        = [ordered]@{ path = $Signing; sha256 = (Get-Sha256Hex -FilePath $Signing) }
}

$manifestRootFull = Resolve-AgainstRepo -Path $ManifestRoot
if (-not (Test-Path -LiteralPath $manifestRootFull)) {
    $null = New-Item -ItemType Directory -Path $manifestRootFull -Force
}
$outputFull = if ($OutputPath) {
    if ([System.IO.Path]::IsPathRooted($OutputPath)) { $OutputPath } else { Join-Path (Get-Location).Path $OutputPath }
} else {
    Join-Path $manifestRootFull 'evidence.json'
}
$outputDir = Split-Path -Parent $outputFull
if ($outputDir -and -not (Test-Path -LiteralPath $outputDir)) {
    $null = New-Item -ItemType Directory -Path $outputDir -Force
}
$manifestJson = ConvertTo-Json -InputObject $manifest -Depth 6
[System.IO.File]::WriteAllText($outputFull, $manifestJson + "`n", [System.Text.UTF8Encoding]::new($false))

# --- Catalog, signing, verification ---------------------------------------------
$catalogPath = Join-Path $manifestRootFull 'evidence.cat'
if (Test-Path -LiteralPath $catalogPath) {
    Remove-Item -LiteralPath $catalogPath -Force
}
# Finding 8: evidence.json is written before the catalog because the catalog
# must cover it, so a later signing/verification failure removes it together
# with the (unsigned or unverified) catalog instead of leaving a
# success-looking manifest on disk. Smaller than deferring the manifest,
# which would drop evidence.json from the catalog's coverage.
function Remove-EvidenceResidue {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param()
    foreach ($residue in @($catalogPath, $outputFull, (Join-Path $manifestRootFull 'catalog-signing.json'))) {
        if ((Test-Path -LiteralPath $residue -PathType Leaf) -and $PSCmdlet.ShouldProcess($residue, 'Remove evidence residue')) {
            Remove-Item -LiteralPath $residue -Force -ErrorAction SilentlyContinue
        }
    }
}
try {
    $null = New-FileCatalog -CatalogVersion 2 -Path $manifestRootFull -CatalogFilePath $catalogPath -ErrorAction Stop
} catch {
    Remove-EvidenceResidue
    Refuse "collect-release-evidence: New-FileCatalog failed: $($_.Exception.Message)"
}

if ($AllowUnsignedCatalog) {
    Write-Output 'collect-release-evidence: catalog left unsigned (-AllowUnsignedCatalog; test/development path only).'
} else {
    $signScript = Join-Path $PSScriptRoot 'sign-release.ps1'
    $signArgs = @(
        '-NoProfile', '-File', $signScript,
        '-Path', $catalogPath,
        '-EvidencePath', (Join-Path $manifestRootFull 'catalog-signing.json')
    )
    if ($CertificatePath) { $signArgs += @('-CertificatePath', $CertificatePath) }
    if ($TimestampServer) { $signArgs += @('-TimestampServer', $TimestampServer) }
    if ($AllowUntrustedChain) { $signArgs += '-AllowUntrustedChain' }
    & pwsh @signArgs | ForEach-Object { Write-Output $_ }
    if ($LASTEXITCODE -ne 0) {
        Remove-EvidenceResidue
        Refuse "collect-release-evidence: catalog signing failed (sign-release.ps1 exit $LASTEXITCODE)."
    }
    try {
        $sig = Get-AuthenticodeSignature -FilePath $catalogPath -ErrorAction Stop
    } catch {
        Remove-EvidenceResidue
        Refuse "collect-release-evidence: Get-AuthenticodeSignature failed: $($_.Exception.Message)"
    }
    if (-not $sig.SignerCertificate) {
        Remove-EvidenceResidue
        Refuse 'collect-release-evidence: catalog signature verification returned no signer certificate.'
    }
    if (-not $AllowUntrustedChain -and [string]$sig.Status -ne 'Valid') {
        Remove-EvidenceResidue
        Refuse "collect-release-evidence: catalog signature status is $([string]$sig.Status), expected Valid in release mode."
    }
}

try {
    $catalogResult = Test-FileCatalog -Detailed -CatalogFilePath $catalogPath -Path $manifestRootFull -ErrorAction Stop
} catch {
    Remove-EvidenceResidue
    Refuse "collect-release-evidence: Test-FileCatalog failed: $($_.Exception.Message)"
}
if ([string]$catalogResult.Status -ne 'Valid') {
    Remove-EvidenceResidue
    Refuse "collect-release-evidence: Test-FileCatalog status is $([string]$catalogResult.Status), expected Valid."
}

Write-Output "collect-release-evidence: wrote $outputFull and verified catalog $catalogPath (schemaVersion 1, version $Version, commit $commit)."
exit 0
