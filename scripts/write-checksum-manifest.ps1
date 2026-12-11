#requires -Version 7
<#
.SYNOPSIS
    Writes the R10.2 SHA-256 checksum manifest for a set of shipped files.

.DESCRIPTION
    The single writer used by compare-release-builds.ps1 and the release
    pipeline, so the format cannot drift (R10.2 D3).

    Format: UTF-8 without BOM, LF line endings, one entry per file,
    `<64 lowercase hex SHA-256>  <path relative to -Root>` with exactly
    two spaces, sorted by relative path using ordinal comparison, and a
    trailing newline. No header line and no timestamp inside the file,
    so the checksum bytes stay reproducible; the timestamp lives in
    version.json beside it. Relative paths use forward slashes.

    Refusals exit 2: an empty file set, a duplicate relative path, a
    file outside -Root, or a missing file.

    Exit 0 on success; 2 on any refusal above.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Root,
    # Not Mandatory: an empty set must reach the refusal below and exit 2,
    # not die in parameter binding with exit 1.
    [string[]]$Path,
    [Parameter(Mandatory)][string]$OutputPath
)

$ErrorActionPreference = 'Stop'

function Refuse {
    param([Parameter(Mandatory)][string]$Message)
    Write-Error $Message -ErrorAction Continue
    exit 2
}

if (-not $Path -or $Path.Count -eq 0) {
    Refuse 'write-checksum-manifest: refusing an empty file set.'
}

try {
    $rootFull = (Resolve-Path -LiteralPath $Root -ErrorAction Stop).Path
} catch {
    Refuse "write-checksum-manifest: root not found: $Root"
}

$entries = @{}
foreach ($candidate in $Path) {
    if (-not (Test-Path -LiteralPath $candidate -PathType Leaf)) {
        Refuse "write-checksum-manifest: file not found: $candidate"
    }
    $fileFull = (Resolve-Path -LiteralPath $candidate -ErrorAction Stop).Path
    $relative = [System.IO.Path]::GetRelativePath($rootFull, $fileFull)
    if ([System.IO.Path]::IsPathRooted($relative) -or $relative -eq '..' -or $relative.StartsWith("..\")) {
        Refuse "write-checksum-manifest: file is outside the root: $candidate"
    }
    $relative = $relative.Replace('\', '/')
    if ($entries.ContainsKey($relative)) {
        Refuse "write-checksum-manifest: duplicate path: $relative"
    }
    $hash = (Get-FileHash -LiteralPath $fileFull -Algorithm SHA256 -ErrorAction Stop).Hash.ToLowerInvariant()
    $entries[$relative] = $hash
}

$sortedPaths = [System.Collections.Generic.List[string]]::new()
foreach ($key in $entries.Keys) { $sortedPaths.Add($key) }
$sortedPaths.Sort([System.StringComparer]::Ordinal)

$lines = foreach ($relative in $sortedPaths) {
    "$($entries[$relative])  $relative"
}
$content = ($lines -join "`n") + "`n"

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

Write-Output "write-checksum-manifest: wrote $($sortedPaths.Count) entr$(if ($sortedPaths.Count -eq 1) { 'y' } else { 'ies' }) to $outputFull"
exit 0
