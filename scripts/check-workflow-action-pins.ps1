#requires -Version 7
<#
.SYNOPSIS
    Fails (exit 2) unless every remote action in every workflow file is
    pinned to a full 40-hex commit SHA.

.DESCRIPTION
    Parses every .github/workflows/*.yml file (-WorkflowsPath overrides
    the directory, for tests). Every `uses:` value for a remote action
    must match ^[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+@[0-9a-f]{40}$; a local
    `uses: ./...` action is allowed. Anything else - a mutable tag such
    as @v7, a branch, or a short SHA - fails with the file and line. A
    workflow file with no `uses:` at all is not a failure, but a
    directory with no workflow files is (nothing to check proves
    nothing). A trailing YAML comment after the value (for example the
    tag a SHA was resolved from) is not part of the value.

    Exit 0 when every remote action is SHA-pinned; exit 2 on any
    unpinned action or missing input.
#>

[CmdletBinding()]
param(
    [string]$RepoRoot,
    [string]$WorkflowsPath
)

$ErrorActionPreference = 'Stop'

$scriptRoot = Split-Path -Parent $PSCommandPath
if ([string]::IsNullOrWhiteSpace($RepoRoot)) {
    $RepoRoot = Split-Path -Parent $scriptRoot
}
if ([string]::IsNullOrWhiteSpace($WorkflowsPath)) {
    $WorkflowsPath = Join-Path $RepoRoot '.github/workflows'
}

function Refuse {
    param([Parameter(Mandatory)][string]$Message)
    Write-Error $Message -ErrorAction Continue
    exit 2
}

if (-not (Test-Path -LiteralPath $WorkflowsPath -PathType Container)) {
    Refuse "check-workflow-action-pins: workflows directory not found: $WorkflowsPath"
}

$workflowFiles = @(Get-ChildItem -LiteralPath $WorkflowsPath -Filter '*.yml' -File -ErrorAction Stop |
        Sort-Object -Property Name)
if ($workflowFiles.Count -eq 0) {
    Refuse "check-workflow-action-pins: no workflow files (*.yml) found under $WorkflowsPath"
}

$pinPattern = '^[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+@[0-9a-f]{40}$'
$failures = [System.Collections.Generic.List[string]]::new()
$checked = 0

foreach ($workflowFile in $workflowFiles) {
    $lines = @(Get-Content -LiteralPath $workflowFile.FullName -Encoding utf8 -ErrorAction Stop)
    for ($i = 0; $i -lt $lines.Count; $i++) {
        $line = $lines[$i]
        # Full-line comments never declare an action.
        if ($line -match '^\s*#') { continue }
        if ($line -notmatch '^\s*-?\s*uses:\s*(?<value>\S+)') { continue }
        $value = $Matches['value'].Trim('"', "'")
        $checked++
        if ($value.StartsWith('./')) { continue }
        if ($value -notmatch $pinPattern) {
            $failures.Add("$($workflowFile.Name):$($i + 1): action '$value' is not pinned to a full 40-hex commit SHA")
        }
    }
}

if ($failures.Count -gt 0) {
    foreach ($failure in $failures) {
        Write-Error "check-workflow-action-pins: $failure" -ErrorAction Continue
    }
    exit 2
}

Write-Host "check-workflow-action-pins: OK ($checked action reference(s) in $($workflowFiles.Count) workflow file(s) are SHA-pinned or local)."
exit 0
