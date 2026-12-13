#requires -Version 5.1
<#
.SYNOPSIS
    Per-user install, update, rollback and uninstall of the packed XLL (R10.4).

.DESCRIPTION
    Implements the R10.4 per-user layout under -Root (default
    %LOCALAPPDATA%\GanttCreator): one immutable version folder per release,
    a `current` directory junction (or a copied folder where a junction is
    unavailable) pointing at the active version, and an atomically written
    install.json (version, sourceSha256, installedAtUtc, previousVersion,
    registration). No file is written under Program Files, a machine-wide
    Office add-in directory, or the Office installation directory, and no
    workbook is ever opened, edited or deleted: `_GanttCreatorConfig` is
    workbook content and remains with the user's file.

    Registration route (a) is the default and the only route this script
    performs: it prints the stable `current\GanttCreator.AddIn-AddIn64-packed.xll`
    path for the user to open from a narrowly scoped trusted location and
    records registration "user-opened" in install.json. Route (b), a
    per-user Excel add-in registration entry, is implemented only with the
    named Microsoft primary source recorded in the same change; until that
    source is recorded, -Register and -Unregister refuse rather than
    invent a key path or value.

    The bundle is verified before any machine change: checksums.sha256
    (the R10.2 format written by write-checksum-manifest.ps1) must match
    every listed file and must list the XLL, version.json must parse, and
    the XLL's FileVersionInfo.FileVersion must equal version.json's
    fileVersion. A mismatch exits 2 with zero machine changes. Rollback
    with no recorded previous version exits 3 and changes nothing.

    Runtime prerequisite (measured on a clean Windows 11 PC, 2026-12-13):
    the packed XLL requests Microsoft.NETCore.App 10.0.0 and
    Microsoft.WindowsDesktop.App 10.0.0 with LatestMinor roll-forward, so
    the .NET 10 Desktop Runtime x64 must be installed first (the
    windowsdesktop-runtime-10.0.x-win-x64.exe installer; the x86 installer
    and per-user dotnet-install/profile installs do not satisfy the
    loader). Install and Update refuse (exit 2, zero machine changes) when
    no 10.x Microsoft.WindowsDesktop.App shared framework or no
    host\fxr\10.x\hostfxr.dll is found under -DotNetRoot (default
    %ProgramFiles%\dotnet), or when DOTNET_ROOT is set to a different path
    than the effective -DotNetRoot (the loader searches DOTNET_ROOT first
    for hostfxr; clear it or point it at the machine root and restart
    Excel). Rollback and Uninstall deliberately do not check: cleanup must
    stay available on a machine whose runtime was removed. Note the
    Excel-DNA 1.9 loader's prompt mentioning ".NET Desktop Runtime 6.0.2"
    means no hostfxr was found by the loader search (DOTNET_ROOT env,
    registry InstalledVersions, Program Files) - which includes x86-only
    and per-user installs; installing 6.0.2 alone is not sufficient for
    this add-in. -CheckRuntime prints the DOTNET_ROOT value, hostfxr
    presence, the Test-DotNet10DesktopRuntime result and the shared
    framework listing, changes nothing, and exits 0.

    Exit codes: 0 success (including -WhatIf and -CheckRuntime, which
    change nothing);
    2 bundle verification failure, missing .NET 10 Desktop Runtime, bad
    usage, or a refused -Register / -Unregister; 3 rollback with no
    recorded previous version (or its folder missing).
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [string]$Install,
    [string]$Update,
    [switch]$Rollback,
    [switch]$Uninstall,
    [switch]$Register,
    [switch]$Unregister,
    [switch]$CheckRuntime,
    [string]$Root = '',
    [string]$DotNetRoot = '',
    [switch]$RemoveLogs
)

$ErrorActionPreference = 'Stop'
$script:xllName = 'GanttCreator.AddIn-AddIn64-packed.xll'
# The win-x64 SkiaSharp native library must sit beside the XLL: the packed
# native resource does not resolve through SkiaSharp's loader (ADR-0071;
# measured live 2026-12-13 on a clean PC — PNG export fails without it).
$script:nativeRelativePath = 'runtimes/win-x64/native/libSkiaSharp.dll'
$script:nativeName = 'libSkiaSharp.dll'

function Refuse {
    param(
        [Parameter(Mandatory)][string]$Message,
        [Parameter(Mandatory)][int]$Code
    )
    Write-Error $Message -ErrorAction Continue
    exit $Code
}

function Test-LiteralPath {
    # PS 5.1 Test-Path -LiteralPath THROWS ArgumentException ("Illegal
    # characters in path.") for a path containing an illegal character, where
    # PS7 returns $false (measured 2026-12-13: '...bundle|pipe' under
    # powershell.exe 5.1.26100.9818 vs pwsh 7.7.1). A path that cannot be
    # probed is not present, so a throw is reported as $false and the
    # caller's typed Refuse fires instead of a raw terminating error.
    param(
        [Parameter(Mandatory)][string]$Path,
        [ValidateSet('Any', 'Leaf', 'Container')][string]$PathType = 'Any'
    )
    try {
        if ($PathType -eq 'Any') {
            Test-Path -LiteralPath $Path -ErrorAction Stop
        } else {
            Test-Path -LiteralPath $Path -PathType $PathType -ErrorAction Stop
        }
    } catch {
        $false
    }
}
function Get-DotNet10HostFxrPath {
    param([Parameter(Mandatory)][string]$DotNetRootPath)
    $hostFxrPath = Join-Path $DotNetRootPath 'host\fxr'
    if (-not (Test-LiteralPath -Path $hostFxrPath -PathType Container)) { return $null }
    foreach ($dir in @(Get-ChildItem -LiteralPath $hostFxrPath -Directory -ErrorAction Stop)) {
        if ($dir.Name -match '^10\.\d+\.\d+$') {
            $candidate = Join-Path $dir.FullName 'hostfxr.dll'
            if (Test-LiteralPath -Path $candidate -PathType Leaf) { return $candidate }
        }
    }
    $null
}

function Test-DotNet10DesktopRuntime {
    param([Parameter(Mandatory)][string]$DotNetRootPath)
    $sharedPath = Join-Path $DotNetRootPath 'shared\Microsoft.WindowsDesktop.App'
    if (-not (Test-LiteralPath -Path $sharedPath -PathType Container)) { return $false }
    $hasShared10 = $false
    foreach ($dir in @(Get-ChildItem -LiteralPath $sharedPath -Directory -ErrorAction Stop)) {
        if ($dir.Name -match '^10\.\d+\.\d+$') { $hasShared10 = $true; break }
    }
    if (-not $hasShared10) { return $false }
    $null -ne (Get-DotNet10HostFxrPath -DotNetRootPath $DotNetRootPath)
}

function Test-DotNetRootMatchesEnv {
    param([Parameter(Mandatory)][string]$EffectiveRoot)
    if ([string]::IsNullOrWhiteSpace($env:DOTNET_ROOT)) { return $true }
    $envRoot = $env:DOTNET_ROOT.Trim() -replace '[\\/]+$', ''
    $effective = $EffectiveRoot.Trim() -replace '[\\/]+$', ''
    [string]::Equals($envRoot, $effective, [System.StringComparison]::OrdinalIgnoreCase)
}

function Get-Sha256Hex {
    param([Parameter(Mandatory)][string]$FilePath)
    (Get-FileHash -LiteralPath $FilePath -Algorithm SHA256 -ErrorAction Stop).Hash.ToLowerInvariant()
}

function Read-InstallRecord {
    param([Parameter(Mandatory)][string]$RootPath)
    $recordPath = Join-Path $RootPath 'install.json'
    if (-not (Test-LiteralPath -Path $recordPath -PathType Leaf)) { return $null }
    try {
        Get-Content -LiteralPath $recordPath -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
    } catch {
        $null
    }
}

function Write-InstallRecord {
    param(
        [Parameter(Mandatory)][string]$RootPath,
        [Parameter(Mandatory)][object]$Record
    )
    if (-not (Test-LiteralPath -Path $RootPath)) {
        $null = New-Item -ItemType Directory -Path $RootPath -Force
    }
    $tempPath = Join-Path $RootPath 'install.json.tmp'
    $json = ConvertTo-Json -InputObject $Record -Depth 5
    [System.IO.File]::WriteAllText($tempPath, $json + "`n", [System.Text.UTF8Encoding]::new($false))
    Move-Item -LiteralPath $tempPath -Destination (Join-Path $RootPath 'install.json') -Force
}

function Remove-CurrentLink {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([Parameter(Mandatory)][string]$CurrentPath)
    if (-not $PSCmdlet.ShouldProcess($CurrentPath, 'Remove current link')) { return }
    $item = Get-Item -LiteralPath $CurrentPath -Force -ErrorAction Stop
    if ($item.LinkType) {
        # Deleting a junction through Remove-Item -Recurse can follow the
        # link into the target version folder; delete the link itself.
        [System.IO.Directory]::Delete($CurrentPath)
    } else {
        Remove-Item -LiteralPath $CurrentPath -Recurse -Force
    }
}

function Set-CurrentTarget {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory)][string]$RootPath,
        [Parameter(Mandatory)][string]$TargetDir
    )
    if (-not $PSCmdlet.ShouldProcess($TargetDir, 'Point current at target')) { return }
    $currentPath = Join-Path $RootPath 'current'
    if (Test-LiteralPath -Path $currentPath) {
        Remove-CurrentLink -CurrentPath $currentPath
    }
    try {
        $null = New-Item -ItemType Junction -Path $currentPath -Target $TargetDir -ErrorAction Stop
    } catch {
        Copy-Item -LiteralPath $TargetDir -Destination $currentPath -Recurse -ErrorAction Stop
    }
}

function Test-Bundle {
    param([Parameter(Mandatory)][string]$BundlePath)
    if (-not (Test-LiteralPath -Path $BundlePath -PathType Container)) {
        Refuse "install-addin: bundle not found: $BundlePath" 2
    }
    $checksumsPath = Join-Path $BundlePath 'checksums.sha256'
    if (-not (Test-LiteralPath -Path $checksumsPath -PathType Leaf)) {
        Refuse "install-addin: bundle has no checksums.sha256: $BundlePath" 2
    }
    $versionPath = Join-Path $BundlePath 'version.json'
    if (-not (Test-LiteralPath -Path $versionPath -PathType Leaf)) {
        Refuse "install-addin: bundle has no version.json: $BundlePath" 2
    }
    try {
        $versionJson = Get-Content -LiteralPath $versionPath -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
    } catch {
        Refuse "install-addin: version.json does not parse: $($_.Exception.Message)" 2
    }
    $version = [string]$versionJson.version
    $fileVersion = [string]$versionJson.fileVersion
    if (-not $version -or $version -eq '.' -or $version -eq '..' -or $version -match '[\\/]') {
        Refuse "install-addin: version.json version is missing or unsafe: '$version'" 2
    }
    if (-not $fileVersion) {
        Refuse 'install-addin: version.json fileVersion is missing.' 2
    }
    $xllPath = Join-Path $BundlePath $script:xllName
    if (-not (Test-LiteralPath -Path $xllPath -PathType Leaf)) {
        Refuse "install-addin: bundle does not contain $($script:xllName): $BundlePath" 2
    }

    $listed = @{}
    foreach ($line in @(Get-Content -LiteralPath $checksumsPath -ErrorAction Stop)) {
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        if ($line -notmatch '^([0-9a-fA-F]{64})  (.+)$') {
            Refuse "install-addin: malformed checksums.sha256 line: $line" 2
        }
        $expectedHash = $Matches[1].ToLowerInvariant()
        $relative = $Matches[2].Trim()
        if ([System.IO.Path]::IsPathRooted($relative) -or $relative -split '[\\/]' -contains '..') {
            Refuse "install-addin: checksums.sha256 path escapes the bundle: $relative" 2
        }
        $listed[$relative] = $expectedHash
    }
    if (-not $listed.ContainsKey($script:xllName)) {
        Refuse "install-addin: checksums.sha256 does not list $($script:xllName)." 2
    }
    $listedNormalized = @{}
    foreach ($key in @($listed.Keys)) {
        $listedNormalized[$key -replace '\\', '/'] = $listed[$key]
    }
    if (-not $listedNormalized.ContainsKey($script:nativeRelativePath)) {
        Refuse "install-addin: checksums.sha256 does not list $($script:nativeRelativePath) (the SkiaSharp native library PNG export needs beside the XLL)." 2
    }
    $nativePath = Join-Path $BundlePath ($script:nativeRelativePath -replace '/', '\')
    if (-not (Test-LiteralPath -Path $nativePath -PathType Leaf)) {
        Refuse "install-addin: bundle does not contain $($script:nativeRelativePath): $BundlePath" 2
    }
    foreach ($relative in @($listed.Keys)) {
        $candidate = Join-Path $BundlePath ($relative -replace '/', '\')
        if (-not (Test-LiteralPath -Path $candidate -PathType Leaf)) {
            Refuse "install-addin: checksums.sha256 lists a missing file: $relative" 2
        }
        if ((Get-Sha256Hex -FilePath $candidate) -ne $listed[$relative]) {
            Refuse "install-addin: checksum mismatch for $relative." 2
        }
    }

    $actualFileVersion = [string](Get-Item -LiteralPath $xllPath -ErrorAction Stop).VersionInfo.FileVersion
    if ($actualFileVersion -ne $fileVersion) {
        Refuse "install-addin: FileVersion mismatch: the XLL reports '$actualFileVersion' but version.json fileVersion is '$fileVersion'." 2
    }

    [pscustomobject]@{
        Version     = $version
        FileVersion = $fileVersion
        XllPath     = $xllPath
        XllSha256   = (Get-Sha256Hex -FilePath $xllPath)
        NativePath  = $nativePath
    }
}

if (-not $DotNetRoot) {
    $DotNetRoot = Join-Path $env:ProgramFiles 'dotnet'
}

if ($CheckRuntime -and ($Install -or $Update -or $Rollback -or $Uninstall -or $Register -or $Unregister)) {
    Refuse 'install-addin: -CheckRuntime cannot be combined with an action switch.' 2
}

if ($CheckRuntime) {
    $envRootDisplay = if ([string]::IsNullOrWhiteSpace($env:DOTNET_ROOT)) { '(not set)' } else { $env:DOTNET_ROOT }
    Write-Output "install-addin: DOTNET_ROOT: $envRootDisplay"
    Write-Output "install-addin: DotNetRoot: $DotNetRoot"
    $hostFxrPath = Get-DotNet10HostFxrPath -DotNetRootPath $DotNetRoot
    if ($hostFxrPath) {
        Write-Output "install-addin: hostfxr (x64): present ($hostFxrPath)"
    } else {
        Write-Output "install-addin: hostfxr (x64): absent (no host\fxr\10.x\hostfxr.dll under $DotNetRoot)"
    }
    $runtimePresent = Test-DotNet10DesktopRuntime -DotNetRootPath $DotNetRoot
    if ($runtimePresent) {
        Write-Output "install-addin: Test-DotNet10DesktopRuntime: present (True)"
    } else {
        Write-Output "install-addin: Test-DotNet10DesktopRuntime: absent (False)"
    }
    $sharedPath = Join-Path $DotNetRoot 'shared\Microsoft.WindowsDesktop.App'
    if (Test-LiteralPath -Path $sharedPath -PathType Container) {
        $sharedNames = @(Get-ChildItem -LiteralPath $sharedPath -Directory -ErrorAction Stop | Select-Object -ExpandProperty Name)
        Write-Output "install-addin: shared\Microsoft.WindowsDesktop.App: $($sharedNames -join ', ')"
    } else {
        Write-Output "install-addin: shared\Microsoft.WindowsDesktop.App: (absent)"
    }
    exit 0
}

if ($Register -or $Unregister) {
    Refuse 'install-addin: route (b) registration refuses until the named Microsoft primary source fixing the key path, value names and values is recorded; route (a), the user-opened stable current XLL path, is the default.' 2
}

$actions = @()
if ($Install) { $actions += 'Install' }
if ($Update) { $actions += 'Update' }
if ($Rollback) { $actions += 'Rollback' }
if ($Uninstall) { $actions += 'Uninstall' }
if ($actions.Count -ne 1) {
    Refuse 'install-addin: pass exactly one of -Install <bundlePath>, -Update <bundlePath>, -Rollback or -Uninstall.' 2
}

if (-not $Root) {
    $Root = Join-Path $env:LOCALAPPDATA 'GanttCreator'
}

if (-not $DotNetRoot) {
    $DotNetRoot = Join-Path $env:ProgramFiles 'dotnet'
}

if ($Install -or $Update) {
    $bundlePath = if ($Install) { $Install } else { $Update }
    if (-not (Test-DotNetRootMatchesEnv -EffectiveRoot $DotNetRoot)) {
        Refuse "install-addin: DOTNET_ROOT is set to '$env:DOTNET_ROOT' but the effective .NET root is '$DotNetRoot'. The Excel-DNA loader searches DOTNET_ROOT first for hostfxr, so a mismatched DOTNET_ROOT hides the .NET 10 Desktop Runtime x64. Clear DOTNET_ROOT or point it at '$DotNetRoot' (the machine root), restart Excel, and run the installer again." 2
    }
    $verified = Test-Bundle -BundlePath $bundlePath
    if (-not (Test-DotNet10DesktopRuntime -DotNetRootPath $DotNetRoot)) {
        Refuse "install-addin: .NET 10 Desktop Runtime (x64) is not installed (no Microsoft.WindowsDesktop.App 10.x shared framework and host\fxr\10.x\hostfxr.dll under $DotNetRoot). Gantt Creator requires it before the XLL can load; install windowsdesktop-runtime-10.0.x-win-x64.exe from https://dotnet.microsoft.com/en-us/download/dotnet/10.0 and run the installer again. A loader prompt mentioning '.NET Desktop Runtime 6.0.2' means no hostfxr was found by the loader search (DOTNET_ROOT env, registry InstalledVersions, Program Files), which includes x86-only and per-user installs; installing 6.0.2 alone is not sufficient." 2
    }
    if ($WhatIfPreference) {
        Write-Output "WhatIf: would install version $($verified.Version) from $bundlePath under $Root and repoint current."
        exit 0
    }
    $existing = Read-InstallRecord -RootPath $Root
    $previousVersion = if ($existing) { [string]$existing.version } else { $null }
    $versionDir = Join-Path $Root $verified.Version
    $null = New-Item -ItemType Directory -Path $versionDir -Force
    $installedXll = Join-Path $versionDir $script:xllName
    Copy-Item -LiteralPath $verified.XllPath -Destination $installedXll -Force
    # The SkiaSharp native library sits beside the XLL (ADR-0071): the packed
    # native resource does not resolve through SkiaSharp's loader, so PNG
    # export needs this loose copy next to the XLL.
    $installedNative = Join-Path $versionDir $script:nativeName
    Copy-Item -LiteralPath $verified.NativePath -Destination $installedNative -Force
    # The bundle was checksum-verified above and the user explicitly chose
    # to install it, so strip any Mark of the Web from the installed copies.
    # Excel blocks MOTW add-in files as untrusted with no trust option in
    # the dialog (Microsoft Learn, "Macros from the internet are blocked
    # by default in Office"); Unblock-File removes only these copies'
    # Zone.Identifier streams. It does not weaken Trust Center globally.
    Unblock-File -LiteralPath $installedXll -ErrorAction Stop
    Unblock-File -LiteralPath $installedNative -ErrorAction Stop
    Set-CurrentTarget -RootPath $Root -TargetDir $versionDir
    Write-InstallRecord -RootPath $Root -Record ([ordered]@{
        version         = $verified.Version
        sourceSha256    = $verified.XllSha256
        installedAtUtc  = [DateTime]::UtcNow.ToString('o')
        previousVersion = $previousVersion
        registration    = 'user-opened'
    })
    $stablePath = Join-Path (Join-Path $Root 'current') $script:xllName
    Write-Output "install-addin: installed version $($verified.Version) under $Root."
    Write-Output "install-addin: route (a) - in Excel, add $Root to File > Options > Trust Center > Trust Center Settings > Trusted Locations (tick 'Subfolders of this location are also trusted'), then open $stablePath and accept the add-in prompt. If Excel instead reports the add-in source as blocked/untrusted with no trust option, the file still carries a Mark of the Web: close Excel, right-click the XLL > Properties > Unblock (or run Unblock-File on it), then reopen."
    exit 0
}

if ($Rollback) {
    $record = Read-InstallRecord -RootPath $Root
    if (-not $record -or -not $record.previousVersion) {
        Refuse 'install-addin: rollback refused: no previous version is recorded in install.json.' 3
    }
    $previousVersion = [string]$record.previousVersion
    $targetDir = Join-Path $Root $previousVersion
    if (-not (Test-LiteralPath -Path $targetDir -PathType Container)) {
        Refuse "install-addin: rollback refused: the previous version folder is missing: $targetDir" 3
    }
    if ($WhatIfPreference) {
        Write-Output "WhatIf: would roll back from $($record.version) to $previousVersion under $Root."
        exit 0
    }
    Set-CurrentTarget -RootPath $Root -TargetDir $targetDir
    $targetXll = Join-Path $targetDir $script:xllName
    $sourceSha256 = if (Test-LiteralPath -Path $targetXll -PathType Leaf) { Get-Sha256Hex -FilePath $targetXll } else { [string]$record.sourceSha256 }
    Write-InstallRecord -RootPath $Root -Record ([ordered]@{
        version         = $previousVersion
        sourceSha256    = $sourceSha256
        installedAtUtc  = [DateTime]::UtcNow.ToString('o')
        previousVersion = [string]$record.version
        registration    = [string]$record.registration
    })
    Write-Output "install-addin: rolled back to version $previousVersion under $Root."
    exit 0
}

# Uninstall: the only remaining action.
# Identity guard (Finding 3, N1): uninstall deletes every directory under
# -Root except logs/current, so -Root must recognisably be an install root
# first. Existence of a file named install.json is not enough: parse it with
# Read-InstallRecord (which returns $null for a missing or malformed record)
# and require a recorded version whose folder exists directly under -Root.
# Otherwise refuse with zero deletions rather than treating an arbitrary
# folder (e.g. %LOCALAPPDATA%, or one holding an unrelated install.json) as
# an install root.
$installRecord = Read-InstallRecord -RootPath $Root
$recordVersion = if ($installRecord) { [string]$installRecord.version } else { '' }
if (-not $recordVersion -or $recordVersion -match '[\\/]' -or
    -not (Test-LiteralPath -Path (Join-Path $Root $recordVersion) -PathType Container)) {
    Refuse "install-addin: uninstall refused: $Root is not an install root (no valid install.json recording an installed version folder under it); nothing was deleted." 2
}
if ($WhatIfPreference) {
    Write-Output "WhatIf: would remove current, every version folder and install.json under $Root$(if ($RemoveLogs) { ' and logs' })."
    exit 0
}
$currentPath = Join-Path $Root 'current'
if (Test-LiteralPath -Path $currentPath) {
    Remove-CurrentLink -CurrentPath $currentPath
}
if (Test-LiteralPath -Path $Root -PathType Container) {
    foreach ($dir in @(Get-ChildItem -LiteralPath $Root -Directory -Force -ErrorAction Stop)) {
        if ($dir.Name -notin @('logs', 'current')) {
            Remove-Item -LiteralPath $dir.FullName -Recurse -Force
        }
    }
}
$recordPath = Join-Path $Root 'install.json'
if (Test-LiteralPath -Path $recordPath -PathType Leaf) {
    Remove-Item -LiteralPath $recordPath -Force
}
if ($RemoveLogs) {
    $logsPath = Join-Path $Root 'logs'
    if (Test-LiteralPath -Path $logsPath) {
        Remove-Item -LiteralPath $logsPath -Recurse -Force
    }
}
Write-Output "install-addin: uninstalled under $Root. No workbook was touched: _GanttCreatorConfig is workbook content and remains with your workbook file."
exit 0
