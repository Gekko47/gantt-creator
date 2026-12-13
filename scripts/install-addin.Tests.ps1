#requires -Version 7
<#
.SYNOPSIS
    Pester smoke tests for install-addin.ps1 (R10.4 route (a) installer).

.DESCRIPTION
    Every case runs under a temp -Root and never launches Excel. The
    fixture XLL is a copy of a real PE image already on the host (a
    framework DLL from the running PowerShell installation) renamed to
    the stable XLL name, so its FileVersionInfo.FileVersion is genuine
    and version.json is written from that measured value; the file is
    never loaded as an add-in. The nine facts named by the R10.4 work
    item come first, followed by positive tests for the -Register
    refusal and -WhatIf validators.
#>

Describe 'install-addin.ps1' {
    BeforeAll {
        $script:originalDotNetRoot = $env:DOTNET_ROOT
        Remove-Item -LiteralPath 'Env:DOTNET_ROOT' -ErrorAction SilentlyContinue
        $script:scriptPath = Join-Path $PSScriptRoot 'install-addin.ps1'
        $script:workDir = Join-Path $env:TEMP ("gantt-r104-install-" + [guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $script:workDir -Force
        $script:xllName = 'GanttCreator.AddIn-AddIn64-packed.xll'
        $script:peSource = Join-Path $PSHOME 'System.Management.Automation.dll'
        $script:peFileVersion = [string](Get-Item -LiteralPath $script:peSource).VersionInfo.FileVersion

        function Add-FixtureByte {
            param([Parameter(Mandatory)][string]$FilePath)
            $stream = [System.IO.FileStream]::new($FilePath, [System.IO.FileMode]::Append,
                [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
            try { $stream.WriteByte(0x5A) } finally { $stream.Dispose() }
        }

        function Get-FixtureBundle {
            param(
                [string]$Version = '1.2.3',
                [string]$FileVersionOverride = '',
                [switch]$TamperAfterManifest,
                [switch]$AppendByte,
                [switch]$OmitNative
            )
            $bundle = Join-Path $script:workDir ('bundle-' + [guid]::NewGuid().ToString('N'))
            $null = New-Item -ItemType Directory -Path $bundle -Force
            $xll = Join-Path $bundle $script:xllName
            Copy-Item -LiteralPath $script:peSource -Destination $xll
            if ($AppendByte) {
                Add-FixtureByte -FilePath $xll
            }
            $hash = (Get-FileHash -LiteralPath $xll -Algorithm SHA256 -ErrorAction Stop).Hash.ToLowerInvariant()
            $checksumLines = @("$hash  $($script:xllName)")
            if (-not $OmitNative) {
                $nativeRelative = 'runtimes/win-x64/native/libSkiaSharp.dll'
                $nativePath = Join-Path $bundle ($nativeRelative -replace '/', '\')
                $null = New-Item -ItemType Directory -Path (Split-Path -Parent $nativePath) -Force
                Copy-Item -LiteralPath $script:peSource -Destination $nativePath
                $nativeHash = (Get-FileHash -LiteralPath $nativePath -Algorithm SHA256 -ErrorAction Stop).Hash.ToLowerInvariant()
                $checksumLines += "$nativeHash  $nativeRelative"
            }
            [System.IO.File]::WriteAllText((Join-Path $bundle 'checksums.sha256'),
                (($checksumLines -join "`n") + "`n"), [System.Text.UTF8Encoding]::new($false))
            $fileVersion = if ($FileVersionOverride) { $FileVersionOverride } else { $script:peFileVersion }
            $versionJson = ConvertTo-Json -InputObject ([ordered]@{
                version              = $Version
                fileVersion          = $fileVersion
                informationalVersion = $Version
                builtAtUtc           = '2026-12-11T00:00:00.0000000Z'
            }) -Depth 5
            [System.IO.File]::WriteAllText((Join-Path $bundle 'version.json'),
                $versionJson + "`n", [System.Text.UTF8Encoding]::new($false))
            if ($TamperAfterManifest) {
                Add-FixtureByte -FilePath $xll
            }
            $bundle
        }

        function Get-FixtureRoot {
            Join-Path $script:workDir ('root-' + [guid]::NewGuid().ToString('N'))
        }

        function Get-InstallRecord {
            param([Parameter(Mandatory)][string]$RootPath)
            Get-Content -LiteralPath (Join-Path $RootPath 'install.json') -Raw | ConvertFrom-Json
        }

        function Get-CurrentXllHash {
            param([Parameter(Mandatory)][string]$RootPath)
            (Get-FileHash -LiteralPath (Join-Path (Join-Path $RootPath 'current') $script:xllName) -Algorithm SHA256 -ErrorAction Stop).Hash.ToLowerInvariant()
        }

        function Get-BundleXllHash {
            param([Parameter(Mandatory)][string]$BundlePath)
            (Get-FileHash -LiteralPath (Join-Path $BundlePath $script:xllName) -Algorithm SHA256 -ErrorAction Stop).Hash.ToLowerInvariant()
        }

        function Get-FakeDotNetRoot {
            param([switch]$WithDesktopRuntime10, [switch]$WithoutHostFxr)
            $fakeRoot = Join-Path $script:workDir ('dotnet-' + [guid]::NewGuid().ToString('N'))
            $null = New-Item -ItemType Directory -Path $fakeRoot -Force
            if ($WithDesktopRuntime10) {
                $shared = Join-Path $fakeRoot 'shared\Microsoft.WindowsDesktop.App\10.0.0'
                $null = New-Item -ItemType Directory -Path $shared -Force
                if (-not $WithoutHostFxr) {
                    $hostFxrDir = Join-Path $fakeRoot 'host\fxr\10.0.0'
                    $null = New-Item -ItemType Directory -Path $hostFxrDir -Force
                    [System.IO.File]::WriteAllText((Join-Path $hostFxrDir 'hostfxr.dll'), "fixture hostfxr`n")
                }
            }
            $fakeRoot
        }
    }

    AfterAll {
        if ($null -ne $script:originalDotNetRoot) {
            $env:DOTNET_ROOT = $script:originalDotNetRoot
        } else {
            Remove-Item -LiteralPath 'Env:DOTNET_ROOT' -ErrorAction SilentlyContinue
        }
        if (Test-Path -LiteralPath $script:workDir) {
            Remove-Item -LiteralPath $script:workDir -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    It 'Install_places_the_version_folder_current_and_install_record' {
        $bundle = Get-FixtureBundle -Version '1.2.3'
        $root = Get-FixtureRoot

        & $script:scriptPath -Install $bundle -Root $root *> $null
        $LASTEXITCODE | Should -Be 0

        Test-Path -LiteralPath (Join-Path (Join-Path $root '1.2.3') $script:xllName) -PathType Leaf | Should -BeTrue
        Test-Path -LiteralPath (Join-Path (Join-Path $root '1.2.3') 'libSkiaSharp.dll') -PathType Leaf | Should -BeTrue
        Test-Path -LiteralPath (Join-Path (Join-Path $root 'current') $script:xllName) -PathType Leaf | Should -BeTrue
        Test-Path -LiteralPath (Join-Path (Join-Path $root 'current') 'libSkiaSharp.dll') -PathType Leaf | Should -BeTrue
        (Get-Item -LiteralPath (Join-Path $root 'current') -Force).LinkType | Should -Be 'Junction'
        Get-CurrentXllHash -RootPath $root | Should -Be (Get-BundleXllHash -BundlePath $bundle)

        $record = Get-InstallRecord -RootPath $root
        $record.version | Should -Be '1.2.3'
        $record.sourceSha256 | Should -Be (Get-BundleXllHash -BundlePath $bundle)
        $record.registration | Should -Be 'user-opened'
        ($null -eq $record.previousVersion) | Should -BeTrue
        # Asserted on the raw JSON: ConvertFrom-Json materialises the
        # timestamp as a DateTime, whose string form is culture-formatted.
        $rawRecord = [System.IO.File]::ReadAllText((Join-Path $root 'install.json'))
        $rawRecord | Should -Match '"installedAtUtc": "\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}'
    }

    It 'Install_strips_the_mark_of_the_web_from_the_installed_xll' {
        $bundle = Get-FixtureBundle -Version '1.2.3'
        $bundleXll = Join-Path $bundle $script:xllName
        # Simulate a downloaded bundle: stamp a Zone.Identifier stream
        # (ZoneId=3, internet) on the bundle XLL after its manifest hash
        # was taken; ADS content does not change the $DATA hash.
        Set-Content -LiteralPath $bundleXll -Stream 'Zone.Identifier' -Value "[ZoneTransfer]`r`nZoneId=3" -ErrorAction Stop
        (Get-Item -LiteralPath $bundleXll -Stream 'Zone.Identifier' -ErrorAction SilentlyContinue) | Should -Not -BeNullOrEmpty
        $root = Get-FixtureRoot

        & $script:scriptPath -Install $bundle -Root $root *> $null
        $LASTEXITCODE | Should -Be 0

        $installedXll = Join-Path (Join-Path $root '1.2.3') $script:xllName
        (Get-Item -LiteralPath $installedXll -Stream 'Zone.Identifier' -ErrorAction SilentlyContinue) | Should -BeNullOrEmpty
        Get-CurrentXllHash -RootPath $root | Should -Be (Get-BundleXllHash -BundlePath $bundle)
    }

    It 'Install_refuses_a_bundle_without_the_native_library' {
        $bundle = Get-FixtureBundle -Version '1.2.3' -OmitNative
        $root = Get-FixtureRoot

        & $script:scriptPath -Install $bundle -Root $root *> $null
        $LASTEXITCODE | Should -Be 2
        Test-Path -LiteralPath $root | Should -BeFalse
    }

    It 'Install_refuses_a_bundle_whose_checksum_does_not_match' {
        $bundle = Get-FixtureBundle -Version '1.2.3' -TamperAfterManifest
        $root = Get-FixtureRoot

        & $script:scriptPath -Install $bundle -Root $root *> $null
        $LASTEXITCODE | Should -Be 2
        Test-Path -LiteralPath $root | Should -BeFalse
    }

    It 'Install_refuses_a_bundle_whose_FileVersion_disagrees_with_version_json' {
        $bundle = Get-FixtureBundle -Version '1.2.3' -FileVersionOverride '9.9.9.9'
        $root = Get-FixtureRoot

        & $script:scriptPath -Install $bundle -Root $root *> $null
        $LASTEXITCODE | Should -Be 2
        Test-Path -LiteralPath $root | Should -BeFalse
    }

    It 'Update_keeps_the_previous_version_and_repoints_current' {
        $bundleV1 = Get-FixtureBundle -Version '1.2.3'
        $bundleV2 = Get-FixtureBundle -Version '1.2.4' -AppendByte
        $root = Get-FixtureRoot

        & $script:scriptPath -Install $bundleV1 -Root $root *> $null
        $LASTEXITCODE | Should -Be 0
        & $script:scriptPath -Update $bundleV2 -Root $root *> $null
        $LASTEXITCODE | Should -Be 0

        Test-Path -LiteralPath (Join-Path (Join-Path $root '1.2.3') $script:xllName) -PathType Leaf | Should -BeTrue
        Test-Path -LiteralPath (Join-Path (Join-Path $root '1.2.4') $script:xllName) -PathType Leaf | Should -BeTrue
        Get-CurrentXllHash -RootPath $root | Should -Be (Get-BundleXllHash -BundlePath $bundleV2)
        Get-CurrentXllHash -RootPath $root | Should -Not -Be (Get-BundleXllHash -BundlePath $bundleV1)

        $record = Get-InstallRecord -RootPath $root
        $record.version | Should -Be '1.2.4'
        $record.previousVersion | Should -Be '1.2.3'
    }

    It 'Rollback_repoints_current_to_the_previous_version' {
        $bundleV1 = Get-FixtureBundle -Version '1.2.3'
        $bundleV2 = Get-FixtureBundle -Version '1.2.4' -AppendByte
        $root = Get-FixtureRoot

        & $script:scriptPath -Install $bundleV1 -Root $root *> $null
        $LASTEXITCODE | Should -Be 0
        & $script:scriptPath -Update $bundleV2 -Root $root *> $null
        $LASTEXITCODE | Should -Be 0
        & $script:scriptPath -Rollback -Root $root *> $null
        $LASTEXITCODE | Should -Be 0

        Get-CurrentXllHash -RootPath $root | Should -Be (Get-BundleXllHash -BundlePath $bundleV1)
        $record = Get-InstallRecord -RootPath $root
        $record.version | Should -Be '1.2.3'
        $record.previousVersion | Should -Be '1.2.4'
    }

    It 'Rollback_without_a_previous_version_exits_3_and_changes_nothing' {
        $bundle = Get-FixtureBundle -Version '1.2.3'
        $root = Get-FixtureRoot

        & $script:scriptPath -Install $bundle -Root $root *> $null
        $LASTEXITCODE | Should -Be 0
        $before = Get-CurrentXllHash -RootPath $root

        & $script:scriptPath -Rollback -Root $root *> $null
        $LASTEXITCODE | Should -Be 3

        Get-CurrentXllHash -RootPath $root | Should -Be $before
        $record = Get-InstallRecord -RootPath $root
        $record.version | Should -Be '1.2.3'
        ($null -eq $record.previousVersion) | Should -BeTrue
    }

    It 'Uninstall_removes_the_version_folders_current_and_install_record' {
        $bundleV1 = Get-FixtureBundle -Version '1.2.3'
        $bundleV2 = Get-FixtureBundle -Version '1.2.4' -AppendByte
        $root = Get-FixtureRoot

        & $script:scriptPath -Install $bundleV1 -Root $root *> $null
        $LASTEXITCODE | Should -Be 0
        & $script:scriptPath -Update $bundleV2 -Root $root *> $null
        $LASTEXITCODE | Should -Be 0
        & $script:scriptPath -Uninstall -Root $root *> $null
        $LASTEXITCODE | Should -Be 0

        Test-Path -LiteralPath (Join-Path $root 'current') | Should -BeFalse
        Test-Path -LiteralPath (Join-Path $root '1.2.3') | Should -BeFalse
        Test-Path -LiteralPath (Join-Path $root '1.2.4') | Should -BeFalse
        Test-Path -LiteralPath (Join-Path $root 'install.json') | Should -BeFalse
    }

    It 'Uninstall_refuses_a_root_with_no_install_record_and_deletes_nothing' {
        $root = Get-FixtureRoot
        $sentinelDir = Join-Path $root 'sentinel-folder'
        $null = New-Item -ItemType Directory -Path $sentinelDir -Force
        [System.IO.File]::WriteAllText((Join-Path $sentinelDir 'keep.txt'), "keep`n")

        & $script:scriptPath -Uninstall -Root $root *> $null
        $LASTEXITCODE | Should -Be 2

        Test-Path -LiteralPath (Join-Path $sentinelDir 'keep.txt') -PathType Leaf | Should -BeTrue
    }

    It 'Uninstall_refuses_a_root_with_a_malformed_install_record_and_deletes_nothing' {
        $root = Get-FixtureRoot
        $sentinelDir = Join-Path $root 'sentinel-folder'
        $null = New-Item -ItemType Directory -Path $sentinelDir -Force
        [System.IO.File]::WriteAllText((Join-Path $sentinelDir 'keep.txt'), "keep`n")
        [System.IO.File]::WriteAllText((Join-Path $root 'install.json'), "not json`n")

        & $script:scriptPath -Uninstall -Root $root *> $null
        $LASTEXITCODE | Should -Be 2

        Test-Path -LiteralPath (Join-Path $sentinelDir 'keep.txt') -PathType Leaf | Should -BeTrue
        Test-Path -LiteralPath (Join-Path $root 'install.json') -PathType Leaf | Should -BeTrue
    }

    It 'Uninstall_refuses_a_root_whose_recorded_version_folder_is_missing_and_deletes_nothing' {
        $root = Get-FixtureRoot
        $sentinelDir = Join-Path $root 'sentinel-folder'
        $null = New-Item -ItemType Directory -Path $sentinelDir -Force
        [System.IO.File]::WriteAllText((Join-Path $sentinelDir 'keep.txt'), "keep`n")
        [System.IO.File]::WriteAllText((Join-Path $root 'install.json'), "{`"version`":`"9.9.9`"}`n")

        & $script:scriptPath -Uninstall -Root $root *> $null
        $LASTEXITCODE | Should -Be 2

        Test-Path -LiteralPath (Join-Path $sentinelDir 'keep.txt') -PathType Leaf | Should -BeTrue
        Test-Path -LiteralPath (Join-Path $root 'install.json') -PathType Leaf | Should -BeTrue
    }

    It 'Uninstall_refuses_a_recorded_version_containing_a_path_separator_and_deletes_nothing' {
        $root = Get-FixtureRoot
        $sentinelDir = Join-Path $root 'sentinel-folder'
        $null = New-Item -ItemType Directory -Path $sentinelDir -Force
        [System.IO.File]::WriteAllText((Join-Path $sentinelDir 'keep.txt'), "keep`n")
        [System.IO.File]::WriteAllText((Join-Path $root 'install.json'), "{`"version`":`"9.9.9/evil`"}`n")

        & $script:scriptPath -Uninstall -Root $root *> $null
        $LASTEXITCODE | Should -Be 2

        Test-Path -LiteralPath (Join-Path $sentinelDir 'keep.txt') -PathType Leaf | Should -BeTrue
        Test-Path -LiteralPath (Join-Path $root 'install.json') -PathType Leaf | Should -BeTrue
    }

    It 'Uninstall_leaves_logs_unless_RemoveLogs_is_supplied' {
        $bundle = Get-FixtureBundle -Version '1.2.3'
        $root = Get-FixtureRoot

        & $script:scriptPath -Install $bundle -Root $root *> $null
        $LASTEXITCODE | Should -Be 0
        $logsDir = Join-Path $root 'logs'
        $null = New-Item -ItemType Directory -Path $logsDir -Force
        [System.IO.File]::WriteAllText((Join-Path $logsDir 'fixture.log'), "log`n")

        & $script:scriptPath -Uninstall -Root $root *> $null
        $LASTEXITCODE | Should -Be 0
        Test-Path -LiteralPath (Join-Path $logsDir 'fixture.log') -PathType Leaf | Should -BeTrue

        & $script:scriptPath -Install $bundle -Root $root *> $null
        $LASTEXITCODE | Should -Be 0
        & $script:scriptPath -Uninstall -Root $root -RemoveLogs *> $null
        $LASTEXITCODE | Should -Be 0
        Test-Path -LiteralPath $logsDir | Should -BeFalse
    }

    It 'Uninstall_never_writes_to_a_fixture_workbook' {
        $bundle = Get-FixtureBundle -Version '1.2.3'
        $root = Get-FixtureRoot
        $workbook = Join-Path $script:workDir ('fixture-' + [guid]::NewGuid().ToString('N') + '.xlsx')
        [System.IO.File]::WriteAllText($workbook, "PK fixture workbook bytes`n")
        $before = (Get-FileHash -LiteralPath $workbook -Algorithm SHA256 -ErrorAction Stop).Hash

        & $script:scriptPath -Install $bundle -Root $root *> $null
        $LASTEXITCODE | Should -Be 0
        & $script:scriptPath -Uninstall -Root $root *> $null
        $LASTEXITCODE | Should -Be 0

        Test-Path -LiteralPath $workbook -PathType Leaf | Should -BeTrue
        (Get-FileHash -LiteralPath $workbook -Algorithm SHA256 -ErrorAction Stop).Hash | Should -Be $before
    }

    It 'Register_refuses_until_the_Microsoft_primary_source_is_recorded' {
        $bundle = Get-FixtureBundle -Version '1.2.3'
        $root = Get-FixtureRoot

        $output = & $script:scriptPath -Install $bundle -Root $root -Register 2>&1
        $LASTEXITCODE | Should -Be 2
        "$output" | Should -Match 'Microsoft primary source'
        Test-Path -LiteralPath $root | Should -BeFalse
    }

    It 'WhatIf_makes_no_changes' {
        $bundle = Get-FixtureBundle -Version '1.2.3'
        $root = Get-FixtureRoot

        & $script:scriptPath -Install $bundle -Root $root -WhatIf *> $null
        $LASTEXITCODE | Should -Be 0
        Test-Path -LiteralPath $root | Should -BeFalse
    }

    It 'Install_refuses_when_dotnet10_desktop_runtime_is_absent' {
        $bundle = Get-FixtureBundle -Version '1.2.3'
        $root = Get-FixtureRoot
        $emptyDotNetRoot = Get-FakeDotNetRoot

        $output = & $script:scriptPath -Install $bundle -Root $root -DotNetRoot $emptyDotNetRoot 2>&1
        $LASTEXITCODE | Should -Be 2
        "$output" | Should -Match '\.NET 10 Desktop Runtime'
        Test-Path -LiteralPath $root | Should -BeFalse
    }

    It 'Install_succeeds_with_a_dotnet10_desktop_runtime_present' {
        $bundle = Get-FixtureBundle -Version '1.2.3'
        $root = Get-FixtureRoot
        $fakeDotNetRoot = Get-FakeDotNetRoot -WithDesktopRuntime10

        & $script:scriptPath -Install $bundle -Root $root -DotNetRoot $fakeDotNetRoot *> $null
        $LASTEXITCODE | Should -Be 0
        Test-Path -LiteralPath (Join-Path (Join-Path $root 'current') $script:xllName) -PathType Leaf | Should -BeTrue
    }

    It 'Uninstall_does_not_require_dotnet10_desktop_runtime' {
        $bundle = Get-FixtureBundle -Version '1.2.3'
        $root = Get-FixtureRoot
        $fakeDotNetRoot = Get-FakeDotNetRoot -WithDesktopRuntime10
        $emptyDotNetRoot = Get-FakeDotNetRoot

        & $script:scriptPath -Install $bundle -Root $root -DotNetRoot $fakeDotNetRoot *> $null
        $LASTEXITCODE | Should -Be 0
        & $script:scriptPath -Uninstall -Root $root -DotNetRoot $emptyDotNetRoot *> $null
        $LASTEXITCODE | Should -Be 0
        Test-Path -LiteralPath (Join-Path $root 'current') | Should -BeFalse
    }

    It 'Install_refuses_when_shared_framework_present_but_hostfxr_missing' {
        $bundle = Get-FixtureBundle -Version '1.2.3'
        $root = Get-FixtureRoot
        $fakeDotNetRoot = Get-FakeDotNetRoot -WithDesktopRuntime10 -WithoutHostFxr

        $output = & $script:scriptPath -Install $bundle -Root $root -DotNetRoot $fakeDotNetRoot 2>&1
        $LASTEXITCODE | Should -Be 2
        "$output" | Should -Match '\.NET 10 Desktop Runtime'
        Test-Path -LiteralPath $root | Should -BeFalse
    }

    It 'Install_refuses_when_DOTNET_ROOT_points_elsewhere' {
        $bundle = Get-FixtureBundle -Version '1.2.3'
        $root = Get-FixtureRoot
        $fakeDotNetRoot = Get-FakeDotNetRoot -WithDesktopRuntime10
        $elsewhere = Join-Path $script:workDir ('elsewhere-' + [guid]::NewGuid().ToString('N'))
        try {
            $env:DOTNET_ROOT = $elsewhere
            $output = & $script:scriptPath -Install $bundle -Root $root -DotNetRoot $fakeDotNetRoot 2>&1
            $LASTEXITCODE | Should -Be 2
            "$output" | Should -Match 'DOTNET_ROOT'
            "$output" | Should -Match ([regex]::Escape($elsewhere))
            Test-Path -LiteralPath $root | Should -BeFalse
        } finally {
            Remove-Item -LiteralPath 'Env:DOTNET_ROOT' -ErrorAction SilentlyContinue
        }
    }

    It 'CheckRuntime_with_runtime_present_reports_present' {
        $fakeDotNetRoot = Get-FakeDotNetRoot -WithDesktopRuntime10

        $output = & $script:scriptPath -CheckRuntime -DotNetRoot $fakeDotNetRoot 2>&1
        $LASTEXITCODE | Should -Be 0
        "$output" | Should -Match 'DOTNET_ROOT: \(not set\)'
        "$output" | Should -Match 'hostfxr \(x64\): present'
        "$output" | Should -Match 'Test-DotNet10DesktopRuntime: present \(True\)'
        "$output" | Should -Match 'shared\\Microsoft\.WindowsDesktop\.App: 10\.0\.0'
    }

    It 'CheckRuntime_without_runtime_reports_absent' {
        $emptyDotNetRoot = Get-FakeDotNetRoot

        $output = & $script:scriptPath -CheckRuntime -DotNetRoot $emptyDotNetRoot 2>&1
        $LASTEXITCODE | Should -Be 0
        "$output" | Should -Match 'hostfxr \(x64\): absent'
        "$output" | Should -Match 'Test-DotNet10DesktopRuntime: absent \(False\)'
    }

    It 'CheckRuntime_combined_with_Register_refuses_exit_2' {
        $root = Get-FixtureRoot

        $output = & $script:scriptPath -CheckRuntime -Register -Root $root 2>&1
        $LASTEXITCODE | Should -Be 2
        "$output" | Should -Match '-CheckRuntime cannot be combined with an action switch'
        Test-Path -LiteralPath $root | Should -BeFalse
    }

    It 'CheckRuntime_combined_with_Install_refuses_exit_2_and_creates_no_install_root' {
        $bundle = Get-FixtureBundle -Version '1.2.3'
        $root = Get-FixtureRoot

        $output = & $script:scriptPath -CheckRuntime -Install $bundle -Root $root 2>&1
        $LASTEXITCODE | Should -Be 2
        "$output" | Should -Match '-CheckRuntime cannot be combined with an action switch'
        Test-Path -LiteralPath $root | Should -BeFalse
    }
    It 'Install_succeeds_from_a_bundle_path_containing_brackets' {
        # Clean-PC regression (2026-12-13): the owner ran the installer under
        # Windows PowerShell 5.1 with a bundle path carrying illegal/wildcard
        # characters and it died at the bundle Test-Path instead of refusing
        # cleanly. A bracketed bundle/root must install end to end.
        $bracketedBase = Join-Path $script:workDir 'bundle[1]'
        $null = [System.IO.Directory]::CreateDirectory($bracketedBase)
        $bundle = Join-Path $bracketedBase ('bundle-' + [guid]::NewGuid().ToString('N'))
        $null = [System.IO.Directory]::CreateDirectory($bundle)
        $xll = Join-Path $bundle $script:xllName
        Copy-Item -LiteralPath $script:peSource -Destination $xll
        $hash = (Get-FileHash -LiteralPath $xll -Algorithm SHA256 -ErrorAction Stop).Hash.ToLowerInvariant()
        $nativeRelative = 'runtimes/win-x64/native/libSkiaSharp.dll'
        $nativePath = Join-Path $bundle ($nativeRelative -replace '/', '\')
        $null = [System.IO.Directory]::CreateDirectory((Split-Path -Parent $nativePath))
        Copy-Item -LiteralPath $script:peSource -Destination $nativePath
        $nativeHash = (Get-FileHash -LiteralPath $nativePath -Algorithm SHA256 -ErrorAction Stop).Hash.ToLowerInvariant()
        [System.IO.File]::WriteAllText((Join-Path $bundle 'checksums.sha256'),
            (("$hash  $($script:xllName)`n$nativeHash  $nativeRelative`n")), [System.Text.UTF8Encoding]::new($false))
        $versionJson = ConvertTo-Json -InputObject ([ordered]@{
            version              = '1.2.3'
            fileVersion          = $script:peFileVersion
            informationalVersion = '1.2.3'
            builtAtUtc           = '2026-12-11T00:00:00.0000000Z'
        }) -Depth 5
        [System.IO.File]::WriteAllText((Join-Path $bundle 'version.json'),
            ($versionJson + "`n"), [System.Text.UTF8Encoding]::new($false))
        $root = Join-Path $bracketedBase ('root-' + [guid]::NewGuid().ToString('N'))

        & $script:scriptPath -Install $bundle -Root $root *> $null
        $LASTEXITCODE | Should -Be 0

        Test-Path -LiteralPath (Join-Path (Join-Path $root '1.2.3') $script:xllName) -PathType Leaf | Should -BeTrue
        Test-Path -LiteralPath (Join-Path (Join-Path $root 'current') $script:xllName) -PathType Leaf | Should -BeTrue
        Get-CurrentXllHash -RootPath $root | Should -Be (Get-BundleXllHash -BundlePath $bundle)
        $record = Get-InstallRecord -RootPath $root
        $record.version | Should -Be '1.2.3'
    }

    It 'Install_refuses_a_bundle_path_with_illegal_characters_instead_of_throwing' {
        # Positive test for the PS 5.1 clean-PC failure: under 5.1,
        # Test-Path -LiteralPath THROWS ArgumentException ("Illegal
        # characters in path.") for a path containing e.g. '|' before the
        # typed Refuse can run; PS7 returns $false. The installer must turn
        # that into the typed bundle-not-found refusal (exit 2), never a
        # raw throw, on either host.
        $root = Get-FixtureRoot
        $illegalBundle = Join-Path $script:workDir 'bundle|pipe'

        $output = & $script:scriptPath -Install $illegalBundle -Root $root 2>&1
        $LASTEXITCODE | Should -Be 2
        "$output" | Should -Match 'bundle not found'
        "$output" | Should -Not -Match 'Illegal characters in path'
        Test-Path -LiteralPath $root | Should -BeFalse
    }
}
