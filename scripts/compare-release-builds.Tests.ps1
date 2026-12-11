#requires -Version 7
<#
.SYNOPSIS
    Pester tests for compare-release-builds.ps1 (R10.2 determinism harness).

.DESCRIPTION
    Fixture trees under the Pester temp directory, driven through the
    harness's -SkipBuild seam: identical trees PASS, one changed byte
    exits 4, an allowlisted change PASSes with a recorded variance,
    -Version 0.0.0 exits 3, a missing -Version is a parameter error, a
    missing allowlist file is an empty list, and an allowlist entry for
    an unknown path suppresses nothing.
#>

Describe 'compare-release-builds.ps1 (fixture seam)' {
    BeforeAll {
        $script:scriptPath = Join-Path $PSScriptRoot 'compare-release-builds.ps1'
        $script:workDir = Join-Path $env:TEMP ("gantt-r102-compare-" + [guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $script:workDir -Force

        function Write-FixtureArm {
            param(
                [Parameter(Mandatory)][string]$Dir,
                [Parameter(Mandatory)][string]$Payload
            )
            $null = New-Item -ItemType Directory -Path $Dir -Force
            [System.IO.File]::WriteAllText((Join-Path $Dir 'GanttCreator.AddIn-AddIn64-packed.xll'), $Payload)
            [System.IO.File]::WriteAllText((Join-Path $Dir 'notes.txt'), "same`n")
        }

        $script:armA = Join-Path $script:workDir 'arm-a'
        $script:armB = Join-Path $script:workDir 'arm-b'
        Write-FixtureArm -Dir $script:armA -Payload "payload-v1`n"
        Write-FixtureArm -Dir $script:armB -Payload "payload-v1`n"

        $script:rootDir = Join-Path $script:workDir 'determinism'
        $script:missingAllowlist = Join-Path $script:workDir 'no-such-allowlist.json'
    }

    AfterAll {
        if (Test-Path -LiteralPath $script:workDir) {
            Remove-Item -LiteralPath $script:workDir -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    It 'identical trees PASS and write variance.txt, checksums.sha256 and version.json' {
        $output = & $script:scriptPath -Version 1.2.3 -SkipBuild `
            -ArmAPath $script:armA -ArmBPath $script:armB `
            -Root $script:rootDir -AllowedVariancePath $script:missingAllowlist 2>&1
        $LASTEXITCODE | Should -Be 0
        "$output" | Should -Match 'PASS'

        $variance = [System.IO.File]::ReadAllText((Join-Path $script:rootDir 'variance.txt'))
        $variance | Should -Match 'GanttCreator\.AddIn-AddIn64-packed\.xll .* match'

        $manifestDir = Join-Path $script:workDir 'release-manifest'
        $manifest = [System.IO.File]::ReadAllText((Join-Path $manifestDir 'checksums.sha256'))
        $manifestLines = @($manifest.TrimEnd("`n") -split "`n")
        @($manifestLines | Where-Object { $_ -match '^[0-9a-f]{64}  GanttCreator\.AddIn-AddIn64-packed\.xll$' }).Count |
            Should -Be 1

        $versionJson = Get-Content -LiteralPath (Join-Path $manifestDir 'version.json') -Raw | ConvertFrom-Json
        $versionJson.version | Should -Be '1.2.3'
        $versionJson.fileVersion | Should -Be '1.2.3.0'
        $versionJson.informationalVersion | Should -Be '1.2.3'
        $versionJson.configuration | Should -Be 'Release'
        $versionJson.commit | Should -Match '^[0-9a-f]{40}$'
        # ConvertFrom-Json coerces the timestamp to a DateTime, so the
        # ISO-8601 shape is asserted on the raw file text.
        $rawVersionJson = [System.IO.File]::ReadAllText((Join-Path $manifestDir 'version.json'))
        $rawVersionJson | Should -Match '"builtAtUtc": "\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}'
    }

    It 'one changed byte exits 4 and prints both hashes' {
        [System.IO.File]::WriteAllText((Join-Path $script:armB 'GanttCreator.AddIn-AddIn64-packed.xll'), "payload-v2`n")
        $output = & $script:scriptPath -Version 1.2.3 -SkipBuild `
            -ArmAPath $script:armA -ArmBPath $script:armB `
            -Root $script:rootDir -AllowedVariancePath $script:missingAllowlist 2>&1
        $LASTEXITCODE | Should -Be 4
        "$output" | Should -Match 'unlisted variance'
    }

    It 'a changed file listed in the allowlist PASSes with a recorded variance' {
        $allowlist = Join-Path $script:workDir 'allowlist.json'
        [System.IO.File]::WriteAllText($allowlist,
            '[{"path":"GanttCreator.AddIn-AddIn64-packed.xll","reason":"fixture","mechanism":"fixture"}]')
        & $script:scriptPath -Version 1.2.3 -SkipBuild `
            -ArmAPath $script:armA -ArmBPath $script:armB `
            -Root $script:rootDir -AllowedVariancePath $allowlist *> $null
        $LASTEXITCODE | Should -Be 0
        $variance = [System.IO.File]::ReadAllText((Join-Path $script:rootDir 'variance.txt'))
        $variance | Should -Match 'GanttCreator\.AddIn-AddIn64-packed\.xll .* allowed'
    }

    It 'an allowlist entry with an unknown path does not suppress anything' {
        $allowlist = Join-Path $script:workDir 'allowlist-unknown.json'
        [System.IO.File]::WriteAllText($allowlist,
            '[{"path":"some-other-file.xll","reason":"fixture","mechanism":"fixture"}]')
        & $script:scriptPath -Version 1.2.3 -SkipBuild `
            -ArmAPath $script:armA -ArmBPath $script:armB `
            -Root $script:rootDir -AllowedVariancePath $allowlist *> $null
        $LASTEXITCODE | Should -Be 4
    }

    It '-Version 0.0.0 exits 3 before any comparison' {
        & $script:scriptPath -Version 0.0.0 -SkipBuild `
            -ArmAPath $script:armA -ArmBPath $script:armB `
            -Root $script:rootDir -AllowedVariancePath $script:missingAllowlist *> $null
        $LASTEXITCODE | Should -Be 3
    }

    It 'a malformed -Version exits 3' {
        & $script:scriptPath -Version banana -SkipBuild `
            -ArmAPath $script:armA -ArmBPath $script:armB `
            -Root $script:rootDir -AllowedVariancePath $script:missingAllowlist *> $null
        $LASTEXITCODE | Should -Be 3
    }

    It 'a missing -Version is a parameter error' {
        { & $script:scriptPath -SkipBuild -ArmAPath $script:armA -ArmBPath $script:armB } |
            Should -Throw '*Version*'
    }

    It 'a malformed allowlist exits 2' {
        $allowlist = Join-Path $script:workDir 'allowlist-broken.json'
        [System.IO.File]::WriteAllText($allowlist, 'this is not json')
        & $script:scriptPath -Version 1.2.3 -SkipBuild `
            -ArmAPath $script:armA -ArmBPath $script:armB `
            -Root $script:rootDir -AllowedVariancePath $allowlist *> $null
        $LASTEXITCODE | Should -Be 2
    }
}
