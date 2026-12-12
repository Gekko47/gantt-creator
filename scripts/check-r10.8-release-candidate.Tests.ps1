#requires -Version 7
<#
.SYNOPSIS
    Pester tests for check-r10.8-release-candidate.ps1
#>

Describe 'check-r10.8-release-candidate.ps1' {
    BeforeAll {
        $script:scriptPath = Join-Path $PSScriptRoot 'check-r10.8-release-candidate.ps1'
        $script:repoRoot = Split-Path -Parent $PSScriptRoot
        $script:tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('r10.8-record-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $script:tempRoot -Force | Out-Null

        function Get-ValidRecordText {
            $rows = @(
                '| 1 Clean tree | git status --short | no |'
                '| 2 Tag target | git rev-parse HEAD | no |'
                '| 3 Version identity | version.json | no |'
                '| 4 Checksums | checksums.sha256 | no |'
                '| 5 Signed artifact | signing.json | no |'
                '| 6 Evidence catalog | evidence.cat | no |'
                '| 7 Matrix coverage | SUPPORTED-OFFICE-MATRIX.md | no |'
                '| 8 SBOM and notices | sbom.cdx.json | no |'
                '| 9 Exploratory run | R10.6-exploratory-checklist.md | no |'
                '| 10 Known limitations | KNOWN-LIMITATIONS.md | no |'
                '| 11 CI | pushed-branch CI | no |'
                '| 12 Exit demonstration | R10.6 exit procedure | no |'
            )
            @(
                '# R10.8 release candidate'
                'No tag has been created.'
                'The human release owner: release-owner = Gekko (OD1).'
                '| # Check | Artifact reference | Observed result |'
                '| --- | --- | --- |'
                $rows
                'Decision: no-go. The candidate tag convention is v<semver>-rc.<n>; the final tag is R11.4.'
                'Observed result: Not recorded - blocked on a clean Windows 11 machine (OD1/L23). Phase 10 is not marked closed.'
            ) -join "`n"
        }

        function Invoke-RecordCheck {
            param([string]$Path)
            $output = & pwsh -NoProfile -File $script:scriptPath -RecordPath $Path 2>&1
            [pscustomobject]@{
                ExitCode = $LASTEXITCODE
                Output   = ($output -join "`n")
            }
        }

        function Write-FixtureRecord {
            param([string]$Text)
            $path = Join-Path $script:tempRoot ([guid]::NewGuid().ToString('N') + '.md')
            $Text | Set-Content -LiteralPath $path -Encoding utf8
            $path
        }
    }

    AfterAll {
        if ($script:tempRoot -and (Test-Path -LiteralPath $script:tempRoot)) {
            Remove-Item -LiteralPath $script:tempRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    It 'the committed record passes' {
        $committed = Join-Path $script:repoRoot 'docs\evidence\R10.8-release-candidate.md'
        $result = Invoke-RecordCheck -Path $committed
        $result.ExitCode | Should -Be 0
        $result.Output | Should -Match 'OK \(12 items 1-12'
    }

    It 'a missing record file exits 2' {
        $missing = Join-Path $script:tempRoot 'does-not-exist.md'
        $result = Invoke-RecordCheck -Path $missing
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'record not found'
    }

    It 'a missing checklist item exits 2 and names the gap' {
        $text = (Get-ValidRecordText) -replace '(?m)^\| 7 Matrix coverage.*\r?\n', ''
        $result = Invoke-RecordCheck -Path (Write-FixtureRecord -Text $text)
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'expected 12 items'
    }

    It 'an out-of-order item exits 2 and names the item' {
        $lines = (Get-ValidRecordText) -split "`n"
        $item2 = $lines | Where-Object { $_ -match '^\| 2 ' }
        $item3 = $lines | Where-Object { $_ -match '^\| 3 ' }
        $text = ((Get-ValidRecordText) -replace [regex]::Escape($item2), '@@ITEM2@@') -replace [regex]::Escape($item3), $item2 -replace '@@ITEM2@@', $item3
        $result = Invoke-RecordCheck -Path (Write-FixtureRecord -Text $text)
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'expected 2, found 3'
    }

    It 'a wrong item title exits 2 and names the item' {
        $text = (Get-ValidRecordText) -replace '5 Signed artifact', '5 Signing'
        $result = Invoke-RecordCheck -Path (Write-FixtureRecord -Text $text)
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match "5: expected title 'Signed artifact'"
    }

    It 'a blank artifact-reference cell exits 2 and names the item' {
        $text = (Get-ValidRecordText) -replace [regex]::Escape('| 4 Checksums | checksums.sha256 |'), '| 4 Checksums |  |'
        $result = Invoke-RecordCheck -Path (Write-FixtureRecord -Text $text)
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match '4: artifact-reference cell is empty'
    }

    It 'a result outside yes/no exits 2 and names the item' {
        $text = (Get-ValidRecordText) -replace [regex]::Escape('| 11 CI | pushed-branch CI | no |'), '| 11 CI | pushed-branch CI | maybe |'
        $result = Invoke-RecordCheck -Path (Write-FixtureRecord -Text $text)
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match '11: observed result'
    }

    It 'a missing blocked-exit marker exits 2 and names the marker' {
        $text = (Get-ValidRecordText) -replace 'blocked on a clean Windows 11 machine', 'blocked'
        $result = Invoke-RecordCheck -Path (Write-FixtureRecord -Text $text)
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'blocked on a clean Windows 11 machine'
    }
}
