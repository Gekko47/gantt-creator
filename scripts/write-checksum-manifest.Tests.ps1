#requires -Version 7
<#
.SYNOPSIS
    Pester tests for write-checksum-manifest.ps1 (R10.2 checksum format).
#>

Describe 'write-checksum-manifest.ps1' {
    BeforeAll {
        $script:scriptPath = Join-Path $PSScriptRoot 'write-checksum-manifest.ps1'
        $script:workDir = Join-Path $env:TEMP ("gantt-r102-manifest-" + [guid]::NewGuid().ToString('N'))
        $script:rootDir = Join-Path $script:workDir 'root'
        $null = New-Item -ItemType Directory -Path $script:rootDir -Force
        [System.IO.File]::WriteAllText((Join-Path $script:rootDir 'b.txt'), "second`n")
        [System.IO.File]::WriteAllText((Join-Path $script:rootDir 'a.txt'), "first`n")
        $script:outPath = Join-Path $script:workDir 'checksums.sha256'
    }

    AfterAll {
        if (Test-Path -LiteralPath $script:workDir) {
            Remove-Item -LiteralPath $script:workDir -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    It 'writes lowercase hex, two spaces, relative paths, ordinal sort, LF, trailing newline, no BOM' {
        & $script:scriptPath -Root $script:rootDir -Path @(
            (Join-Path $script:rootDir 'b.txt'),
            (Join-Path $script:rootDir 'a.txt')
        ) -OutputPath $script:outPath *> $null
        $LASTEXITCODE | Should -Be 0

        $bytes = [System.IO.File]::ReadAllBytes($script:outPath)
        ($bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) | Should -BeFalse

        $content = [System.IO.File]::ReadAllText($script:outPath)
        $content | Should -Not -Match "`r"
        $content.EndsWith("`n") | Should -BeTrue
        $lines = @($content.TrimEnd("`n") -split "`n")
        $lines.Count | Should -Be 2
        $lines[0] | Should -Match '^[0-9a-f]{64}  a\.txt$'
        $lines[1] | Should -Match '^[0-9a-f]{64}  b\.txt$'

        $expected = (Get-FileHash -LiteralPath (Join-Path $script:rootDir 'a.txt') -Algorithm SHA256).Hash.ToLowerInvariant()
        $lines[0].Substring(0, 64) | Should -Be $expected
    }

    It 'a changed byte changes the hash (positive control)' {
        $before = [System.IO.File]::ReadAllText($script:outPath)
        [System.IO.File]::WriteAllText((Join-Path $script:rootDir 'a.txt'), "first!`n")
        & $script:scriptPath -Root $script:rootDir -Path @(
            (Join-Path $script:rootDir 'a.txt')
        ) -OutputPath $script:outPath *> $null
        $LASTEXITCODE | Should -Be 0
        $after = [System.IO.File]::ReadAllText($script:outPath)
        $after | Should -Not -Be $before
        [System.IO.File]::WriteAllText((Join-Path $script:rootDir 'a.txt'), "first`n")
    }

    It 'rejects a duplicate path with exit 2' {
        $file = Join-Path $script:rootDir 'a.txt'
        & $script:scriptPath -Root $script:rootDir -Path @($file, $file) -OutputPath $script:outPath *> $null
        $LASTEXITCODE | Should -Be 2
    }

    It 'rejects an empty file set with exit 2' {
        & $script:scriptPath -Root $script:rootDir -Path @() -OutputPath $script:outPath *> $null
        $LASTEXITCODE | Should -Be 2
    }

    It 'rejects a file outside the root with exit 2' {
        $outside = Join-Path $script:workDir 'outside.txt'
        [System.IO.File]::WriteAllText($outside, "outside`n")
        & $script:scriptPath -Root $script:rootDir -Path @($outside) -OutputPath $script:outPath *> $null
        $LASTEXITCODE | Should -Be 2
    }

    It 'rejects a missing file with exit 2' {
        & $script:scriptPath -Root $script:rootDir -Path @((Join-Path $script:rootDir 'missing.txt')) -OutputPath $script:outPath *> $null
        $LASTEXITCODE | Should -Be 2
    }
}
