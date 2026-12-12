#requires -Version 7
<#
.SYNOPSIS
    Pester tests for check-workflow-action-pins.ps1 (R10.7 pinning slice).
#>

Describe 'check-workflow-action-pins.ps1' {
    BeforeAll {
        $script:scriptPath = Join-Path $PSScriptRoot 'check-workflow-action-pins.ps1'
        $script:repoRoot = Split-Path -Parent $PSScriptRoot
        $script:tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('r10.7-pins-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $script:tempRoot -Force | Out-Null

        function Invoke-Pins {
            param([Parameter(Mandatory)][string]$Workflows)
            $output = & $script:scriptPath -WorkflowsPath $Workflows 2>&1 6>&1
            [pscustomobject]@{
                ExitCode = $LASTEXITCODE
                Output   = ($output -join "`n")
            }
        }

        function Write-Workflows {
            param(
                [Parameter(Mandatory)][string]$Name,
                [Parameter(Mandatory)][AllowEmptyCollection()][string[]]$Lines
            )
            $dir = Join-Path $script:tempRoot $Name
            New-Item -ItemType Directory -Path $dir -Force | Out-Null
            $path = Join-Path $dir 'ci.yml'
            [System.IO.File]::WriteAllText($path, (($Lines -join "`n") + "`n"), [System.Text.UTF8Encoding]::new($false))
            $dir
        }

        $script:validSha = '3d3c42e5aac5ba805825da76410c181273ba90b1'
    }

    AfterAll {
        if ($script:tempRoot -and (Test-Path -LiteralPath $script:tempRoot)) {
            Remove-Item -LiteralPath $script:tempRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    It 'a mutable tag reference fails with file and line' {
        $dir = Write-Workflows -Name 'tag' -Lines @(
            'jobs:',
            '  build:',
            '    steps:',
            '      - uses: actions/checkout@v7'
        )
        $result = Invoke-Pins -Workflows $dir
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'ci\.yml:4'
        $result.Output | Should -Match 'actions/checkout@v7'
    }

    It 'a full 40-hex SHA pin passes' {
        $dir = Write-Workflows -Name 'sha' -Lines @(
            'jobs:',
            '  build:',
            '    steps:',
            "      - uses: actions/checkout@$($script:validSha)"
        )
        $result = Invoke-Pins -Workflows $dir
        $result.ExitCode | Should -Be 0
    }

    It 'a SHA pin with a trailing tag comment passes' {
        $dir = Write-Workflows -Name 'sha-comment' -Lines @(
            "      - uses: actions/checkout@$($script:validSha) # v7"
        )
        $result = Invoke-Pins -Workflows $dir
        $result.ExitCode | Should -Be 0
    }

    It 'a local action passes' {
        $dir = Write-Workflows -Name 'local' -Lines @(
            '      - uses: ./.github/actions/local-setup'
        )
        $result = Invoke-Pins -Workflows $dir
        $result.ExitCode | Should -Be 0
    }

    It 'a 39-character SHA fails' {
        $shortSha = $script:validSha.Substring(0, 39)
        $dir = Write-Workflows -Name 'short-sha' -Lines @(
            "      - uses: actions/checkout@$shortSha"
        )
        $result = Invoke-Pins -Workflows $dir
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'not pinned'
    }

    It 'a workflow with no uses at all is not a failure' {
        $dir = Write-Workflows -Name 'no-uses' -Lines @(
            'name: ci',
            'on: [push]',
            'jobs:',
            '  build:',
            '    steps:',
            '      - run: echo hello'
        )
        $result = Invoke-Pins -Workflows $dir
        $result.ExitCode | Should -Be 0
    }

    It 'a commented-out uses line is ignored' {
        $dir = Write-Workflows -Name 'commented' -Lines @(
            '      # - uses: actions/checkout@v7',
            "      - uses: actions/checkout@$($script:validSha)"
        )
        $result = Invoke-Pins -Workflows $dir
        $result.ExitCode | Should -Be 0
    }

    It 'an empty workflows directory exits 2' {
        $dir = Join-Path $script:tempRoot 'empty'
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
        $result = Invoke-Pins -Workflows $dir
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'no workflow files'
    }

    It 'the committed workflows are fully SHA-pinned' {
        $workflows = Join-Path $script:repoRoot '.github/workflows'
        $result = Invoke-Pins -Workflows $workflows
        $result.ExitCode | Should -Be 0
        $result.Output | Should -Match 'OK'
    }
}
