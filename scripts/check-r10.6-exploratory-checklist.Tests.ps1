#requires -Version 7
<#
.SYNOPSIS
    Pester tests for check-r10.6-exploratory-checklist.ps1
#>

Describe 'check-r10.6-exploratory-checklist.ps1' {
    BeforeAll {
        $script:scriptPath = Join-Path $PSScriptRoot 'check-r10.6-exploratory-checklist.ps1'
        $script:repoRoot = Split-Path -Parent $PSScriptRoot
        $script:tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('r10.6-checklist-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $script:tempRoot -Force | Out-Null

        function Get-ValidChecklistText {
            $rows = @(
                '| E1 First run | Open a blank workbook | Only Get started and Diagnostics are offered |'
                '| E2 Authoring | Add an activity | Rows appear with the catalogue types |'
                '| E3 Paste | Paste a list | The quick path inserts the rows |'
                '| E4 Invalid input | Enter a non-date | The row is reported with the blocking reason |'
                '| E5 Refresh | Press Refresh | Explicit Refresh renders the change |'
                '| E6 Columns | Hide every column | Zero visible columns is a supported state |'
                '| E7 Hierarchy | Promote a row | The native outline and the chart agree |'
                '| E8 Labels and style | Set a chart title | The chart reflects each change |'
                '| E9 Copy editable | Copy editable | The group pastes |'
                '| E10 Send to PowerPoint | Send to a deck | The pasted group is validated and reported |'
                '| E11 PNG | Export PNG | The image is the chart own size at 300 DPI |'
                '| E12 Cancel | Press Esc | No mutation and no error dialog |'
                '| E13 Save and reopen | Reopen and Refresh | The chart is current |'
                '| E14 Second chart | Duplicate the chart | The first chart is unchanged |'
                '| E15 Install cycle | Follow the install cycle | All four phases match |'
            )
            @(
                '# R10.6 exploratory checklist'
                'Status: exploratory run complete and tested.'
                'The run is performed by the human release owner: release-owner = Gekko (OD1).'
                '| Case | Action | Expected observation |'
                '| --- | --- | --- |'
                $rows
                'The dated run record docs/evidence/R10.6-exploratory-run-<YYYY-MM-DD>.md must not be back-dated or fabricated.'
                'Observed result: Not recorded - clean-PC exit demonstration owed.'
            ) -join "`n"
        }

        function Invoke-ChecklistCheck {
            param([string]$Path)
            $output = & pwsh -NoProfile -File $script:scriptPath -ChecklistPath $Path 2>&1
            [pscustomobject]@{
                ExitCode = $LASTEXITCODE
                Output   = ($output -join "`n")
            }
        }

        function Write-FixtureChecklist {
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

    It 'the committed checklist passes' {
        $committed = Join-Path $script:repoRoot 'docs\evidence\R10.6-exploratory-checklist.md'
        $result = Invoke-ChecklistCheck -Path $committed
        $result.ExitCode | Should -Be 0
        $result.Output | Should -Match 'OK \(15 cases E1-E15'
    }

    It 'a missing checklist file exits 2' {
        $missing = Join-Path $script:tempRoot 'does-not-exist.md'
        $result = Invoke-ChecklistCheck -Path $missing
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'checklist not found'
    }

    It 'a missing case exits 2 and names the gap' {
        $text = (Get-ValidChecklistText) -replace '(?m)^\| E7 Hierarchy.*\r?\n', ''
        $result = Invoke-ChecklistCheck -Path (Write-FixtureChecklist -Text $text)
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'E7'
    }

    It 'an out-of-order case exits 2 and names the case' {
        $lines = (Get-ValidChecklistText) -split "`n"
        $e2 = $lines | Where-Object { $_ -match '^\| E2 ' }
        $e3 = $lines | Where-Object { $_ -match '^\| E3 ' }
        $text = ((Get-ValidChecklistText) -replace [regex]::Escape($e2), '@@E2@@') -replace [regex]::Escape($e3), $e2 -replace '@@E2@@', $e3
        $result = Invoke-ChecklistCheck -Path (Write-FixtureChecklist -Text $text)
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'E2'
    }

    It 'a wrong case title exits 2 and names the case' {
        $text = (Get-ValidChecklistText) -replace 'E9 Copy editable', 'E9 Copy'
        $result = Invoke-ChecklistCheck -Path (Write-FixtureChecklist -Text $text)
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'E9'
    }

    It 'a blank action cell exits 2 and names the case' {
        $text = (Get-ValidChecklistText) -replace [regex]::Escape('| E4 Invalid input | Enter a non-date |'), '| E4 Invalid input |  |'
        $result = Invoke-ChecklistCheck -Path (Write-FixtureChecklist -Text $text)
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'E4.*action cell is empty'
    }

    It 'a blank expected-observation cell exits 2 and names the case' {
        $text = (Get-ValidChecklistText) -replace [regex]::Escape('| Explicit Refresh renders the change |'), '|  |'
        $result = Invoke-ChecklistCheck -Path (Write-FixtureChecklist -Text $text)
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'E5.*expected-observation cell is empty'
    }

    It 'a missing demonstration-owed marker exits 2 and names the marker' {
        $text = (Get-ValidChecklistText) -replace 'clean-PC exit demonstration owed', 'not recorded'
        $result = Invoke-ChecklistCheck -Path (Write-FixtureChecklist -Text $text)
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'clean-PC exit demonstration owed'
    }

    It 'a missing exploratory-run-complete marker exits 2 and names the marker' {
        $text = (Get-ValidChecklistText) -replace 'exploratory run complete and tested', 'not recorded'
        $result = Invoke-ChecklistCheck -Path (Write-FixtureChecklist -Text $text)
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'exploratory run complete and tested'
    }
}
