#requires -Version 7
<#
.SYNOPSIS
    Pester tests for scan-vulnerable-packages.ps1 (review finding 5).
#>

Describe 'scan-vulnerable-packages.ps1' {
    BeforeAll {
        $script:scriptPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'scripts\scan-vulnerable-packages.ps1'
    }

    It 'exists and is readable' {
        (Test-Path -LiteralPath $script:scriptPath) | Should -BeTrue
    }

    It 'exits 2 on a report that names a vulnerable package, with -FailOnVulnerability' {
        # The positive: dotnet list exits 0 either way, so the script must read the
        # report. Without this the "approved" gate cannot fail on a finding.
        $report = @(
            'Project ''GanttCreator.Core'' has the following package references',
            '   > Package                                    Reported   Requested   Severity',
            '   > Newtonsoft.Json                            12.0.1     12.0.1      High',
            ''
        )

        & $script:scriptPath -FailOnVulnerability -Report $report *> $null
        $LASTEXITCODE | Should -Be 2
    }

    It 'exits 0 on a clean report with -FailOnVulnerability' {
        $report = @(
            'Project ''GanttCreator.Core'' has the following package references',
            '   > Package                                    Reported   Requested   Severity',
            ''
        )

        & $script:scriptPath -FailOnVulnerability -Report $report *> $null
        $LASTEXITCODE | Should -Be 0
    }

    It 'exits 0 on a vulnerable report without -FailOnVulnerability (informational)' {
        $report = @(
            '   > Newtonsoft.Json                            12.0.1     12.0.1      High',
            ''
        )

        & $script:scriptPath -Report $report *> $null
        $LASTEXITCODE | Should -Be 0
    }

    It 'does not mistake the header row for a finding' {
        # The header carries the word Severity and no package, so a naive match on
        # the severity word would report a finding on every clean run.
        $report = @(
            '   > Package                                    Reported   Requested   Severity',
            ''
        )

        & $script:scriptPath -FailOnVulnerability -Report $report *> $null
        $LASTEXITCODE | Should -Be 0
    }
}