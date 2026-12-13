#requires -Version 7
<#
.SYNOPSIS
    Pester tests for build-release.ps1's R10.2 -Version/-DryRun seam.
#>

Describe 'build-release.ps1 -DryRun' {
    BeforeAll {
        $script:scriptPath = Join-Path $PSScriptRoot 'build-release.ps1'
    }

    It '-Version 1.2.3 prints the three version properties and exits 0' {
        $output = & $script:scriptPath -DryRun -Version 1.2.3 2>&1
        $LASTEXITCODE | Should -Be 0
        "$output" | Should -Match '-p:Version=1\.2\.3'
        "$output" | Should -Match '-p:FileVersion=1\.2\.3\.0'
        "$output" | Should -Match '-p:InformationalVersion=1\.2\.3'
        "$output" | Should -Match '-p:ContinuousIntegrationBuild=true'
        "$output" | Should -Match '-p:ExcelAddInUseVersionAsOutputVersion=true'
    }

    It 'a pre-release version keeps its suffix in InformationalVersion only' {
        $output = & $script:scriptPath -DryRun -Version 1.2.3-rc.1 2>&1
        $LASTEXITCODE | Should -Be 0
        "$output" | Should -Match '-p:FileVersion=1\.2\.3\.0'
        "$output" | Should -Match '-p:InformationalVersion=1\.2\.3-rc\.1'
    }

    It 'without -Version it prints no version property' {
        $output = & $script:scriptPath -DryRun 2>&1
        $LASTEXITCODE | Should -Be 0
        "$output" | Should -Not -Match '-p:Version='
        "$output" | Should -Not -Match '-p:FileVersion='
        "$output" | Should -Not -Match '-p:InformationalVersion='
        "$output" | Should -Not -Match 'ExcelAddInUseVersionAsOutputVersion'
        "$output" | Should -Match '--no-restore'
        "$output" | Should -Match '-warnaserror'
    }

    It '-DryRun never invokes dotnet (a nonexistent solution still exits 0)' {
        # Positive control: a real dotnet build of a missing solution fails;
        # DryRun exiting 0 proves dotnet was not invoked.
        $output = & $script:scriptPath -DryRun -Solution 'does-not-exist.slnx' -Version 1.2.3 2>&1
        $LASTEXITCODE | Should -Be 0
        "$output" | Should -Match 'does-not-exist\.slnx'
    }

    It '-OutputPath prints ExcelDnaPublishPath with the separator normalised exactly once' {
        $outDir = Join-Path $env:TEMP ("gantt-r102-build-" + [guid]::NewGuid().ToString('N'))
        $output = & $script:scriptPath -DryRun -OutputPath $outDir 2>&1
        $LASTEXITCODE | Should -Be 0
        "$output" | Should -Match "-p:ExcelDnaPublishPath=$([regex]::Escape($outDir))\\( |$)"
        "$output" | Should -Not -Match ([regex]::Escape($outDir) + '\\\\')

        $output = & $script:scriptPath -DryRun -OutputPath ($outDir + '\') 2>&1
        $LASTEXITCODE | Should -Be 0
        "$output" | Should -Match "-p:ExcelDnaPublishPath=$([regex]::Escape($outDir))\\( |$)"
        "$output" | Should -Not -Match ([regex]::Escape($outDir) + '\\\\')
    }

    It 'without -OutputPath it prints no ExcelDnaPublishPath' {
        $output = & $script:scriptPath -DryRun -Version 1.2.3 2>&1
        $LASTEXITCODE | Should -Be 0
        "$output" | Should -Not -Match 'ExcelDnaPublishPath'
    }

    It 'a malformed -Version exits 2 and names the refusal' {
        $output = & $script:scriptPath -DryRun -Version banana 2>&1
        $LASTEXITCODE | Should -Be 2
        "$output" | Should -Match 'invalid release version'
    }
}
