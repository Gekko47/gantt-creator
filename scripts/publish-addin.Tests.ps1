#requires -Version 7
<#
.SYNOPSIS
    Pester tests for publish-addin.ps1's R10.2 -Version/-OutputPath/-DryRun seam.
#>

Describe 'publish-addin.ps1 -DryRun' {
    BeforeAll {
        $script:scriptPath = Join-Path $PSScriptRoot 'publish-addin.ps1'
        $script:outDir = Join-Path $env:TEMP ("gantt-r102-publish-" + [guid]::NewGuid().ToString('N'))
    }

    It '-Version and -OutputPath print the three version properties and PublishDir' {
        $output = & $script:scriptPath -DryRun -Version 1.2.3 -OutputPath $script:outDir 2>&1
        $LASTEXITCODE | Should -Be 0
        "$output" | Should -Match '-p:Version=1\.2\.3'
        "$output" | Should -Match '-p:FileVersion=1\.2\.3\.0'
        "$output" | Should -Match '-p:InformationalVersion=1\.2\.3'
        "$output" | Should -Match "-p:PublishDir=$([regex]::Escape($script:outDir))\\"
        "$output" | Should -Match '-p:ExcelAddInUseVersionAsOutputVersion=true'
    }

    It 'a path without a trailing separator is normalised exactly once' {
        $output = & $script:scriptPath -DryRun -OutputPath $script:outDir 2>&1
        $LASTEXITCODE | Should -Be 0
        "$output" | Should -Match "-p:PublishDir=$([regex]::Escape($script:outDir))\\( |$)"
        "$output" | Should -Not -Match ([regex]::Escape($script:outDir) + '\\\\')
    }

    It 'a path already ending in a separator is not doubled' {
        $withSep = $script:outDir + '\'
        $output = & $script:scriptPath -DryRun -OutputPath $withSep 2>&1
        $LASTEXITCODE | Should -Be 0
        "$output" | Should -Match "-p:PublishDir=$([regex]::Escape($script:outDir))\\( |$)"
        "$output" | Should -Not -Match ([regex]::Escape($script:outDir) + '\\\\')
    }

    It 'without -Version and -OutputPath it prints no version property and no PublishDir' {
        $output = & $script:scriptPath -DryRun 2>&1
        $LASTEXITCODE | Should -Be 0
        "$output" | Should -Not -Match '-p:Version='
        "$output" | Should -Not -Match 'ExcelAddInUseVersionAsOutputVersion'
        "$output" | Should -Not -Match '-p:PublishDir='
        "$output" | Should -Match '--no-build'
    }

    It '-DryRun never invokes dotnet (it exits 0 without building)' {
        # Positive control: the publish target project exists, so a real
        # publish would take seconds and write output; DryRun returns the
        # single resolved argument line immediately.
        $output = & $script:scriptPath -DryRun -Version 1.2.3 -OutputPath $script:outDir 2>&1
        $LASTEXITCODE | Should -Be 0
        @($output).Count | Should -Be 1
        "$output" | Should -Match '^dotnet publish '
    }

    It 'a malformed -Version exits 2 and names the refusal' {
        $output = & $script:scriptPath -DryRun -Version banana 2>&1
        $LASTEXITCODE | Should -Be 2
        "$output" | Should -Match 'invalid release version'
    }
}
