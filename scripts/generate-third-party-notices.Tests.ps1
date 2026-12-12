#requires -Version 7
<#
.SYNOPSIS
    Pester tests for generate-third-party-notices.ps1 (R10.7 notices slice).
#>

Describe 'generate-third-party-notices.ps1' {
    BeforeAll {
        $script:scriptPath = Join-Path $PSScriptRoot 'generate-third-party-notices.ps1'
        $script:tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('r10.7-notices-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $script:tempRoot -Force | Out-Null
        $script:packagesRoot = Join-Path $script:tempRoot 'packages'
        New-Item -ItemType Directory -Path $script:packagesRoot -Force | Out-Null

        function Invoke-Notices {
            param(
                [string]$Sbom,
                [string]$Packages,
                [string]$Out
            )
            $params = @{}
            if ($Sbom) { $params['SbomPath'] = $Sbom }
            if ($Packages) { $params['PackagesRoot'] = $Packages }
            if ($Out) { $params['OutputPath'] = $Out }
            $output = & $script:scriptPath @params 2>&1
            [pscustomobject]@{
                ExitCode = $LASTEXITCODE
                Output   = ($output -join "`n")
            }
        }

        function Write-Fixture {
            param([Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)][string]$Text)
            $path = Join-Path $script:tempRoot $Name
            $parent = Split-Path -Parent $path
            if ($parent -and -not (Test-Path -LiteralPath $parent)) {
                $null = New-Item -ItemType Directory -Path $parent -Force
            }
            [System.IO.File]::WriteAllText($path, $Text, [System.Text.UTF8Encoding]::new($false))
            $path
        }

        function Write-Nuspec {
            param(
                [Parameter(Mandatory)][string]$Id,
                [Parameter(Mandatory)][string]$Version,
                [Parameter(Mandatory)][string]$LicenceXml
            )
            $lower = $Id.ToLowerInvariant()
            $text = @"
<?xml version="1.0" encoding="utf-8"?>
<package xmlns="http://schemas.microsoft.com/packaging/2013/05/nuspec.xsd">
  <metadata>
    <id>$Id</id>
    <version>$Version</version>
$LicenceXml
  </metadata>
</package>
"@
            Write-Fixture -Name "packages/$lower/$Version/$lower.nuspec" -Text $text | Out-Null
        }

        function Write-Sbom {
            param([Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)][AllowEmptyCollection()][string[]]$Refs)
            $components = foreach ($ref in $Refs) {
                $at = $ref.LastIndexOf('@')
                $id = $ref.Substring(0, $at)
                $version = $ref.Substring($at + 1)
                [ordered]@{
                    type    = 'library'
                    'bom-ref' = "pkg:nuget/$ref"
                    name    = $id
                    version = $version
                    purl    = "pkg:nuget/$ref"
                }
            }
            $bom = [ordered]@{
                bomFormat    = 'CycloneDX'
                specVersion  = '1.5'
                serialNumber = 'urn:uuid:00000000-0000-0000-0000-000000000001'
                version      = 1
                metadata     = [ordered]@{ tools = @([ordered]@{ vendor = 'GanttCreator'; name = 'generate-sbom.ps1' }) }
                components   = @($components)
            }
            Write-Fixture -Name $Name -Text (($bom | ConvertTo-Json -Depth 10) + "`n")
        }

        Write-Nuspec -Id 'Alpha.Package' -Version '1.0.0' -LicenceXml '    <license type="expression">MIT</license>'
        Write-Nuspec -Id 'Beta.Package' -Version '2.3.4' -LicenceXml '    <license type="file">LICENSE.txt</license>'
        Write-Nuspec -Id 'Gamma.Package' -Version '0.9.0' -LicenceXml '    <licenseUrl>https://example.invalid/gamma-license.txt</licenseUrl>'
        Write-Nuspec -Id 'NoLicence.Package' -Version '3.2.1' -LicenceXml '    <description>No licence element at all.</description>'
        Write-Nuspec -Id 'Microsoft.Office.Interop.PowerPoint' -Version '15.0.4420.1018' -LicenceXml '    <description>The recorded PIA fixture.</description>'

        # Deliberately unsorted: the generator owns the ordering.
        $script:baseSbom = Write-Sbom -Name 'base/sbom.cdx.json' -Refs @(
            'Gamma.Package@0.9.0', 'Alpha.Package@1.0.0', 'Beta.Package@2.3.4'
        )
        $script:baseOut = Join-Path $script:tempRoot 'base/THIRD-PARTY-NOTICES.md'
    }

    AfterAll {
        if ($script:tempRoot -and (Test-Path -LiteralPath $script:tempRoot)) {
            Remove-Item -LiteralPath $script:tempRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    It 'extracts expression, file and licenceUrl licences into an ordinal-sorted table' {
        $result = Invoke-Notices -Sbom $script:baseSbom -Packages $script:packagesRoot -Out $script:baseOut
        $result.ExitCode | Should -Be 0

        $text = Get-Content -LiteralPath $script:baseOut -Raw -Encoding utf8
        $text | Should -Match '\| Alpha\.Package \| 1\.0\.0 \| MIT \| alpha\.package/1\.0\.0/alpha\.package\.nuspec \|'
        $text | Should -Match '\| Beta\.Package \| 2\.3\.4 \| file: LICENSE\.txt \|'
        $text | Should -Match '\| Gamma\.Package \| 0\.9\.0 \| https://example\.invalid/gamma-license\.txt \|'

        $alphaAt = $text.IndexOf('Alpha.Package')
        $betaAt = $text.IndexOf('Beta.Package')
        $gammaAt = $text.IndexOf('Gamma.Package')
        ($alphaAt -lt $betaAt -and $betaAt -lt $gammaAt) | Should -BeTrue
    }

    It 'two runs are byte-identical' {
        $secondOut = Join-Path $script:tempRoot 'second/THIRD-PARTY-NOTICES.md'
        $result = Invoke-Notices -Sbom $script:baseSbom -Packages $script:packagesRoot -Out $secondOut
        $result.ExitCode | Should -Be 0
        (Get-FileHash -LiteralPath $secondOut -Algorithm SHA256).Hash |
            Should -Be (Get-FileHash -LiteralPath $script:baseOut -Algorithm SHA256).Hash
    }

    It 'a package with no licence form exits 2 naming the package' {
        $sbom = Write-Sbom -Name 'nolicence/sbom.cdx.json' -Refs @('NoLicence.Package@3.2.1')
        $result = Invoke-Notices -Sbom $sbom -Packages $script:packagesRoot -Out (Join-Path $script:tempRoot 'nolicence/out.md')
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'NoLicence\.Package@3\.2\.1'
        $result.Output | Should -Match 'no licence expression'
    }

    It 'the recorded PowerPoint PIA exception emits an open-question row and invents no terms' {
        $sbom = Write-Sbom -Name 'pia/sbom.cdx.json' -Refs @('Microsoft.Office.Interop.PowerPoint@15.0.4420.1018')
        $out = Join-Path $script:tempRoot 'pia/THIRD-PARTY-NOTICES.md'
        $result = Invoke-Notices -Sbom $sbom -Packages $script:packagesRoot -Out $out
        $result.ExitCode | Should -Be 0

        $text = Get-Content -LiteralPath $out -Raw -Encoding utf8
        $text | Should -Match '\| Microsoft\.Office\.Interop\.PowerPoint \| 15\.0\.4420\.1018 \| Not stated in nuspec - open question'
        $text | Should -Match '## Open licence question'
        $text | Should -Match 'Microsoft\.Office\.Interop\.PowerPoint@15\.0\.4420\.1018'
        # No licence terms may be invented for the PIA row.
        $piaLine = ($text -split "`n" | Where-Object { $_ -match 'Microsoft\.Office\.Interop\.PowerPoint \|' })[0]
        $piaLine | Should -Not -Match 'MIT|Apache|BSD|Zlib|EULA|expression:'
    }

    It 'a missing nuspec exits 2 naming the package' {
        $sbom = Write-Sbom -Name 'missing/sbom.cdx.json' -Refs @('Ghost.Package@9.9.9')
        $result = Invoke-Notices -Sbom $sbom -Packages $script:packagesRoot -Out (Join-Path $script:tempRoot 'missing/out.md')
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'Ghost\.Package@9\.9\.9'
    }

    It 'a missing SBOM exits 2' {
        $missing = Join-Path $script:tempRoot 'no-such/sbom.cdx.json'
        $result = Invoke-Notices -Sbom $missing -Packages $script:packagesRoot -Out (Join-Path $script:tempRoot 'missing2/out.md')
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'SBOM file not found'
    }

    It 'an SBOM with no components exits 2' {
        $sbom = Write-Sbom -Name 'empty/sbom.cdx.json' -Refs @()
        $result = Invoke-Notices -Sbom $sbom -Packages $script:packagesRoot -Out (Join-Path $script:tempRoot 'empty/out.md')
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'no components'
    }
}
