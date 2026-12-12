#requires -Version 7
<#
.SYNOPSIS
    Pester tests for check-release-inventory.ps1 (R10.7 inventory slice).
#>

Describe 'check-release-inventory.ps1' {
    BeforeAll {
        $script:scriptPath = Join-Path $PSScriptRoot 'check-release-inventory.ps1'
        $script:sbomScriptPath = Join-Path $PSScriptRoot 'generate-sbom.ps1'
        $script:repoRoot = Split-Path -Parent $PSScriptRoot
        $script:tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('r10.7-inventory-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $script:tempRoot -Force | Out-Null

        function Invoke-Inventory {
            param(
                [string]$Publish,
                [string]$Sbom,
                [string]$Inventory
            )
            $params = @{}
            if ($Publish) { $params['PublishDir'] = $Publish }
            if ($Sbom) { $params['SbomPath'] = $Sbom }
            if ($Inventory) { $params['InventoryPath'] = $Inventory }
            $output = & $script:scriptPath @params 2>&1 6>&1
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

        function Get-BaseInventory {
            $publishOnly = [System.Collections.ArrayList]::new()
            $null = $publishOnly.Add([ordered]@{ file = 'app.dll'; reason = 'publish output packed into the XLL' })
            $null = $publishOnly.Add([ordered]@{ file = 'native.dll'; reason = 'loose native asset, publish copy only in this fixture' })
            $packages = [System.Collections.ArrayList]::new()
            $null = $packages.Add([ordered]@{ id = 'Alpha.Package'; version = '1.0.0'; delivery = 'packed'; reason = 'packed into the XLL' })
            $null = $packages.Add([ordered]@{ id = 'Beta.Package'; version = '2.3.4'; delivery = 'loose'; reason = 'loose native asset'; file = 'native.dll' })
            [ordered]@{
                shipped     = @('app-packed.xll')
                publishOnly = $publishOnly
                packages    = $packages
            }
        }

        function Write-Sbom {
            param([Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)][AllowEmptyCollection()][string[]]$Refs)
            $components = foreach ($ref in $Refs) {
                $at = $ref.LastIndexOf('@')
                [ordered]@{
                    type      = 'library'
                    'bom-ref' = "pkg:nuget/$ref"
                    name      = $ref.Substring(0, $at)
                    version   = $ref.Substring($at + 1)
                    purl      = "pkg:nuget/$ref"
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

        # Builds one fixture case: publish dir + SBOM + inventory, with an
        # optional tamper scriptblock applied to the inventory hashtable
        # and an optional extra publish file name.
        function Write-Case {
            param(
                [Parameter(Mandatory)][string]$Name,
                [scriptblock]$Tamper,
                [string]$ExtraPublishFile,
                [string[]]$SbomRefs = @('Alpha.Package@1.0.0', 'Beta.Package@2.3.4')
            )
            $caseRoot = Join-Path $script:tempRoot $Name
            $publishDir = Join-Path $caseRoot 'publish'
            New-Item -ItemType Directory -Path $publishDir -Force | Out-Null
            foreach ($file in @('app-packed.xll', 'app.dll', 'native.dll')) {
                [System.IO.File]::WriteAllText((Join-Path $publishDir $file), "fixture $file`n", [System.Text.UTF8Encoding]::new($false))
            }
            if ($ExtraPublishFile) {
                [System.IO.File]::WriteAllText((Join-Path $publishDir $ExtraPublishFile), "extra`n", [System.Text.UTF8Encoding]::new($false))
            }
            $inventory = Get-BaseInventory
            if ($Tamper) { & $Tamper $inventory }
            $inventoryPath = Write-Fixture -Name "$Name/inventory.json" -Text (($inventory | ConvertTo-Json -Depth 10) + "`n")
            $sbomPath = Write-Sbom -Name "$Name/sbom.cdx.json" -Refs $SbomRefs
            [pscustomobject]@{
                Publish   = $publishDir
                Sbom      = $sbomPath
                Inventory = $inventoryPath
            }
        }

        function Invoke-Case {
            param([Parameter(Mandatory)][object]$Case)
            Invoke-Inventory -Publish $Case.Publish -Sbom $Case.Sbom -Inventory $Case.Inventory
        }
    }

    AfterAll {
        if ($script:tempRoot -and (Test-Path -LiteralPath $script:tempRoot)) {
            Remove-Item -LiteralPath $script:tempRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    It 'a matching fixture passes, including a loose entry whose file is present' {
        $case = Write-Case -Name 'match'
        $result = Invoke-Case -Case $case
        $result.ExitCode | Should -Be 0
        $result.Output | Should -Match 'OK'
    }

    It 'an injected extra publish file fails' {
        $case = Write-Case -Name 'extra' -ExtraPublishFile 'surprise.dll'
        $result = Invoke-Case -Case $case
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'extra publish file'
        $result.Output | Should -Match 'surprise\.dll'
    }

    It 'a missing shipped file fails' {
        $case = Write-Case -Name 'missing-shipped' -Tamper {
            param($inv)
            $inv.shipped = @('app-packed.xll', 'ghost-packed.xll')
        }
        $result = Invoke-Case -Case $case
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'ghost-packed\.xll'
    }

    It 'an SBOM component with no packages entry fails' {
        $case = Write-Case -Name 'sbom-extra' -SbomRefs @('Alpha.Package@1.0.0', 'Beta.Package@2.3.4', 'Gamma.Package@3.2.1')
        $result = Invoke-Case -Case $case
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'Gamma\.Package@3\.2\.1'
    }

    It 'a packages entry with no SBOM component fails' {
        $case = Write-Case -Name 'packages-extra' -Tamper {
            param($inv)
            $null = $inv.packages.Add([ordered]@{ id = 'Gamma.Package'; version = '3.2.1'; delivery = 'host'; reason = 'fixture only' })
        }
        $result = Invoke-Case -Case $case
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'Gamma\.Package@3\.2\.1'
    }

    It 'a loose entry naming an absent file fails' {
        $case = Write-Case -Name 'loose-absent' -Tamper {
            param($inv)
            $inv.packages[1].file = 'absent-native.dll'
        }
        $result = Invoke-Case -Case $case
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'absent-native\.dll'
    }

    It 'a loose entry naming no file fails' {
        $case = Write-Case -Name 'loose-nofile' -Tamper {
            param($inv)
            $inv.packages[1].Remove('file')
        }
        $result = Invoke-Case -Case $case
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'names no file'
    }

    It 'an unknown delivery value fails' {
        $case = Write-Case -Name 'bad-delivery' -Tamper {
            param($inv)
            $inv.packages[0].delivery = 'teleported'
        }
        $result = Invoke-Case -Case $case
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'unknown delivery'
    }

    It 'a publishOnly entry without a reason fails' {
        $case = Write-Case -Name 'no-reason' -Tamper {
            param($inv)
            $inv.publishOnly[0].Remove('reason')
        }
        $result = Invoke-Case -Case $case
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'has no reason'
    }

    It 'a missing publish directory exits 2' {
        $case = Write-Case -Name 'missing-publish'
        $result = Invoke-Inventory -Publish (Join-Path $script:tempRoot 'missing-publish/no-such-dir') -Sbom $case.Sbom -Inventory $case.Inventory
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'publish directory not found'
    }

    It 'the committed approved inventory packages match the committed lock-file SBOM set' {
        $sbomOut = Join-Path $script:tempRoot 'committed/sbom.cdx.json'
        $generateOutput = & $script:sbomScriptPath -RepoRoot $script:repoRoot -OutputPath $sbomOut 2>&1
        $LASTEXITCODE | Should -Be 0
        $generateOutput | Out-Null

        $bom = Get-Content -LiteralPath $sbomOut -Raw -Encoding utf8 | ConvertFrom-Json
        $sbomKeys = @($bom.components | ForEach-Object { "$($_.name)@$($_.version)" } | Sort-Object)

        $inventoryPath = Join-Path $script:repoRoot 'docs/evidence/R10.7-approved-inventory.json'
        $inventory = Get-Content -LiteralPath $inventoryPath -Raw -Encoding utf8 | ConvertFrom-Json
        $packageKeys = @($inventory.packages | ForEach-Object { "$($_.id)@$($_.version)" } | Sort-Object)

        $packageKeys | Should -Be $sbomKeys
    }
}
