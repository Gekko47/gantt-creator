#requires -Version 7
<#
.SYNOPSIS
    Pester tests for generate-sbom.ps1 (R10.7 SBOM generator slice).
#>

Describe 'generate-sbom.ps1' {
    BeforeAll {
        $script:scriptPath = Join-Path $PSScriptRoot 'generate-sbom.ps1'
        $script:repoRoot = Split-Path -Parent $PSScriptRoot
        $script:tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('r10.7-sbom-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $script:tempRoot -Force | Out-Null

        # In-process invocation with a hashtable splat: pwsh -File binds only
        # the first -LockFilePath value from a command line, so the array
        # parameter needs named binding to carry every fixture lock file.
        function Invoke-Sbom {
            param(
                [string[]]$Locks,
                [string]$Out,
                [string]$Validate,
                [string]$RepoRootPath
            )
            $params = @{}
            if ($Locks) { $params['LockFilePath'] = $Locks }
            if ($Out) { $params['OutputPath'] = $Out }
            if ($Validate) { $params['ValidatePath'] = $Validate }
            if ($RepoRootPath) { $params['RepoRoot'] = $RepoRootPath }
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

        function Get-LockText {
            param([string]$ExtraEntry = '')
            @"
{
  "version": 2,
  "dependencies": {
    "net10.0-windows7.0": {
      "Alpha.Package": { "type": "Direct", "requested": "[1.0.0, )", "resolved": "1.0.0" },
      "Beta.Package": { "type": "Transitive", "resolved": "2.3.4" },
      "Some.Project": { "type": "Project" }$ExtraEntry
    }
  }
}
"@
        }

        $script:lockA = Write-Fixture -Name 'a/packages.lock.json' -Text (Get-LockText)
        $script:lockB = Write-Fixture -Name 'b/packages.lock.json' -Text @"
{
  "version": 2,
  "dependencies": {
    "net10.0": {
      "Alpha.Package": { "type": "Direct", "requested": "[1.0.0, )", "resolved": "1.0.0" },
      "Delta.Package": { "type": "CentralTransitive", "resolved": "0.9.0" }
    }
  }
}
"@
        $script:baseLocks = @($script:lockA, $script:lockB)
        $script:baseOut = Join-Path $script:tempRoot 'base/sbom.cdx.json'

        function Invoke-Generate {
            param([string[]]$Locks, [string]$Out)
            Invoke-Sbom -Locks $Locks -Out $Out
        }

        function Read-Bom {
            param([Parameter(Mandatory)][string]$Path)
            Get-Content -LiteralPath $Path -Raw -Encoding utf8 | ConvertFrom-Json -AsHashtable
        }

        function Write-TamperedBom {
            param([Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)][scriptblock]$Tamper)
            $bom = Read-Bom -Path $script:baseOut
            & $Tamper $bom
            $path = Join-Path $script:tempRoot $Name
            [System.IO.File]::WriteAllText($path, ($bom | ConvertTo-Json -Depth 10), [System.Text.UTF8Encoding]::new($false))
            $path
        }
    }

    AfterAll {
        if ($script:tempRoot -and (Test-Path -LiteralPath $script:tempRoot)) {
            Remove-Item -LiteralPath $script:tempRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    It 'emits one component per lock-file package, deduplicated, Project entries excluded' {
        $result = Invoke-Generate -Locks $script:baseLocks -Out $script:baseOut
        $result.ExitCode | Should -Be 0

        $bom = Read-Bom -Path $script:baseOut
        $bom.bomFormat | Should -Be 'CycloneDX'
        $bom.specVersion | Should -Be '1.5'
        $bom.version | Should -Be 1
        $bom.serialNumber | Should -Match '^urn:uuid:[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$'

        $refs = @($bom.components | ForEach-Object { $_['bom-ref'] })
        $refs | Should -Be @(
            'pkg:nuget/Alpha.Package@1.0.0'
            'pkg:nuget/Beta.Package@2.3.4'
            'pkg:nuget/Delta.Package@0.9.0'
        )
        foreach ($component in $bom.components) {
            $component.type | Should -Be 'library'
            $component.purl | Should -Be $component['bom-ref']
            $component.purl | Should -Be "pkg:nuget/$($component.name)@$($component.version)"
        }
    }

    It 'two runs are byte-identical' {
        $secondOut = Join-Path $script:tempRoot 'second/sbom.cdx.json'
        $result = Invoke-Generate -Locks $script:baseLocks -Out $secondOut
        $result.ExitCode | Should -Be 0

        $firstHash = (Get-FileHash -LiteralPath $script:baseOut -Algorithm SHA256).Hash
        $secondHash = (Get-FileHash -LiteralPath $secondOut -Algorithm SHA256).Hash
        $secondHash | Should -Be $firstHash
        (Read-Bom -Path $secondOut).serialNumber | Should -Be (Read-Bom -Path $script:baseOut).serialNumber
    }

    It 'a missing lock file exits 2' {
        $missing = Join-Path $script:tempRoot 'no-such/packages.lock.json'
        $result = Invoke-Sbom -Locks @($missing) -Out (Join-Path $script:tempRoot 'missing/sbom.json')
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'lock file not found'
    }

    It 'an injected extra lock entry changes the component set' {
        $extraLock = Write-Fixture -Name 'extra/packages.lock.json' -Text (Get-LockText -ExtraEntry ",`n      `"Gamma.Package`": { `"type`": `"Direct`", `"resolved`": `"3.2.1`" }")
        $extraOut = Join-Path $script:tempRoot 'extra/sbom.cdx.json'
        $result = Invoke-Generate -Locks @($extraLock) -Out $extraOut
        $result.ExitCode | Should -Be 0

        $refs = @((Read-Bom -Path $extraOut).components | ForEach-Object { $_['bom-ref'] })
        $refs | Should -Contain 'pkg:nuget/Gamma.Package@3.2.1'
        (Read-Bom -Path $extraOut).serialNumber | Should -Not -Be (Read-Bom -Path $script:baseOut).serialNumber
    }

    It 'a component without a purl fails the structural validator' {
        $tampered = Write-TamperedBom -Name 'no-purl.json' -Tamper { param($bom) $bom.components[0].Remove('purl') }
        $result = Invoke-Sbom -Locks $script:baseLocks -Validate $tampered
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'purl'
    }

    It 'a SBOM whose component set differs from the lock files fails validation' {
        $extraLock = Write-Fixture -Name 'extra2/packages.lock.json' -Text (Get-LockText -ExtraEntry ",`n      `"Gamma.Package`": { `"type`": `"Direct`", `"resolved`": `"3.2.1`" }")
        $result = Invoke-Sbom -Locks @($extraLock) -Validate $script:baseOut
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'Gamma\.Package@3\.2\.1'
    }

    It 'tampered bomFormat, duplicate bom-ref and unsorted components each fail validation' {
        $wrongSpec = Write-TamperedBom -Name 'wrong-spec.json' -Tamper { param($bom) $bom.specVersion = '1.4' }
        $duplicate = Write-TamperedBom -Name 'duplicate.json' -Tamper { param($bom) $bom.components[1]['bom-ref'] = $bom.components[0]['bom-ref'] }
        $unsorted = Write-TamperedBom -Name 'unsorted.json' -Tamper {
            param($bom)
            $first = $bom.components[0]
            $bom.components[0] = $bom.components[1]
            $bom.components[1] = $first
        }
        foreach ($tampered in @($wrongSpec, $duplicate, $unsorted)) {
            $result = Invoke-Sbom -Locks $script:baseLocks -Validate $tampered
            $result.ExitCode | Should -Be 2
        }
    }

    It 'a package entry without a resolved version exits 2' {
        $badLock = Write-Fixture -Name 'bad/packages.lock.json' -Text @"
{
  "version": 2,
  "dependencies": {
    "net10.0": {
      "Broken.Package": { "type": "Direct", "requested": "[1.0.0, )" }
    }
  }
}
"@
        $result = Invoke-Sbom -Locks @($badLock) -Out (Join-Path $script:tempRoot 'bad/sbom.json')
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'resolved version'
    }

    It 'an empty lock-file package set exits 2' {
        $emptyLock = Write-Fixture -Name 'empty/packages.lock.json' -Text @"
{
  "version": 2,
  "dependencies": {
    "net10.0": {}
  }
}
"@
        $result = Invoke-Sbom -Locks @($emptyLock) -Out (Join-Path $script:tempRoot 'empty/sbom.json')
        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'empty package set'
    }

    It 'the committed lock files generate a valid SBOM' {
        $realOut = Join-Path $script:tempRoot 'real/sbom.cdx.json'
        $result = Invoke-Sbom -RepoRootPath $script:repoRoot -Out $realOut
        $result.ExitCode | Should -Be 0

        $bom = Read-Bom -Path $realOut
        @($bom.components).Count | Should -BeGreaterThan 0
        $refs = @($bom.components | ForEach-Object { $_['bom-ref'] })
        $refs | Should -Contain 'pkg:nuget/SkiaSharp@4.157.0'
        $refs | Should -Contain 'pkg:nuget/ExcelDna.AddIn@1.9.0'

        $validate = Invoke-Sbom -RepoRootPath $script:repoRoot -Validate $realOut
        $validate.ExitCode | Should -Be 0
    }
}
