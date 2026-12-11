#requires -Version 7
<#
.SYNOPSIS
    Pester tests for collect-release-evidence.ps1 (R10.5 evidence collector).

.DESCRIPTION
    Every case runs under a temp root with fixture gate results and
    fixture R10.2/R10.3/R10.7 artifacts; no gate is actually run and no
    real release artifact is read. The eight facts named by the R10.5
    work item come first, followed by positive tests for the remaining
    validators (malformed version, missing signing artifact, unknown
    gate id, duplicate gate result, missing gate report, and the
    unsigned-catalog default refusal). Happy-path runs pass
    -AllowUnsignedCatalog, the collector's explicit test path; the
    default signing refusal is pinned separately.
#>

Describe 'collect-release-evidence.ps1' {
    BeforeAll {
        $script:scriptPath = Join-Path $PSScriptRoot 'collect-release-evidence.ps1'
        $script:workDir = Join-Path $env:TEMP ("gantt-r105-collect-" + [guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $script:workDir -Force
        $script:hostFreeGateIds = @(
            'G-QUICK', 'G-FULL', 'G-LOCKED', 'G-VULN', 'G-GOLDEN',
            'G-GLYPH', 'G-DETERMINISM', 'G-SIGN', 'G-SBOM', 'G-OFFLINE'
        )

        function Get-Sha256Hex {
            param([Parameter(Mandatory)][string]$FilePath)
            (Get-FileHash -LiteralPath $FilePath -Algorithm SHA256 -ErrorAction Stop).Hash.ToLowerInvariant()
        }

        function Get-Fixture {
            param(
                [string]$OmitGateId = '',
                [string]$OmitGateHostId = '',
                [string]$FailGateId = '',
                [string]$ExtraGateId = '',
                [string]$DuplicateGateId = '',
                [string]$MissingReportGateId = '',
                [switch]$TamperPayloadAfterChecksums,
                [switch]$EscapeChecksumsEntry
            )
            $dir = Join-Path $script:workDir ('fixture-' + [guid]::NewGuid().ToString('N'))
            $null = New-Item -ItemType Directory -Path $dir -Force
            $reportsDir = Join-Path $dir 'reports'
            $null = New-Item -ItemType Directory -Path $reportsDir -Force

            $matrix = @(
                '# Fixture matrix',
                '',
                '| Host ID | Role | Windows build | Office edition/SKU | Office build | Channel | Bitness | Result | Evidence | Date |',
                '| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |',
                '| `runner-primary` | self-hosted runner | Windows 11 25H2 26200 | Microsoft 365 desktop | 16.0.20625.20142 | Current Channel | x64 | `supported` | `docs/STATUS.md` | 2026-11-24 |',
                '| `clean-win11` | clean reference machine | Windows 11 | Not recorded | Not recorded | Not recorded | x64 | `untested` | No clean machine exists | - |',
                '| `x86-office` | additional reference machine | Any | Any | Any | Any | x86 | `unsupported` | x64 only | - |',
                ''
            ) -join "`n"
            $matrixPath = Join-Path $dir 'SUPPORTED-OFFICE-MATRIX.md'
            [System.IO.File]::WriteAllText($matrixPath, $matrix, [System.Text.UTF8Encoding]::new($false))

            $sbomPath = Join-Path $dir 'sbom.cdx.json'
            [System.IO.File]::WriteAllText($sbomPath, "{`"bomFormat`":`"CycloneDX`",`"specVersion`":`"1.5`"}`n", [System.Text.UTF8Encoding]::new($false))
            $noticesPath = Join-Path $dir 'THIRD-PARTY-NOTICES.md'
            [System.IO.File]::WriteAllText($noticesPath, "# Fixture notices`n", [System.Text.UTF8Encoding]::new($false))
            $signingPath = Join-Path $dir 'signing.json'
            [System.IO.File]::WriteAllText($signingPath, "{`"status`":`"signed`",`"files`":[]}`n", [System.Text.UTF8Encoding]::new($false))

            $payloadPath = Join-Path $dir 'payload.txt'
            [System.IO.File]::WriteAllText($payloadPath, "fixture payload`n", [System.Text.UTF8Encoding]::new($false))
            $checksumsPath = Join-Path $dir 'checksums.sha256'
            $payloadHash = Get-Sha256Hex -FilePath $payloadPath
            [System.IO.File]::WriteAllText($checksumsPath, "$payloadHash  payload.txt`n", [System.Text.UTF8Encoding]::new($false))
            if ($TamperPayloadAfterChecksums) {
                [System.IO.File]::AppendAllText($payloadPath, "tampered`n", [System.Text.UTF8Encoding]::new($false))
            }
            if ($EscapeChecksumsEntry) {
                # The escaped file exists outside the checksums directory and
                # its hash is correct, so only the escape check can refuse it.
                $outsidePath = Join-Path $script:workDir ('outside-' + [guid]::NewGuid().ToString('N') + '.txt')
                [System.IO.File]::WriteAllText($outsidePath, "outside the bundle`n", [System.Text.UTF8Encoding]::new($false))
                $outsideHash = Get-Sha256Hex -FilePath $outsidePath
                $outsideName = Split-Path -Leaf $outsidePath
                [System.IO.File]::WriteAllText($checksumsPath, "$outsideHash  ..\$outsideName`n", [System.Text.UTF8Encoding]::new($false))
            }

            $gates = @()
            $addGate = {
                param([string]$Id, [string]$HostId)
                if ($Id -eq $OmitGateId -and ($OmitGateHostId -eq '' -or $HostId -eq $OmitGateHostId)) { return $null }
                $reportName = "$Id-$HostId.txt"
                if ($Id -ne $MissingReportGateId) {
                    [System.IO.File]::WriteAllText((Join-Path $reportsDir $reportName), "report for $Id on $HostId`n", [System.Text.UTF8Encoding]::new($false))
                }
                [ordered]@{
                    id            = $Id
                    hostId        = $HostId
                    command       = "fixture $Id"
                    startedAtUtc  = '2026-12-11T00:00:00.0000000Z'
                    finishedAtUtc = '2026-12-11T00:01:00.0000000Z'
                    exitCode      = $(if ($Id -eq $FailGateId) { 1 } else { 0 })
                    reportPath    = "reports/$reportName"
                }
            }
            foreach ($gateSpec in @(
                    @('G-OFFICE', 'runner-primary'),
                    @('G-FONT', 'runner-primary')
                )) {
                $gateEntry = & $addGate $gateSpec[0] $gateSpec[1]
                if ($null -ne $gateEntry) { $gates += $gateEntry }
            }
            foreach ($id in $script:hostFreeGateIds) {
                $gateEntry = & $addGate $id 'runner-primary'
                if ($null -ne $gateEntry) { $gates += $gateEntry }
            }
            if ($ExtraGateId) {
                $gates += [ordered]@{
                    id = $ExtraGateId; hostId = 'runner-primary'; command = 'fixture extra'
                    startedAtUtc = '2026-12-11T00:00:00.0000000Z'; finishedAtUtc = '2026-12-11T00:01:00.0000000Z'
                    exitCode = 0; reportPath = ''
                }
            }
            if ($DuplicateGateId) {
                $gates += [ordered]@{
                    id = $DuplicateGateId; hostId = 'runner-primary'; command = 'fixture duplicate'
                    startedAtUtc = '2026-12-11T00:00:00.0000000Z'; finishedAtUtc = '2026-12-11T00:01:00.0000000Z'
                    exitCode = 0; reportPath = ''
                }
            }

            $gateResultsPath = Join-Path $dir 'gate-results.json'
            $gateJson = ConvertTo-Json -InputObject ([ordered]@{ gates = @($gates) }) -Depth 5
            [System.IO.File]::WriteAllText($gateResultsPath, $gateJson + "`n", [System.Text.UTF8Encoding]::new($false))

            @{
                Dir             = $dir
                MatrixPath      = $matrixPath
                GateResultsPath = $gateResultsPath
                SbomPath        = $sbomPath
                NoticesPath     = $noticesPath
                SigningPath     = $signingPath
                ChecksumsPath   = $checksumsPath
                ManifestRoot    = (Join-Path $dir 'manifest')
            }
        }

        function Invoke-Collector {
            param(
                [Parameter(Mandatory)][hashtable]$Fixture,
                [string]$Version = '1.2.3',
                [string]$SbomPath = '',
                [string]$NoticesPath = '',
                [string]$SigningPath = '',
                [string]$ChecksumsPath = '',
                [switch]$AllowUnsignedCatalog
            )
            $params = @{
                Version     = $Version
                MatrixPath  = $Fixture.MatrixPath
                ManifestRoot = $Fixture.ManifestRoot
                GateResults = $Fixture.GateResultsPath
                Sbom        = $(if ($SbomPath) { $SbomPath } else { $Fixture.SbomPath })
                Notices     = $(if ($NoticesPath) { $NoticesPath } else { $Fixture.NoticesPath })
                Signing     = $(if ($SigningPath) { $SigningPath } else { $Fixture.SigningPath })
                Checksums   = $(if ($ChecksumsPath) { $ChecksumsPath } else { $Fixture.ChecksumsPath })
            }
            if ($AllowUnsignedCatalog) { $params['AllowUnsignedCatalog'] = $true }
            $output = & $script:scriptPath @params 2>&1
            @{ Output = "$output"; ExitCode = $LASTEXITCODE }
        }

        function Get-Manifest {
            param([Parameter(Mandatory)][hashtable]$Fixture)
            Get-Content -LiteralPath (Join-Path $Fixture.ManifestRoot 'evidence.json') -Raw | ConvertFrom-Json
        }
    }

    AfterAll {
        if (Test-Path -LiteralPath $script:workDir) {
            Remove-Item -LiteralPath $script:workDir -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    It 'A_supported_row_without_a_G_OFFICE_result_fails' {
        $fixture = Get-Fixture -OmitGateId 'G-OFFICE' -OmitGateHostId 'runner-primary'

        $result = Invoke-Collector -Fixture $fixture -AllowUnsignedCatalog

        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'G-OFFICE'
        Test-Path -LiteralPath (Join-Path $fixture.ManifestRoot 'evidence.cat') | Should -BeFalse
    }

    It 'A_failed_gate_exits_2_and_names_the_gate' {
        $fixture = Get-Fixture -FailGateId 'G-QUICK'

        $result = Invoke-Collector -Fixture $fixture -AllowUnsignedCatalog

        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'G-QUICK'
        Test-Path -LiteralPath (Join-Path $fixture.ManifestRoot 'evidence.cat') | Should -BeFalse
    }

    It 'An_untested_matrix_row_is_recorded_not_omitted' {
        $fixture = Get-Fixture

        $result = Invoke-Collector -Fixture $fixture -AllowUnsignedCatalog
        $result.ExitCode | Should -Be 0

        $manifest = Get-Manifest -Fixture $fixture
        $cleanRow = @($manifest.matrix | Where-Object { $_.hostId -eq 'clean-win11' })
        $cleanRow.Count | Should -Be 1
        $cleanRow[0].result | Should -Be 'untested'
        @($manifest.matrix | Where-Object { $_.hostId -eq 'x86-office' }).Count | Should -Be 0
    }

    It 'A_missing_SBOM_or_notices_artifact_fails' {
        $fixture = Get-Fixture
        $missingSbom = Invoke-Collector -Fixture $fixture -SbomPath (Join-Path $fixture.Dir 'no-sbom.json') -AllowUnsignedCatalog
        $missingSbom.ExitCode | Should -Be 2
        $missingSbom.Output | Should -Match 'sbom'

        $fixture2 = Get-Fixture
        $missingNotices = Invoke-Collector -Fixture $fixture2 -NoticesPath (Join-Path $fixture2.Dir 'no-notices.md') -AllowUnsignedCatalog
        $missingNotices.ExitCode | Should -Be 2
        $missingNotices.Output | Should -Match 'notices'
    }

    It 'A_checksum_mismatch_between_the_record_and_the_file_fails' {
        $fixture = Get-Fixture -TamperPayloadAfterChecksums

        $result = Invoke-Collector -Fixture $fixture -AllowUnsignedCatalog

        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'checksum mismatch'
        $result.Output | Should -Match 'payload\.txt'
    }

    It 'The_manifest_has_every_required_schema_field' {
        $fixture = Get-Fixture

        $result = Invoke-Collector -Fixture $fixture -AllowUnsignedCatalog
        $result.ExitCode | Should -Be 0

        $manifest = Get-Manifest -Fixture $fixture
        $manifest.schemaVersion | Should -Be 1
        $manifest.releaseVersion | Should -Be '1.2.3'
        $manifest.commit | Should -Match '^[0-9a-f]{40}$'
        # Asserted on the raw JSON: ConvertFrom-Json materialises the
        # timestamp as a DateTime, whose string form is culture-formatted.
        $rawManifest = [System.IO.File]::ReadAllText((Join-Path $fixture.ManifestRoot 'evidence.json'))
        $rawManifest | Should -Match '"generatedAtUtc": "\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}'
        @($manifest.matrix).Count | Should -Be 2
        $supportedRow = @($manifest.matrix | Where-Object { $_.hostId -eq 'runner-primary' })[0]
        $supportedRow.result | Should -Be 'supported'
        $supportedRow.windowsBuild | Should -Be 'Windows 11 25H2 26200'
        $supportedRow.officeBuild | Should -Be '16.0.20625.20142'
        $supportedRow.channel | Should -Be 'Current Channel'
        $supportedRow.bitness | Should -Be 'x64'
        $supportedRow.gates | Should -Contain 'G-OFFICE'
        $supportedRow.gates | Should -Contain 'G-FONT'
        foreach ($id in $script:hostFreeGateIds) {
            $supportedRow.gates | Should -Contain $id
        }

        @($manifest.gates).Count | Should -Be 12
        foreach ($gate in $manifest.gates) {
            $gate.id | Should -Not -BeNullOrEmpty
            $gate.hostId | Should -Be 'runner-primary'
            $gate.command | Should -Not -BeNullOrEmpty
            $gate.startedAtUtc | Should -Not -BeNullOrEmpty
            $gate.finishedAtUtc | Should -Not -BeNullOrEmpty
            $gate.exitCode | Should -Be 0
            $gate.reportSha256 | Should -Match '^[0-9a-f]{64}$'
        }

        $manifest.artifacts.checksums.sha256 | Should -Be (Get-Sha256Hex -FilePath $fixture.ChecksumsPath)
        $manifest.sbom.sha256 | Should -Be (Get-Sha256Hex -FilePath $fixture.SbomPath)
        $manifest.notices.sha256 | Should -Be (Get-Sha256Hex -FilePath $fixture.NoticesPath)
        $manifest.signing.sha256 | Should -Be (Get-Sha256Hex -FilePath $fixture.SigningPath)
        Test-Path -LiteralPath (Join-Path $fixture.ManifestRoot 'evidence.cat') -PathType Leaf | Should -BeTrue
    }

    It 'Test_FileCatalog_returns_ValidationFailed_after_a_manifest_file_is_tampered_with' {
        $fixture = Get-Fixture

        $result = Invoke-Collector -Fixture $fixture -AllowUnsignedCatalog
        $result.ExitCode | Should -Be 0

        $catalogPath = Join-Path $fixture.ManifestRoot 'evidence.cat'
        $before = Test-FileCatalog -Detailed -CatalogFilePath $catalogPath -Path $fixture.ManifestRoot
        [string]$before.Status | Should -Be 'Valid'

        [System.IO.File]::AppendAllText((Join-Path $fixture.ManifestRoot 'evidence.json'), ' ', [System.Text.UTF8Encoding]::new($false))
        $after = Test-FileCatalog -Detailed -CatalogFilePath $catalogPath -Path $fixture.ManifestRoot
        [string]$after.Status | Should -Be 'ValidationFailed'
    }

    It 'A_missing_checksums_file_fails_before_a_catalog_is_created' {
        $fixture = Get-Fixture

        $result = Invoke-Collector -Fixture $fixture -ChecksumsPath (Join-Path $fixture.Dir 'no-checksums.sha256') -AllowUnsignedCatalog

        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'checksums'
        Test-Path -LiteralPath (Join-Path $fixture.ManifestRoot 'evidence.cat') | Should -BeFalse
        Test-Path -LiteralPath (Join-Path $fixture.ManifestRoot 'evidence.json') | Should -BeFalse
    }

    It 'A_checksums_entry_that_escapes_the_checksums_directory_fails' {
        $fixture = Get-Fixture -EscapeChecksumsEntry

        $result = Invoke-Collector -Fixture $fixture -AllowUnsignedCatalog

        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'escapes the checksums directory'
        Test-Path -LiteralPath (Join-Path $fixture.ManifestRoot 'evidence.cat') | Should -BeFalse
        Test-Path -LiteralPath (Join-Path $fixture.ManifestRoot 'evidence.json') | Should -BeFalse
    }

    It 'A_malformed_version_fails' {
        $fixture = Get-Fixture

        $result = Invoke-Collector -Fixture $fixture -Version 'not-a-version' -AllowUnsignedCatalog

        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'version'
    }

    It 'A_missing_signing_artifact_fails' {
        $fixture = Get-Fixture

        $result = Invoke-Collector -Fixture $fixture -SigningPath (Join-Path $fixture.Dir 'no-signing.json') -AllowUnsignedCatalog

        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'signing'
    }

    It 'An_unknown_gate_id_fails' {
        $fixture = Get-Fixture -ExtraGateId 'G-BOGUS'

        $result = Invoke-Collector -Fixture $fixture -AllowUnsignedCatalog

        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'G-BOGUS'
    }

    It 'A_duplicate_gate_result_fails' {
        $fixture = Get-Fixture -DuplicateGateId 'G-QUICK'

        $result = Invoke-Collector -Fixture $fixture -AllowUnsignedCatalog

        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'duplicate'
        $result.Output | Should -Match 'G-QUICK'
    }

    It 'A_missing_gate_report_file_fails' {
        $fixture = Get-Fixture -MissingReportGateId 'G-FONT'

        $result = Invoke-Collector -Fixture $fixture -AllowUnsignedCatalog

        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'G-FONT'
        $result.Output | Should -Match 'report'
    }

    It 'A_throwing_Test_FileCatalog_removes_evidence_residue_and_refuses' {
        $fixture = Get-Fixture
        # Shadow the cmdlet in this It scope only: the collector is invoked
        # in-process with &, so its Test-FileCatalog call resolves here and
        # throws, exercising the residue-removal handler host-free. The
        # Get-AuthenticodeSignature throw path is not constructible this way:
        # reaching it requires a successful child-process signing run first.
        function Test-FileCatalog {
            [Diagnostics.CodeAnalysis.SuppressMessage('PSAvoidOverwritingBuiltInCmdlets', '',
                Justification = 'Deliberate in-scope shadow for this one It only: the collector runs in-process with &, so this throwing stand-in exercises its Test-FileCatalog residue-removal handler host-free. Removed in the finally below; no other test sees it.')]
            [CmdletBinding()]
            param([switch]$Detailed, [string]$CatalogFilePath, [string]$Path)
            throw 'fixture Test-FileCatalog failure'
        }
        try {
            $result = Invoke-Collector -Fixture $fixture -AllowUnsignedCatalog
        } finally {
            Remove-Item -Path 'function:Test-FileCatalog' -ErrorAction SilentlyContinue
        }

        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'Test-FileCatalog failed'
        Test-Path -LiteralPath (Join-Path $fixture.ManifestRoot 'evidence.cat') | Should -BeFalse
        Test-Path -LiteralPath (Join-Path $fixture.ManifestRoot 'evidence.json') | Should -BeFalse
    }

    It 'A_throwing_Get_AuthenticodeSignature_removes_evidence_residue_and_refuses' {
        $fixture = Get-Fixture
        $savedCertPath = $env:GANTTCREATOR_SIGNING_PFX_PATH
        $savedTimestamp = $env:GANTTCREATOR_TIMESTAMP_SERVER
        # Shadow both calls in this It scope only: the collector is invoked
        # in-process with &, so its calls resolve here. Reaching the
        # Get-AuthenticodeSignature check requires the preceding child-process
        # signing run (pwsh sign-release.ps1) to exit 0 first, so the pwsh
        # shadow (a function outranks the external pwsh executable) succeeds
        # host-free and writes the catalog-signing.json residue a real child
        # run would leave; the Get-AuthenticodeSignature shadow then throws,
        # exercising the residue-removal handler at the signature check.
        # Both shadows are removed in the finally below; no other test sees
        # them.
        function pwsh {
            param([Parameter(ValueFromRemainingArguments = $true)][object[]]$RemainingArgs)
            $evidenceIndex = [Array]::IndexOf($RemainingArgs, '-EvidencePath')
            if ($evidenceIndex -ge 0 -and $evidenceIndex + 1 -lt $RemainingArgs.Count) {
                [System.IO.File]::WriteAllText([string]$RemainingArgs[$evidenceIndex + 1], "{}`n", [System.Text.UTF8Encoding]::new($false))
            }
            $global:LASTEXITCODE = 0
        }
        function Get-AuthenticodeSignature {
            [Diagnostics.CodeAnalysis.SuppressMessage('PSAvoidOverwritingBuiltInCmdlets', '',
                Justification = 'Deliberate in-scope shadow for this one It only: the collector runs in-process with &, so this throwing stand-in exercises its Get-AuthenticodeSignature residue-removal handler host-free. Removed in the finally below; no other test sees it.')]
            [CmdletBinding()]
            param([string]$FilePath)
            throw 'fixture Get-AuthenticodeSignature failure'
        }
        try {
            $env:GANTTCREATOR_SIGNING_PFX_PATH = $null
            $env:GANTTCREATOR_TIMESTAMP_SERVER = $null
            $result = Invoke-Collector -Fixture $fixture
        } finally {
            Remove-Item -Path 'function:pwsh' -ErrorAction SilentlyContinue
            Remove-Item -Path 'function:Get-AuthenticodeSignature' -ErrorAction SilentlyContinue
            $env:GANTTCREATOR_SIGNING_PFX_PATH = $savedCertPath
            $env:GANTTCREATOR_TIMESTAMP_SERVER = $savedTimestamp
        }

        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'Get-AuthenticodeSignature failed'
        Test-Path -LiteralPath (Join-Path $fixture.ManifestRoot 'evidence.cat') | Should -BeFalse
        Test-Path -LiteralPath (Join-Path $fixture.ManifestRoot 'evidence.json') | Should -BeFalse
        Test-Path -LiteralPath (Join-Path $fixture.ManifestRoot 'catalog-signing.json') | Should -BeFalse
    }

    It 'An_unsigned_catalog_is_refused_by_default' {
        $fixture = Get-Fixture
        $savedCertPath = $env:GANTTCREATOR_SIGNING_PFX_PATH
        $savedTimestamp = $env:GANTTCREATOR_TIMESTAMP_SERVER
        try {
            $env:GANTTCREATOR_SIGNING_PFX_PATH = $null
            $env:GANTTCREATOR_TIMESTAMP_SERVER = $null
            $result = Invoke-Collector -Fixture $fixture
        } finally {
            $env:GANTTCREATOR_SIGNING_PFX_PATH = $savedCertPath
            $env:GANTTCREATOR_TIMESTAMP_SERVER = $savedTimestamp
        }

        $result.ExitCode | Should -Be 2
        $result.Output | Should -Match 'catalog signing failed'
        Test-Path -LiteralPath (Join-Path $fixture.ManifestRoot 'evidence.cat') | Should -BeFalse
        Test-Path -LiteralPath (Join-Path $fixture.ManifestRoot 'evidence.json') | Should -BeFalse
    }
}
