#requires -Version 7
<#
.SYNOPSIS
    Pester tests for sign-release.ps1 (R10.3 secret-free signing hook).

.DESCRIPTION
    All fixture files live under the Pester temp directory. One shared
    self-signed code-signing certificate (CN=GanttCreator-Test) is created
    in BeforeAll, exported to a temporary PFX, and removed from the
    certificate store in AfterAll; the seven facts assert against that
    one certificate rather than creating one per fact. The three signing
    environment variables are cleared before every fact so a developer
    machine with signing secrets configured cannot leak into a fact.
#>

Describe 'sign-release.ps1' {
    BeforeAll {
        $script:scriptPath = Join-Path $PSScriptRoot 'sign-release.ps1'
        $script:workDir = Join-Path $env:TEMP ("gantt-r103-sign-" + [guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $script:workDir -Force

        $script:savedEnv = @{}
        foreach ($name in @('GANTTCREATOR_SIGNING_PFX_PATH', 'GANTTCREATOR_SIGNING_PFX_PASSWORD', 'GANTTCREATOR_TIMESTAMP_SERVER')) {
            $script:savedEnv[$name] = [System.Environment]::GetEnvironmentVariable($name)
        }

        function ConvertTo-FixtureSecureString {
            param([Parameter(Mandatory)][string]$Text)
            $secure = [System.Security.SecureString]::new()
            foreach ($char in $Text.ToCharArray()) {
                $secure.AppendChar($char)
            }
            $secure
        }

        $script:cert = New-SelfSignedCertificate -Type CodeSigningCert -Subject 'CN=GanttCreator-Test' `
            -CertStoreLocation 'Cert:\CurrentUser\My' -HashAlgorithm SHA256 -KeyUsage DigitalSignature
        $script:thumbprint = $script:cert.Thumbprint
        $script:pfxPasswordText = 'gantt-r103-fixture-password'
        $script:pfxPath = Join-Path $script:workDir 'test-signing.pfx'
        Export-PfxCertificate -Cert $script:cert -FilePath $script:pfxPath `
            -Password (ConvertTo-FixtureSecureString -Text $script:pfxPasswordText) | Out-Null
        $script:pfxSecure = ConvertTo-FixtureSecureString -Text $script:pfxPasswordText

        function Get-FixtureFile {
            param(
                [Parameter(Mandatory)][string]$Name,
                [Parameter(Mandatory)][string]$Content
            )
            $dir = Join-Path $script:workDir ([guid]::NewGuid().ToString('N'))
            $null = New-Item -ItemType Directory -Path $dir -Force
            $file = Join-Path $dir $Name
            [System.IO.File]::WriteAllText($file, $content)
            $file
        }

        function Get-FixtureHash {
            param([Parameter(Mandatory)][string]$FilePath)
            # ReadWrite sharing: a just-failed Set-AuthenticodeSignature can
            # still hold the fixture open in this process, and Get-FileHash
            # would refuse it. The signing call has returned, so the bytes
            # are stable; sharing only widens the read.
            $stream = [System.IO.FileStream]::new($FilePath, [System.IO.FileMode]::Open,
                [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
            try {
                $sha = [System.Security.Cryptography.SHA256]::Create()
                try {
                    ([System.BitConverter]::ToString($sha.ComputeHash($stream))).Replace('-', '')
                } finally {
                    $sha.Dispose()
                }
            } finally {
                $stream.Dispose()
            }
        }
    }

    BeforeEach {
        foreach ($name in @('GANTTCREATOR_SIGNING_PFX_PATH', 'GANTTCREATOR_SIGNING_PFX_PASSWORD', 'GANTTCREATOR_TIMESTAMP_SERVER')) {
            Remove-Item -LiteralPath "Env:$name" -ErrorAction SilentlyContinue
        }
    }

    AfterAll {
        foreach ($name in @('GANTTCREATOR_SIGNING_PFX_PATH', 'GANTTCREATOR_SIGNING_PFX_PASSWORD', 'GANTTCREATOR_TIMESTAMP_SERVER')) {
            $saved = $script:savedEnv[$name]
            if ($null -eq $saved) {
                Remove-Item -LiteralPath "Env:$name" -ErrorAction SilentlyContinue
            } else {
                [System.Environment]::SetEnvironmentVariable($name, $saved)
            }
        }
        if ($script:thumbprint) {
            Remove-Item -LiteralPath "Cert:\CurrentUser\My\$($script:thumbprint)" -Force -ErrorAction SilentlyContinue
        }
        if (Test-Path -LiteralPath $script:workDir) {
            Remove-Item -LiteralPath $script:workDir -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    It 'No_certificate_with_AllowUnsigned_writes_an_unsigned_record_and_exits_0' {
        $fixture = Get-FixtureFile -Name 'fixture.ps1' -Content "# fixture`n"
        $evidence = Join-Path (Split-Path -Parent $fixture) 'signing.json'
        $before = Get-FixtureHash -FilePath $fixture

        $output = & $script:scriptPath -Path $fixture -AllowUnsigned -EvidencePath $evidence 2>&1
        $LASTEXITCODE | Should -Be 0
        "$output" | Should -Match 'unsigned build: no signing certificate supplied'

        $record = Get-Content -LiteralPath $evidence -Raw | ConvertFrom-Json
        $record.status | Should -Be 'unsigned'
        $record.reason | Should -Be 'no certificate supplied'
        @($record.files) | Should -Be @($fixture)
        Get-FixtureHash -FilePath $fixture | Should -Be $before
    }

    It 'No_certificate_without_AllowUnsigned_exits_1_and_does_not_label_the_build_signed' {
        $fixture = Get-FixtureFile -Name 'fixture.ps1' -Content "# fixture`n"
        $evidence = Join-Path (Split-Path -Parent $fixture) 'signing.json'
        $before = Get-FixtureHash -FilePath $fixture

        & $script:scriptPath -Path $fixture -EvidencePath $evidence *> $null
        $LASTEXITCODE | Should -Be 1
        Test-Path -LiteralPath $evidence | Should -BeFalse
        Get-FixtureHash -FilePath $fixture | Should -Be $before
    }

    It 'A_bogus_certificate_path_exits_2_instead_of_skipping' {
        $fixture = Get-FixtureFile -Name 'fixture.ps1' -Content "# fixture`n"
        $evidence = Join-Path (Split-Path -Parent $fixture) 'signing.json'
        $before = Get-FixtureHash -FilePath $fixture

        & $script:scriptPath -Path $fixture -CertificatePath (Join-Path $script:workDir 'missing.pfx') `
            -AllowUnsigned -EvidencePath $evidence *> $null
        $LASTEXITCODE | Should -Be 2
        Test-Path -LiteralPath $evidence | Should -BeFalse
        Get-FixtureHash -FilePath $fixture | Should -Be $before
    }

    It 'A_self_signed_code_signing_certificate_signs_a_fixture_and_Get_AuthenticodeSignature_reads_it_back' {
        $fixture = Get-FixtureFile -Name 'fixture.ps1' -Content "# fixture`n"
        $evidence = Join-Path (Split-Path -Parent $fixture) 'signing.json'

        & $script:scriptPath -Path $fixture -CertificatePath $script:pfxPath `
            -CertificatePassword $script:pfxSecure -AllowUntrustedChain -EvidencePath $evidence *> $null
        $LASTEXITCODE | Should -Be 0

        $sig = Get-AuthenticodeSignature -FilePath $fixture
        $sig.SignerCertificate | Should -Not -BeNullOrEmpty
        $sig.SignerCertificate.Thumbprint | Should -Be $script:thumbprint
    }

    It 'Release_mode_without_a_timestamp_server_exits_1' {
        $fixture = Get-FixtureFile -Name 'fixture.ps1' -Content "# fixture`n"
        $evidence = Join-Path (Split-Path -Parent $fixture) 'signing.json'
        $before = Get-FixtureHash -FilePath $fixture

        & $script:scriptPath -Path $fixture -CertificatePath $script:pfxPath `
            -CertificatePassword $script:pfxSecure -EvidencePath $evidence *> $null
        $LASTEXITCODE | Should -Be 1
        Test-Path -LiteralPath $evidence | Should -BeFalse
        Get-FixtureHash -FilePath $fixture | Should -Be $before
    }

    It 'The_signing_record_contains_every_required_field_and_no_password' {
        $fixture = Get-FixtureFile -Name 'fixture.ps1' -Content "# fixture`n"
        $evidence = Join-Path (Split-Path -Parent $fixture) 'signing.json'
        $before = Get-FixtureHash -FilePath $fixture

        $env:GANTTCREATOR_SIGNING_PFX_PATH = $script:pfxPath
        $env:GANTTCREATOR_SIGNING_PFX_PASSWORD = $script:pfxPasswordText
        & $script:scriptPath -Path $fixture -AllowUntrustedChain -EvidencePath $evidence *> $null
        $LASTEXITCODE | Should -Be 0

        $raw = Get-Content -LiteralPath $evidence -Raw
        $raw | Should -Not -Match ([regex]::Escape($script:pfxPasswordText))
        $raw | Should -Not -Match ([regex]::Escape($script:pfxPath))

        $record = $raw | ConvertFrom-Json
        $record.status | Should -Be 'signed'
        $entry = @($record.files)[0]
        foreach ($field in @('path', 'sha256Before', 'sha256After', 'signerThumbprint', 'signerSubject',
                'timestampServer', 'verificationStatus', 'timeStamperThumbprint', 'tool', 'route', 'signedAtUtc')) {
            $entry.PSObject.Properties.Name | Should -Contain $field
        }
        $entry.path | Should -Be $fixture
        $entry.signerThumbprint | Should -Be $script:thumbprint
        $entry.tool | Should -Be 'Set-AuthenticodeSignature'
        $entry.route | Should -Be 'direct'
        $entry.sha256Before | Should -Be $before.ToLowerInvariant()
        $entry.sha256After | Should -Be (Get-FixtureHash -FilePath $fixture).ToLowerInvariant()
        $entry.sha256After | Should -Not -Be $entry.sha256Before
        # Asserted on the raw JSON: ConvertFrom-Json materialises the
        # timestamp as a DateTime, whose string form is culture-formatted.
        $raw | Should -Match '"signedAtUtc": "\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}'
    }

    It 'A_failure_on_the_second_file_leaves_the_first_byte_identical_and_writes_no_evidence' {
        $first = Get-FixtureFile -Name 'first.ps1' -Content "# first`n"
        $second = Get-FixtureFile -Name 'second.txt' -Content "not signable`n"
        $evidence = Join-Path (Split-Path -Parent $first) 'signing.json'
        $firstBefore = Get-FixtureHash -FilePath $first
        $secondBefore = Get-FixtureHash -FilePath $second

        & $script:scriptPath -Path $first, $second -CertificatePath $script:pfxPath `
            -CertificatePassword $script:pfxSecure -AllowUntrustedChain -EvidencePath $evidence *> $null
        $LASTEXITCODE | Should -Be 3
        Get-FixtureHash -FilePath $first | Should -Be $firstBefore
        Get-FixtureHash -FilePath $second | Should -Be $secondBefore
        Test-Path -LiteralPath $evidence | Should -BeFalse
    }

    It 'A_partial_copy_failure_on_the_second_file_leaves_no_orphan_staged_files_and_originals_unchanged' {
        $dir = Join-Path $script:workDir ([guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $dir -Force
        $first = Join-Path $dir 'first.ps1'
        $second = Join-Path $dir 'second.txt'
        [System.IO.File]::WriteAllText($first, "# first`n")
        [System.IO.File]::WriteAllText($second, "not signable`n")
        $evidence = Join-Path $dir 'signing.json'
        $firstBefore = Get-FixtureHash -FilePath $first
        $secondBefore = Get-FixtureHash -FilePath $second

        # Shadow Copy-Item in this It scope only: sign-release.ps1 is invoked
        # in-process with &, so its staged Copy-Item call resolves here. For
        # the second file the shadow leaves a partial staged file at the
        # destination and then throws, simulating a part-way failed copy;
        # register-before-copy must put that partial file on the cleanup
        # list so no orphan remains. Other copies delegate to the real
        # cmdlet. Removed in the finally below; no other test sees it.
        function Copy-Item {
            [Diagnostics.CodeAnalysis.SuppressMessage('PSAvoidOverwritingBuiltInCmdlets', '',
                Justification = 'Deliberate in-scope shadow for this one It only: sign-release.ps1 runs in-process with &, so this stand-in simulates a part-way failed staged copy host-free. Removed in the finally below; no other test sees it.')]
            [CmdletBinding()]
            param([string]$LiteralPath, [string]$Destination, [switch]$Force)
            if ($LiteralPath -eq $second) {
                [System.IO.File]::WriteAllText($Destination, "partial staged copy`n")
                throw 'fixture partial copy failure'
            }
            Microsoft.PowerShell.Management\Copy-Item -LiteralPath $LiteralPath -Destination $Destination -Force:$Force.IsPresent -ErrorAction Stop
        }
        try {
            $output = & $script:scriptPath -Path $first, $second -CertificatePath $script:pfxPath `
                -CertificatePassword $script:pfxSecure -AllowUntrustedChain -EvidencePath $evidence 2>&1
            $exitCode = $LASTEXITCODE
        } finally {
            Remove-Item -Path 'function:Copy-Item' -ErrorAction SilentlyContinue
        }

        $exitCode | Should -Be 3
        "$output" | Should -Match 'fixture partial copy failure'
        Get-FixtureHash -FilePath $first | Should -Be $firstBefore
        Get-FixtureHash -FilePath $second | Should -Be $secondBefore
        Test-Path -LiteralPath $evidence | Should -BeFalse
        @(Get-ChildItem -LiteralPath $dir -File -Force | Select-Object -ExpandProperty Name | Sort-Object) | Should -Be @('first.ps1', 'second.txt')
    }

    It 'A_signing_failure_leaves_the_original_bytes_unchanged' {
        $fixture = Get-FixtureFile -Name 'fixture.txt' -Content "not signable`n"
        $evidence = Join-Path (Split-Path -Parent $fixture) 'signing.json'
        $before = Get-FixtureHash -FilePath $fixture

        & $script:scriptPath -Path $fixture -CertificatePath $script:pfxPath `
            -CertificatePassword $script:pfxSecure -AllowUntrustedChain -EvidencePath $evidence *> $null
        $LASTEXITCODE | Should -Be 3
        Get-FixtureHash -FilePath $fixture | Should -Be $before
    }
}
