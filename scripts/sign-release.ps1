#requires -Version 7
<#
.SYNOPSIS
    Secret-free Authenticode signing hook for release artifacts (R10.3).

.DESCRIPTION
    Signs the packaged artifacts only when the environment supplies a
    certificate; local and CI runs work secret-free. No certificate is
    stored in the repository or the build config: the certificate comes
    from -CertificatePath / GANTTCREATOR_SIGNING_PFX_PATH and its password
    from -CertificatePassword / GANTTCREATOR_SIGNING_PFX_PASSWORD. The
    password and the PFX path are never written to disk or to the
    evidence file.

    The primary tool is the built-in PowerShell Authenticode cmdlet pair
    (Set-AuthenticodeSignature / Get-AuthenticodeSignature); signtool.exe
    is not used and never installed by this script. The .xll route is
    "direct" when the cmdlet accepts the extension (measured on the
    reference host, 2026-12-11); otherwise the XLL is copied to a
    same-directory temporary .dll, signed and verified there, the signed
    bytes are written back over the .xll, and the .xll path is
    re-verified ("dll-staging"). Authenticode is embedded in the PE
    image, so the file name is not part of the signed bytes.

    Release mode (no -AllowUntrustedChain) requires a timestamp server
    (-TimestampServer / GANTTCREATOR_TIMESTAMP_SERVER) and a Valid
    verification status with a timestamp certificate. The
    -AllowUntrustedChain controlled-test path records the verification
    status without requiring Valid; that is what makes a self-signed
    signature verifiable in the hook's own tests. A self-signed result
    is hook evidence only and never a public Trust Center pass.

    Evidence is written as JSON to -EvidencePath (default
    scripts/_artifacts/release-manifest/signing.json): one entry per
    file with path, sha256Before, sha256After, signerThumbprint,
    signerSubject, timestampServer, verificationStatus,
    timeStamperThumbprint, tool, route and signedAtUtc. Signing changes
    the artifact hash, so the final checksums.sha256 manifest (R10.2)
    is written after signing, never before.

    Exit codes: 0 signed and verified, or unsigned with -AllowUnsigned;
    1 no certificate supplied without -AllowUnsigned, or release mode
    without a timestamp server; 2 the supplied certificate could not be
    loaded (never falls back to unsigned); 3 signing or verification
    failed.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory)][string[]]$Path,
    [string]$TimestampServer = $env:GANTTCREATOR_TIMESTAMP_SERVER,
    [string]$CertificatePath = $env:GANTTCREATOR_SIGNING_PFX_PATH,
    [SecureString]$CertificatePassword,
    [switch]$AllowUnsigned,
    [switch]$AllowUntrustedChain,
    [string]$EvidencePath
)

$ErrorActionPreference = 'Stop'

if (-not $EvidencePath) {
    $EvidencePath = Join-Path $PSScriptRoot '_artifacts/release-manifest/signing.json'
}

function Refuse {
    param(
        [Parameter(Mandatory)][string]$Message,
        [Parameter(Mandatory)][int]$Code
    )
    Write-Error $Message -ErrorAction Continue
    exit $Code
}

function Write-Evidence {
    param([Parameter(Mandatory)][object]$Record)
    $outputFull = if ([System.IO.Path]::IsPathRooted($EvidencePath)) {
        $EvidencePath
    } else {
        Join-Path (Get-Location).Path $EvidencePath
    }
    $outputDir = Split-Path -Parent $outputFull
    if ($outputDir -and -not (Test-Path -LiteralPath $outputDir)) {
        $null = New-Item -ItemType Directory -Path $outputDir -Force
    }
    $json = ConvertTo-Json -InputObject $Record -Depth 5
    [System.IO.File]::WriteAllText($outputFull, $json + "`n", [System.Text.UTF8Encoding]::new($false))
}

function Get-Sha256Hex {
    param([Parameter(Mandatory)][string]$FilePath)
    (Get-FileHash -LiteralPath $FilePath -Algorithm SHA256 -ErrorAction Stop).Hash.ToLowerInvariant()
}

# The environment password is converted exactly once, here, and is never
# written to disk or to the evidence file. The conversion cmdlet is the
# work item's prescribed route; the suppression is single-site with this
# reason because the PSScriptAnalyzer gate otherwise flags the prescribed
# -AsPlainText conversion of an environment-supplied secret.
function ConvertFrom-EnvironmentPassword {
    [Diagnostics.CodeAnalysis.SuppressMessage('PSAvoidUsingConvertToSecureStringWithPlainText', '',
        Justification = 'R10.3 prescribes converting the environment-supplied PFX password with ConvertTo-SecureString -AsPlainText -Force; the plaintext exists only as the environment variable itself and is never persisted.')]
    param([Parameter(Mandatory)][string]$Text)
    ConvertTo-SecureString -String $Text -AsPlainText -Force
}

if (-not $CertificatePath) {
    if ($AllowUnsigned) {
        Write-Evidence ([ordered]@{
            status = 'unsigned'
            reason = 'no certificate supplied'
            files  = @($Path)
        })
        Write-Output 'unsigned build: no signing certificate supplied'
        exit 0
    }
    Refuse 'sign-release: no certificate supplied; refusing to label the build signed. Pass -CertificatePath or set GANTTCREATOR_SIGNING_PFX_PATH, or pass -AllowUnsigned for a development build.' 1
}

$pfxPassword = $null
if ($CertificatePassword) {
    $pfxPassword = $CertificatePassword
} elseif ($env:GANTTCREATOR_SIGNING_PFX_PASSWORD) {
    $pfxPassword = ConvertFrom-EnvironmentPassword -Text $env:GANTTCREATOR_SIGNING_PFX_PASSWORD
}

try {
    if (-not (Test-Path -LiteralPath $CertificatePath -PathType Leaf)) {
        throw 'certificate file not found'
    }
    if ($pfxPassword) {
        $cert = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($CertificatePath, $pfxPassword)
    } else {
        $cert = Get-PfxCertificate -FilePath $CertificatePath -ErrorAction Stop
    }
} catch {
    Refuse "sign-release: could not load the signing certificate: $($_.Exception.Message)" 2
}

if (-not $AllowUntrustedChain -and -not $TimestampServer) {
    Refuse 'sign-release: release mode requires a timestamp server; pass -TimestampServer or set GANTTCREATOR_TIMESTAMP_SERVER.' 1
}

# All-or-nothing (Finding 6): every file is copied to a same-directory staged
# copy (same extension, so the direct route and the .xll dll-staging route
# behave as before), signed and verified there, and only once every file has
# staged successfully are the staged copies moved into place and the evidence
# written once. A failure at any file deletes every staged copy and leaves
# each original byte-unchanged with no evidence claiming success.
$entries = @()
$stagedCopies = @()
foreach ($candidate in $Path) {
    $route = 'direct'
    $tempDll = $null
    $stagedPath = $null
    $sig = $null
    $shaBefore = $null
    try {
        $shaBefore = Get-Sha256Hex -FilePath $candidate
        $candidateDir = Split-Path -Parent $candidate
        if (-not $candidateDir) {
            $candidateDir = '.'
        }
        $extension = [System.IO.Path]::GetExtension($candidate)
        $stagedPath = Join-Path $candidateDir (([guid]::NewGuid().ToString('N')) + $extension)
        # Register before copying (N5): a part-way failed Copy-Item must not
        # orphan a partial staged file the cleanup loop below never sees.
        # The cleanup loop Test-Paths each entry, so a not-yet-created path
        # is harmless.
        $stagedCopies += [pscustomobject]@{ Original = $candidate; Staged = $stagedPath }
        Copy-Item -LiteralPath $candidate -Destination $stagedPath -ErrorAction Stop
        $signParams = @{
            FilePath      = $stagedPath
            Certificate   = $cert
            HashAlgorithm = 'SHA256'
        }
        if ($TimestampServer) {
            $signParams['TimestampServer'] = $TimestampServer
        }
        try {
            $null = Set-AuthenticodeSignature @signParams -ErrorAction Stop
        } catch {
            if ($extension -ine '.xll') {
                throw
            }
            $route = 'dll-staging'
            $tempDll = Join-Path $candidateDir (([guid]::NewGuid().ToString('N')) + '.dll')
            Copy-Item -LiteralPath $stagedPath -Destination $tempDll -ErrorAction Stop
            $signParams['FilePath'] = $tempDll
            $null = Set-AuthenticodeSignature @signParams -ErrorAction Stop
            Copy-Item -LiteralPath $tempDll -Destination $stagedPath -Force -ErrorAction Stop
        }
        $sig = Get-AuthenticodeSignature -FilePath $stagedPath -ErrorAction Stop
        if (-not $sig.SignerCertificate) {
            throw 'verification returned no signer certificate'
        }
        if (-not $AllowUntrustedChain) {
            if ([string]$sig.Status -ne 'Valid') {
                throw "verification status is $([string]$sig.Status), expected Valid"
            }
            if (-not $sig.TimeStamperCertificate) {
                throw 'verification returned no timestamp certificate'
            }
        }
    } catch {
        if ($tempDll -and (Test-Path -LiteralPath $tempDll)) {
            Remove-Item -LiteralPath $tempDll -Force -ErrorAction SilentlyContinue
        }
        foreach ($stagedCopy in $stagedCopies) {
            if (Test-Path -LiteralPath $stagedCopy.Staged) {
                Remove-Item -LiteralPath $stagedCopy.Staged -Force -ErrorAction SilentlyContinue
            }
        }
        Refuse "sign-release: signing or verification failed for ${candidate}: $($_.Exception.Message)" 3
    }
    if ($tempDll -and (Test-Path -LiteralPath $tempDll)) {
        Remove-Item -LiteralPath $tempDll -Force -ErrorAction SilentlyContinue
    }
    $entries += [ordered]@{
        path                    = $candidate
        sha256Before            = $shaBefore
        sha256After             = (Get-Sha256Hex -FilePath $stagedPath)
        signerThumbprint        = $sig.SignerCertificate.Thumbprint
        signerSubject           = $sig.SignerCertificate.Subject
        timestampServer         = $(if ($TimestampServer) { $TimestampServer } else { $null })
        verificationStatus      = [string]$sig.Status
        timeStamperThumbprint   = $(if ($sig.TimeStamperCertificate) { $sig.TimeStamperCertificate.Thumbprint } else { $null })
        tool                    = 'Set-AuthenticodeSignature'
        route                   = $route
        signedAtUtc             = [DateTime]::UtcNow.ToString('o')
    }
}

try {
    foreach ($stagedCopy in $stagedCopies) {
        Move-Item -LiteralPath $stagedCopy.Staged -Destination $stagedCopy.Original -Force -ErrorAction Stop
    }
} catch {
    foreach ($stagedCopy in $stagedCopies) {
        if (Test-Path -LiteralPath $stagedCopy.Staged) {
            Remove-Item -LiteralPath $stagedCopy.Staged -Force -ErrorAction SilentlyContinue
        }
    }
    Refuse "sign-release: could not move a signed staged copy into place: $($_.Exception.Message)" 3
}

Write-Evidence ([ordered]@{
    status = 'signed'
    files  = @($entries)
})

Write-Output "sign-release: signed $($entries.Count) file(s); evidence written to $EvidencePath"
exit 0
