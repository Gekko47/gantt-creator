#requires -Version 7
<#
.SYNOPSIS
    Shared release-version projection for the R10.2 packaging scripts.

.DESCRIPTION
    Dot-sourced by build-release.ps1, publish-addin.ps1 and
    compare-release-builds.ps1 so the three version properties cannot
    drift between the build, the publish and the harness's version.json.

    Get-ReleaseVersionProperties refuses (throws) any version that is not
    SemVer-shaped `major.minor.patch` with an optional `-prerelease`
    suffix; the caller owns the stream and the exit code. FileVersion is
    the numeric `major.minor.patch.0` projection; InformationalVersion
    keeps the full value including any pre-release suffix (R10.2 D4).
#>

function Get-ReleaseVersionProperties {
    param(
        [Parameter(Mandatory)][string]$Version
    )

    if ($Version -notmatch '^(\d+)\.(\d+)\.(\d+)(-[0-9A-Za-z.-]+)?$') {
        throw "invalid release version '$Version': expected major.minor.patch with an optional -prerelease suffix."
    }

    $fileVersion = "$($Matches[1]).$($Matches[2]).$($Matches[3]).0"
    [pscustomobject]@{
        Version              = $Version
        FileVersion          = $fileVersion
        InformationalVersion = $Version
        Properties           = @(
            "-p:Version=$Version",
            "-p:FileVersion=$fileVersion",
            "-p:InformationalVersion=$Version",
            "-p:ExcelAddInUseVersionAsOutputVersion=true"
        )
    }
}

function Resolve-PublishDir {
    <#
    .SYNOPSIS
        Returns an output path with exactly one trailing directory separator.

    .DESCRIPTION
        The SDK's PublishDir and Excel-DNA's ExcelDnaPublishPath both
        require the trailing separator. A missing separator is added
        exactly once; an existing one (either kind) is left alone, so
        the mapping is idempotent and cannot double-separate.
    #>
    param(
        [Parameter(Mandatory)][string]$OutputPath
    )

    if ($OutputPath.EndsWith('\') -or $OutputPath.EndsWith('/')) {
        return $OutputPath
    }
    return $OutputPath + [System.IO.Path]::DirectorySeparatorChar
}
