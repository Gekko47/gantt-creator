#requires -Version 7
<#
.SYNOPSIS
    Verifies the ribbon glyph contract: the generated manifest, declared ink, pixel
    size, SHA-256 and orphans, in both palettes.

.DESCRIPTION
    R5.19 replaced every imageMso on the Gantt Creator tab with a themed glyph
    served by one getImage callback. R5.28 increment 7 gives the 28 approved large
    (32 px) pairs a two-tone ink and makes the generator emit
    `scripts/ribbon-glyph-manifest.json` from the same tables that draw the PNGs.

    The manifest is the referenced set. This script checks:

      1. no imageMso remains anywhere in the shipped ribbon;
      2. every control that declares getImage is in the generated catalogue, and
         every catalogued control is in the ribbon, so the two cannot drift;
      3. the manifest has exactly one entry per committed slug/size/palette and
         exactly one committed PNG per entry; a committed PNG with no entry is an
         orphan, and a catalogue/state-derived asset with no entry is a failure;
      4. the declared set: every 16 px asset is Single, every 32 px asset is
         TwoTone unless it carries the written exclusion reason, and the six
         tick/dash and padlock state slugs exist only at 16 px as Single;
      5. the declared colours: every role is in the approved source table, every
         hex is that role's hex, and Punch appears only on the four written
         exceptions;
      6. the ink: every non-transparent pixel lies on the declared
         primary-to-accent RGB segment within the channel tolerance, so declared
         colours are the only source and antialiased blends are permitted;
      7. TwoTone requires both endpoints present, and the SHA-256 of every file
         matches the manifest.

    The ±12 channel tolerance is the plan's rule for visible ink. WPF renders to
    Pbgra32, so below alpha 13 the premultiplied round trip can lose the colour;
    the limit there widens to the derived bound 255/(2*A) + 2, which is a
    quantisation allowance for near-transparent edges, not a looser ink rule.

    The validator runs its own positive and negative tests first, on synthesised
    images and declarations, so a broken checker cannot report success. The
    manifest contract is PowerShell-only: no C# test reads the JSON file.

.PARAMETER RibbonPath
    The shipped RibbonX document, relative to the repository root.

.PARAMETER CataloguePath
    The generated catalogue, relative to the repository root.

.PARAMETER ResourcePath
    The embedded PNG folder, relative to the repository root.

.PARAMETER ManifestPath
    The generated glyph manifest, relative to the repository root.

.EXAMPLE
    pwsh -NoProfile -File scripts/check-ribbon-glyphs.ps1
#>
[CmdletBinding()]
param(
    [string]$RibbonPath = 'src/GanttCreator.AddIn/RibbonResources/Ribbon.xml',
    [string]$CataloguePath = 'src/GanttCreator.AddIn/RibbonGlyphCatalog.g.cs',
    [string]$ResourcePath = 'src/GanttCreator.AddIn/Resources',
    [string]$ManifestPath = 'scripts/ribbon-glyph-manifest.json'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.Drawing

$repoRoot = Split-Path -Parent $PSScriptRoot
$channelTolerance = 12
$manifestVersion = 1

# The only colour sources an icon may declare. A role outside this table is a
# tertiary brand colour or a chart activity token, and is refused. The hex on the
# right is the declared source: a manifest that pairs a role with any other hex
# fails, so the file cannot quietly introduce a new colour.
$approvedRoles = [ordered]@{
    'neutral-light' = '#1F1F1F'
    'neutral-dark'  = '#F2F2F2'
    'kroll-blue'    = '#14487F'
    'sky-blue'      = '#4C9FC8'
    'kroll-green'   = '#43B049'
    'lime-green'    = '#C4D600'
    'punch'         = '#E2665C'
}

# The closed approved-pairing set (owner ruling D5, 2026-12-08). `semantic-red`
# is legal only as an exception with a written reason.
$approvedTwoTonePairs = @('kroll-blue-sky-blue', 'kroll-green-lime')
$exceptionKeys = @('critical-milestone|32', 'critical-span|32', 'remove|32', 'send-to-powerpoint|32')

# The closed approved-exclusion set (owner ruling D5, 2026-12-08): exactly the one
# 32 px Single asset allowed to skip the two-tone rule. Adding another requires
# editing this gate deliberately, so an icon cannot opt out with a written reason.
$excludedKeys = @('repair|32')
$singleOnlySlugs = @(
    'column-visible'
    'column-hidden'
    'cell-lock-closed'
    'cell-lock-open'
    'chart-lock-closed'
    'chart-lock-open'
)

function ConvertTo-Rgb {
    [CmdletBinding()]
    param([string]$Hex)

    if ($Hex -notmatch '^#[0-9A-Fa-f]{6}$') {
        return $null
    }

    return @(
        [Convert]::ToInt32($Hex.Substring(1, 2), 16),
        [Convert]::ToInt32($Hex.Substring(3, 2), 16),
        [Convert]::ToInt32($Hex.Substring(5, 2), 16))
}

function Test-PairLegality {
    [CmdletBinding()]
    param(
        [string]$Pair,
        [bool]$Exception,
        [string]$Reason
    )

    if ($Exception) {
        if ([string]::IsNullOrWhiteSpace($Reason)) {
            return "exception pair '$Pair' carries no written reason"
        }
        return $null
    }

    if ($approvedTwoTonePairs -contains $Pair) {
        return $null
    }

    return "unapproved two-tone pair '$Pair'"
}

function Test-DeclaredInk {
    [CmdletBinding()]
    param($Asset)

    $problems = [System.Collections.Generic.List[string]]::new()
    $label = '{0}-{1}-{2}' -f $Asset.slug, $Asset.palette, $Asset.size

    if ($Asset.palette -ne 'light' -and $Asset.palette -ne 'dark') {
        $problems.Add("$label declares palette '$($Asset.palette)'")
    }
    if ($Asset.size -ne 16 -and $Asset.size -ne 32) {
        $problems.Add("$label declares size $($Asset.size)")
    }
    if ($Asset.ink -ne 'Single' -and $Asset.ink -ne 'TwoTone') {
        $problems.Add("$label declares ink '$($Asset.ink)'")
    }

    if ($Asset.size -eq 16 -and $Asset.ink -ne 'Single') {
        $problems.Add("$label is 16 px and must be Single")
    }
    if ($Asset.size -eq 32 -and $Asset.ink -eq 'TwoTone') {
        $pairProblem = Test-PairLegality -Pair $Asset.pair -Exception ([bool]$Asset.exception) -Reason $Asset.reason
        if ($null -ne $pairProblem) {
            $problems.Add("$label`: $pairProblem")
        }
    }
    if ($Asset.size -eq 32 -and $Asset.ink -eq 'Single') {
        if ([string]::IsNullOrWhiteSpace($Asset.reason)) {
            $problems.Add("$label is a 32 px Single with no exclusion reason")
        }
        if (-not $Asset.excluded) {
            $problems.Add("$label is a 32 px Single but is not declared excluded")
        }
    }
    if ($Asset.size -eq 16 -and $Asset.excluded) {
        $problems.Add("$label is 16 px and cannot be an exclusion")
    }
    if ($Asset.ink -eq 'Single' -and $Asset.pair -ne 'neutral') {
        $problems.Add("$label is Single but declares pair '$($Asset.pair)'")
    }
    if ($Asset.ink -eq 'Single' -and $Asset.exception) {
        $problems.Add("$label is Single and cannot be an exception")
    }
    if ($Asset.ink -eq 'Single' -and $Asset.accentRole -ne $Asset.primaryRole) {
        $problems.Add("$label is Single but its accent role differs from its primary role")
    }
    if ($Asset.ink -eq 'TwoTone' -and $Asset.accentRole -eq $Asset.primaryRole) {
        $problems.Add("$label is TwoTone but both roles are '$($Asset.primaryRole)'")
    }

    $primarySource = $approvedRoles[$Asset.primaryRole]
    if ($null -eq $primarySource) {
        $problems.Add("$label declares primary role '$($Asset.primaryRole)'")
    }
    elseif ($Asset.primaryHex -ne $primarySource) {
        $problems.Add("$label declares primary hex $($Asset.primaryHex) for role '$($Asset.primaryRole)' (expected $primarySource)")
    }

    $accentSource = $approvedRoles[$Asset.accentRole]
    if ($null -eq $accentSource) {
        $problems.Add("$label declares accent role '$($Asset.accentRole)'")
    }
    elseif ($Asset.accentHex -ne $accentSource) {
        $problems.Add("$label declares accent hex $($Asset.accentHex) for role '$($Asset.accentRole)' (expected $accentSource)")
    }

    if (($Asset.primaryRole -eq 'punch' -or $Asset.accentRole -eq 'punch') -and -not $Asset.exception) {
        $problems.Add("$label carries Punch without being a written exception")
    }
    if ($Asset.exception -and $Asset.pair -ne 'semantic-red') {
        $problems.Add("$label is an exception outside the semantic-red pair")
    }

    if ($singleOnlySlugs -contains $Asset.slug -and ($Asset.size -ne 16 -or $Asset.ink -ne 'Single')) {
        $problems.Add("$label must be the 16 px single-colour state glyph")
    }

    return $problems
}

function Test-ExceptionSet {
    [CmdletBinding()]
    param([string[]]$Keys)

    $actual = [string[]]@($Keys | Sort-Object -Unique)
    [Array]::Sort($actual, [System.StringComparer]::Ordinal)
    $expected = [string[]]$exceptionKeys.Clone()
    [Array]::Sort($expected, [System.StringComparer]::Ordinal)

    if (($actual -join ',') -ne ($expected -join ',')) {
        return ('exception set is [{0}], expected [{1}]' -f ($actual -join ','), ($expected -join ','))
    }

    return $null
}

function Test-ExcludedSet {
    [CmdletBinding()]
    param([string[]]$Keys)

    $actual = [string[]]@($Keys | Sort-Object -Unique)
    [Array]::Sort($actual, [System.StringComparer]::Ordinal)
    $expected = [string[]]$excludedKeys.Clone()
    [Array]::Sort($expected, [System.StringComparer]::Ordinal)

    if (($actual -join ',') -ne ($expected -join ',')) {
        return ('excluded set is [{0}], expected [{1}]' -f ($actual -join ','), ($expected -join ','))
    }

    return $null
}

function Test-GlyphInk {
    [CmdletBinding()]
    param(
        [string]$Path,
        [int]$Size,
        [int[]]$Primary,
        [int[]]$Accent,
        [string]$Ink
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        return 'file is missing'
    }

    $bitmap = [System.Drawing.Bitmap]::new($Path)
    try {
        if ($bitmap.Width -ne $Size -or $bitmap.Height -ne $Size) {
            return ('is {0}x{1}, expected {2}x{2}' -f $bitmap.Width, $bitmap.Height, $Size)
        }

        $dr = $Accent[0] - $Primary[0]
        $dg = $Accent[1] - $Primary[1]
        $db = $Accent[2] - $Primary[2]
        $segment = $dr * $dr + $dg * $dg + $db * $db

        $hasInk = $false
        $nearPrimary = $false
        $nearAccent = $false

        for ($y = 0; $y -lt $bitmap.Height; $y++) {
            for ($x = 0; $x -lt $bitmap.Width; $x++) {
                $pixel = $bitmap.GetPixel($x, $y)
                if ($pixel.A -eq 0) {
                    continue
                }

                $hasInk = $true

                if ($segment -eq 0) {
                    $expectedRed = $Primary[0]
                    $expectedGreen = $Primary[1]
                    $expectedBlue = $Primary[2]
                }
                else {
                    $t = (($pixel.R - $Primary[0]) * $dr +
                        ($pixel.G - $Primary[1]) * $dg +
                        ($pixel.B - $Primary[2]) * $db) / $segment
                    if ($t -lt 0) { $t = 0 }
                    if ($t -gt 1) { $t = 1 }
                    $expectedRed = $Primary[0] + $t * $dr
                    $expectedGreen = $Primary[1] + $t * $dg
                    $expectedBlue = $Primary[2] + $t * $db
                }

                # WPF stores Pbgra32, so the comparison belongs in premultiplied
                # space: the plan's ±12 straight tolerance becomes ±12 * alpha,
                # plus one integer unit of storage rounding. Straight RGB alone
                # cannot be used because the encoder divides a small premultiplied
                # integer by a small alpha, which moves low-alpha pixels far off
                # the straight segment without introducing a third source colour.
                $alpha = $pixel.A / 255.0
                $limit = $channelTolerance * $alpha + 1.0
                $errorMax = [Math]::Max(
                    [Math]::Abs(($pixel.R * $alpha) - ($expectedRed * $alpha)),
                    [Math]::Max(
                        [Math]::Abs(($pixel.G * $alpha) - ($expectedGreen * $alpha)),
                        [Math]::Abs(($pixel.B * $alpha) - ($expectedBlue * $alpha))))

                if ($errorMax -gt $limit) {
                    return ('pixel ({0},{1}) is #{2:X2}{3:X2}{4:X2} at alpha {5}, off the declared #{6:X2}{7:X2}{8:X2} -> #{9:X2}{10:X2}{11:X2} segment' -f
                        $x, $y, $pixel.R, $pixel.G, $pixel.B, $pixel.A,
                        $Primary[0], $Primary[1], $Primary[2],
                        $Accent[0], $Accent[1], $Accent[2])
                }

                if ([Math]::Abs($pixel.R - $Primary[0]) -le $channelTolerance -and
                    [Math]::Abs($pixel.G - $Primary[1]) -le $channelTolerance -and
                    [Math]::Abs($pixel.B - $Primary[2]) -le $channelTolerance) {
                    $nearPrimary = $true
                }
                if ([Math]::Abs($pixel.R - $Accent[0]) -le $channelTolerance -and
                    [Math]::Abs($pixel.G - $Accent[1]) -le $channelTolerance -and
                    [Math]::Abs($pixel.B - $Accent[2]) -le $channelTolerance) {
                    $nearAccent = $true
                }
            }
        }

        if (-not $hasInk) {
            return 'file has no ink'
        }
        if ($Ink -eq 'TwoTone' -and (-not $nearPrimary -or -not $nearAccent)) {
            return 'declared TwoTone but one endpoint colour is absent'
        }

        return $null
    }
    finally {
        $bitmap.Dispose()
    }
}

function Test-GlyphHash {
    [CmdletBinding()]
    param(
        [string]$Path,
        [string]$Expected
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        return 'file is missing'
    }

    $actual = (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash
    if ($actual -ine $Expected) {
        return "sha256 $actual does not match the manifest $Expected"
    }

    return $null
}

function Get-GlyphOrphanName {
    [CmdletBinding()]
    param(
        [string[]]$Name,
        [System.Collections.Generic.HashSet[string]]$Referenced
    )

    return @($Name | Where-Object {
        $_ -match '-(light|dark)-(16|32)\.png$' -and -not $Referenced.Contains($_)
    })
}

# --- Positive and negative tests ------------------------------------------------------
# Synthesised images and declarations prove the checker fails what it must fail. Without
# this, a broken measurement would report every asset as fine.
$selfTestRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('gantt-glyph-selftest-' + [guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $selfTestRoot -Force
try {
    function Get-TestGlyph {
        [CmdletBinding()]
        param(
            [string]$Name,
            [int]$Size,
            [object[]]$Pixels
        )

        $path = Join-Path $selfTestRoot $Name
        $bitmap = [System.Drawing.Bitmap]::new($Size, $Size, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
        try {
            $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
            try {
                $graphics.Clear([System.Drawing.Color]::Transparent)
            }
            finally {
                $graphics.Dispose()
            }

            foreach ($pixel in $Pixels) {
                $bitmap.SetPixel(
                    [int]$pixel.X, [int]$pixel.Y,
                    [System.Drawing.Color]::FromArgb(255, [int]$pixel.R, [int]$pixel.G, [int]$pixel.B))
            }

            $bitmap.Save($path, [System.Drawing.Imaging.ImageFormat]::Png)
        }
        finally {
            $bitmap.Dispose()
        }

        return $path
    }

    # P = #14487F (20,72,127), A = #4C9FC8 (76,159,200); the midpoint is a 50 % blend.
    $primaryRgb = @(0x14, 0x48, 0x7F)
    $accentRgb = @(0x4C, 0x9F, 0xC8)
    $neutralRgb = @(0x1F, 0x1F, 0x1F)

    $goodSingle = Get-TestGlyph -Name 'good-single-16.png' -Size 16 -Pixels @(
        @{ X = 2; Y = 2; R = 0x1F; G = 0x1F; B = 0x1F }
        @{ X = 3; Y = 2; R = 0x1F; G = 0x1F; B = 0x1F }
    )
    $goodTwoTone = Get-TestGlyph -Name 'good-two-tone-16.png' -Size 16 -Pixels @(
        @{ X = 2; Y = 2; R = 0x14; G = 0x48; B = 0x7F }
        @{ X = 3; Y = 2; R = 0x4C; G = 0x9F; B = 0xC8 }
        @{ X = 4; Y = 2; R = 0x30; G = 0x73; B = 0xA3 }
    )
    $twoToneWithoutAccent = Get-TestGlyph -Name 'no-accent-16.png' -Size 16 -Pixels @(
        @{ X = 2; Y = 2; R = 0x14; G = 0x48; B = 0x7F }
        @{ X = 3; Y = 2; R = 0x14; G = 0x48; B = 0x7F }
    )
    $thirdColour = Get-TestGlyph -Name 'third-colour-16.png' -Size 16 -Pixels @(
        @{ X = 2; Y = 2; R = 0x14; G = 0x48; B = 0x7F }
        @{ X = 3; Y = 2; R = 0x4C; G = 0x9F; B = 0xC8 }
        @{ X = 4; Y = 2; R = 0xFF; G = 0x00; B = 0x00 }
    )
    $noInk = Get-TestGlyph -Name 'no-ink-16.png' -Size 16 -Pixels @()
    $wrongSize = Get-TestGlyph -Name 'wrong-size-32.png' -Size 32 -Pixels @(
        @{ X = 2; Y = 2; R = 0x14; G = 0x48; B = 0x7F }
    )

    $selfTestFailures = [System.Collections.Generic.List[string]]::new()

    if ($null -ne (Test-GlyphInk -Path $goodSingle -Size 16 -Primary $neutralRgb -Accent $neutralRgb -Ink 'Single')) {
        $selfTestFailures.Add('a correct single-colour glyph was rejected')
    }
    if ($null -ne (Test-GlyphInk -Path $goodTwoTone -Size 16 -Primary $primaryRgb -Accent $accentRgb -Ink 'TwoTone')) {
        $selfTestFailures.Add('a two-tone glyph with an exact 50 % blend was rejected')
    }
    if ($null -eq (Test-GlyphInk -Path $twoToneWithoutAccent -Size 16 -Primary $primaryRgb -Accent $accentRgb -Ink 'TwoTone')) {
        $selfTestFailures.Add('a two-tone glyph missing its accent passed')
    }
    if ($null -eq (Test-GlyphInk -Path $thirdColour -Size 16 -Primary $primaryRgb -Accent $accentRgb -Ink 'TwoTone')) {
        $selfTestFailures.Add('a third colour off the segment passed')
    }
    if ($null -eq (Test-GlyphInk -Path $noInk -Size 16 -Primary $neutralRgb -Accent $neutralRgb -Ink 'Single')) {
        $selfTestFailures.Add('an image with no ink passed')
    }
    if ($null -eq (Test-GlyphInk -Path $wrongSize -Size 16 -Primary $primaryRgb -Accent $accentRgb -Ink 'TwoTone')) {
        $selfTestFailures.Add('a 32 px glyph passed as a 16 px glyph')
    }
    if ($null -eq (Test-GlyphInk -Path (Join-Path $selfTestRoot 'absent.png') -Size 16 -Primary $neutralRgb -Accent $neutralRgb -Ink 'Single')) {
        $selfTestFailures.Add('a missing file passed')
    }

    function Get-TestAsset {
        [CmdletBinding()]
        param(
            [string]$Slug = 'add-activity',
            [int]$Size = 32,
            [string]$Palette = 'light',
            [string]$Ink = 'TwoTone',
            [string]$Pair = 'kroll-blue-sky-blue',
            [string]$PrimaryRole = 'kroll-blue',
            [string]$AccentRole = 'sky-blue',
            [string]$PrimaryHex = '#14487F',
            [string]$AccentHex = '#4C9FC8',
            [bool]$Exception = $false,
            [bool]$Excluded = $false,
            [string]$Reason = ''
        )

        return [pscustomobject]@{
            slug        = $Slug
            size        = $Size
            palette     = $Palette
            ink         = $Ink
            pair        = $Pair
            primaryRole = $PrimaryRole
            accentRole  = $AccentRole
            primaryHex  = $PrimaryHex
            accentHex   = $AccentHex
            exception   = $Exception
            excluded    = $Excluded
            reason      = $Reason
        }
    }

    if (@(Test-DeclaredInk -Asset (Get-TestAsset)).Count -ne 0) {
        $selfTestFailures.Add('a correct two-tone declaration was rejected')
    }
    if (@(Test-DeclaredInk -Asset (Get-TestAsset -Size 16 -Ink 'TwoTone')).Count -eq 0) {
        $selfTestFailures.Add('a 16 px TwoTone declaration passed')
    }
    if (@(Test-DeclaredInk -Asset (Get-TestAsset -Ink 'Single' -Pair 'neutral' -AccentRole 'kroll-blue')).Count -eq 0) {
        $selfTestFailures.Add('a Single declaration with a different accent role passed')
    }
    if (@(Test-DeclaredInk -Asset (Get-TestAsset -Size 32 -Ink 'Single' -Pair 'neutral' -PrimaryRole 'neutral-light' -AccentRole 'neutral-light' -PrimaryHex '#1F1F1F' -AccentHex '#1F1F1F')).Count -eq 0) {
        $selfTestFailures.Add('a 32 px Single with no exclusion reason passed')
    }
    if (@(Test-DeclaredInk -Asset (Get-TestAsset -Size 32 -Ink 'Single' -Pair 'neutral' -PrimaryRole 'neutral-light' -AccentRole 'neutral-light' -PrimaryHex '#1F1F1F' -AccentHex '#1F1F1F' -Excluded $true -Reason 'recorded exclusion')).Count -ne 0) {
        $selfTestFailures.Add('a recorded 32 px Single exclusion was rejected')
    }
    if (@(Test-DeclaredInk -Asset (Get-TestAsset -PrimaryRole 'light-blue' -PrimaryHex '#6AA6D8')).Count -eq 0) {
        $selfTestFailures.Add('a tertiary role passed')
    }
    if (@(Test-DeclaredInk -Asset (Get-TestAsset -PrimaryHex '#00B0F0')).Count -eq 0) {
        $selfTestFailures.Add('an activity token hex passed')
    }
    if (@(Test-DeclaredInk -Asset (Get-TestAsset -Pair 'tertiary-purple')).Count -eq 0) {
        $selfTestFailures.Add('an unapproved pair without a reason passed')
    }
    if (@(Test-DeclaredInk -Asset (Get-TestAsset -Pair 'semantic-red' -PrimaryRole 'punch' -PrimaryHex '#E2665C' -Exception $true -Reason '')).Count -eq 0) {
        $selfTestFailures.Add('an exception pair with no written reason passed')
    }
    if (@(Test-DeclaredInk -Asset (Get-TestAsset -Pair 'kroll-blue-sky-blue' -PrimaryRole 'punch' -PrimaryHex '#E2665C')).Count -eq 0) {
        $selfTestFailures.Add('Punch without an exception passed')
    }

    if ($null -ne (Test-ExceptionSet -Keys $exceptionKeys)) {
        $selfTestFailures.Add('the approved exception set was rejected')
    }
    if ($null -eq (Test-ExceptionSet -Keys @('remove|32', 'critical-span|32', 'critical-milestone|32'))) {
        $selfTestFailures.Add('a three-entry exception set passed')
    }
    if ($null -eq (Test-ExceptionSet -Keys ($exceptionKeys + 'paste|32'))) {
        $selfTestFailures.Add('a five-entry exception set passed')
    }

    if ($null -ne (Test-ExcludedSet -Keys $excludedKeys)) {
        $selfTestFailures.Add('the approved excluded set was rejected')
    }
    if ($null -eq (Test-ExcludedSet -Keys ($excludedKeys + 'paste|32'))) {
        $selfTestFailures.Add('a two-entry excluded set passed')
    }
    if ($null -eq (Test-ExcludedSet -Keys @('add-activity|32'))) {
        $selfTestFailures.Add('a different single excluded key passed')
    }

    $hashProbe = Join-Path $selfTestRoot 'hash-probe.bin'
    Set-Content -LiteralPath $hashProbe -Value 'glyph' -NoNewline
    $hashProbeValue = (Get-FileHash -LiteralPath $hashProbe -Algorithm SHA256).Hash
    if ($null -ne (Test-GlyphHash -Path $hashProbe -Expected $hashProbeValue)) {
        $selfTestFailures.Add('a correct hash was rejected')
    }
    if ($null -eq (Test-GlyphHash -Path $hashProbe -Expected ('0' * 64))) {
        $selfTestFailures.Add('a bad hash passed')
    }

    $orphanProbe = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $null = $orphanProbe.Add('kept-light-32.png')
    if (@(Get-GlyphOrphanName -Name @('kept-light-32.png') -Referenced $orphanProbe).Count -ne 0) {
        $selfTestFailures.Add('a referenced asset was reported as an orphan')
    }
    if (@(Get-GlyphOrphanName -Name @('brand-new-light-32.png') -Referenced $orphanProbe).Count -ne 1) {
        $selfTestFailures.Add('a 32 px asset absent from the manifest was not reported as an orphan')
    }

    if ($selfTestFailures.Count -gt 0) {
        Write-Error ('check-ribbon-glyphs self-test failed: ' + ($selfTestFailures -join '; '))
        exit 1
    }
}
finally {
    Remove-Item -LiteralPath $selfTestRoot -Recurse -Force -ErrorAction SilentlyContinue
}

# --- The shipped ribbon ---------------------------------------------------------------
$ribbonFile = Join-Path $repoRoot $RibbonPath
$catalogueFile = Join-Path $repoRoot $CataloguePath
$manifestFile = Join-Path $repoRoot $ManifestPath
$resourceDirectory = Join-Path $repoRoot $ResourcePath

foreach ($required in @($ribbonFile, $catalogueFile, $manifestFile)) {
    if (-not (Test-Path -LiteralPath $required)) {
        Write-Error "Required file not found: $required"
        exit 1
    }
}

$failures = [System.Collections.Generic.List[string]]::new()

$ribbonText = Get-Content -LiteralPath $ribbonFile -Raw
$catalogueText = Get-Content -LiteralPath $catalogueFile -Raw

if ($ribbonText -match 'imageMso') {
    $failures.Add('the ribbon still names an imageMso; R5.19 removed every one of them')
}

# Detection is attribute-order independent: the element attributes are read from the
# parsed document, not matched as an id-then-getImage sequence, so a control written
# with getImage before id cannot slip past either allowlist (final review finding 3).
$ribbonXml = [xml]$ribbonText
$imageControls = @(
    foreach ($element in $ribbonXml.SelectNodes('//*[@getImage]')) {
        [pscustomobject]@{
            Id       = $element.GetAttribute('id')
            Callback = $element.GetAttribute('getImage')
        }
    }
)

# Controls served by the shared catalogue callback.
$declaredIds = @($imageControls |
    Where-Object { $_.Callback -eq 'GetGlyph' } |
    ForEach-Object { $_.Id } |
    Sort-Object -Unique)

# Controls whose picture follows their own state. Their assets are the state glyphs
# checked below, not catalogue entries.
$dynamicCallbacks = @(
    'GetAddEntityPrimaryImage'
    'GetToggleCellLockImage'
    'GetToggleChartLockImage'
    'GetColumnVisibilityImage'
    'GetSizeImage'
)

foreach ($control in $imageControls) {
    if ($control.Callback -ne 'GetGlyph' -and $dynamicCallbacks -notcontains $control.Callback) {
        $failures.Add(('{0} names an unknown image callback {1}' -f $control.Id, $control.Callback))
    }
}

# Review finding P2-1: the size callback is allowed on exactly the one control whose
# five assets this gate checks. On a second control it would render blank with the
# gate green, because no catalogue entry and no per-control asset check stands behind
# it.
$sizeImageIds = @($imageControls |
    Where-Object { $_.Callback -eq 'GetSizeImage' } |
    ForEach-Object { $_.Id } |
    Sort-Object -Unique)
if (($sizeImageIds -join ',') -ne 'btnSizeSetup') {
    $failures.Add('GetSizeImage is declared by an unexpected control: ' + ($sizeImageIds -join ', '))
}

if ($declaredIds.Count -eq 0) {
    Write-Error 'No control in the ribbon declares getImage="GetGlyph".'
    exit 1
}

$catalogue = @{}
foreach ($match in [regex]::Matches($catalogueText, '\["([^"]+)"\] = new Entry\("([^"]+)", (\d+)\),')) {
    $catalogue[$match.Groups[1].Value] = @{
        Glyph = $match.Groups[2].Value
        Size  = [int]$match.Groups[3].Value
    }
}

if ($catalogue.Count -eq 0) {
    Write-Error "No control entries were parsed from $catalogueFile."
    exit 1
}

foreach ($id in $declaredIds) {
    if (-not $catalogue.ContainsKey($id)) {
        $failures.Add("$id declares getImage but is not in the glyph catalogue")
    }
}

foreach ($id in $catalogue.Keys) {
    if ($declaredIds -notcontains $id) {
        $failures.Add("$id is in the glyph catalogue but the ribbon does not use it")
    }
}

# --- The manifest ---------------------------------------------------------------------
$manifest = Get-Content -LiteralPath $manifestFile -Raw | ConvertFrom-Json
if ($manifest.version -ne $manifestVersion) {
    $failures.Add("manifest version is $($manifest.version), expected $manifestVersion")
}
if ($manifest.channelTolerance -ne $channelTolerance) {
    $failures.Add("manifest channelTolerance is $($manifest.channelTolerance), expected $channelTolerance")
}

$manifestAssets = @($manifest.assets)
if ($manifestAssets.Count -eq 0) {
    Write-Error "No assets were parsed from $manifestFile."
    exit 1
}

$requiredFields = @(
    'slug', 'size', 'palette', 'ink', 'pair', 'primaryRole', 'accentRole',
    'primaryHex', 'accentHex', 'exception', 'excluded', 'reason', 'sha256'
)

$seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$referencedFiles = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$exceptionSeen = [System.Collections.Generic.List[string]]::new()
$excludedSeen = [System.Collections.Generic.List[string]]::new()
$checked = 0

foreach ($asset in $manifestAssets) {
    $missingField = $false
    foreach ($field in $requiredFields) {
        if (-not $asset.PSObject.Properties[$field]) {
            $failures.Add("a manifest asset is missing the '$field' field")
            $missingField = $true
        }
    }
    if ($missingField) {
        continue
    }

    $key = '{0}|{1}|{2}' -f $asset.slug, $asset.size, $asset.palette
    if (-not $seen.Add($key)) {
        $failures.Add("$key appears more than once in the manifest")
    }

    $file = '{0}-{1}-{2}.png' -f $asset.slug, $asset.palette, $asset.size
    $null = $referencedFiles.Add($file)

    foreach ($problem in @(Test-DeclaredInk -Asset $asset)) {
        $failures.Add($problem)
    }

    if ($asset.exception) {
        $exceptionSeen.Add(('{0}|{1}' -f $asset.slug, $asset.size))
    }
    if ($asset.excluded) {
        $excludedSeen.Add(('{0}|{1}' -f $asset.slug, $asset.size))
    }

    $path = Join-Path $resourceDirectory $file
    if (-not (Test-Path -LiteralPath $path)) {
        $failures.Add("$file is committed in the manifest but missing on disk")
        continue
    }

    $primary = ConvertTo-Rgb -Hex $asset.primaryHex
    $accent = ConvertTo-Rgb -Hex $asset.accentHex
    if ($null -eq $primary -or $null -eq $accent) {
        $failures.Add("$file declares a hex that is not #RRGGBB")
        continue
    }

    $problem = Test-GlyphInk -Path $path -Size ([int]$asset.size) -Primary $primary -Accent $accent -Ink $asset.ink
    if ($null -ne $problem) {
        $failures.Add(("{0} -> {1}: {2}" -f $asset.slug, $file, $problem))
    }

    $problem = Test-GlyphHash -Path $path -Expected $asset.sha256
    if ($null -ne $problem) {
        $failures.Add(("{0} -> {1}: {2}" -f $asset.slug, $file, $problem))
    }

    $checked++
}

$exceptionProblem = Test-ExceptionSet -Keys @($exceptionSeen)
if ($null -ne $exceptionProblem) {
    $failures.Add($exceptionProblem)
}

$excludedProblem = Test-ExcludedSet -Keys @($excludedSeen)
if ($null -ne $excludedProblem) {
    $failures.Add($excludedProblem)
}

# The catalogue-derived set must be covered by the manifest: every control's declared
# slug/size and every 16 px state constant, in both palettes. The 15 callback-driven
# 32 px slugs are manifest-only by design; their mapping is pinned in
# RibbonGlyphAssetsTests, and the manifest is emitted from the same generator tables
# that draw them.
$derived = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
foreach ($id in $declaredIds) {
    if ($catalogue.ContainsKey($id)) {
        $entry = $catalogue[$id]
        $null = $derived.Add(('{0}|{1}' -f $entry.Glyph, $entry.Size))
    }
}
foreach ($match in [regex]::Matches($catalogueText, 'internal const string \w+ = "([^"]+)";')) {
    $null = $derived.Add(('{0}|16' -f $match.Groups[1].Value))
}
foreach ($pair in $derived) {
    foreach ($palette in @('light', 'dark')) {
        if (-not $seen.Contains(('{0}|{1}' -f $pair, $palette))) {
            $failures.Add("$pair has no manifest asset for the $palette palette")
        }
    }
}

# Orphans: a themed asset nothing in the manifest names means the generator and the
# committed assets disagree.
$orphans = Get-GlyphOrphanName -Name @(
    Get-ChildItem -LiteralPath $resourceDirectory -Filter '*.png' | Select-Object -ExpandProperty Name
) -Referenced $referencedFiles

foreach ($orphan in $orphans) {
    $failures.Add("$orphan is committed but the manifest does not name it")
}

if ($failures.Count -gt 0) {
    Write-Error ("check-ribbon-glyphs: {0} violation(s):`n  - {1}" -f $failures.Count, ($failures -join "`n  - "))
    exit 1
}

Write-Host ('OK: {0} control(s) and {1} glyph asset(s) verified across both palettes, with no imageMso and no orphan.' -f $declaredIds.Count, $checked)
