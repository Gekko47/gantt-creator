#requires -Version 7
<#
.SYNOPSIS
    Verifies the ribbon glyph contract: the generated manifest, declared ink, pixel
    size, SHA-256 and orphans, in every palette.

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
      4. the declared set: every asset declares one of the six roles; the three
         two-tone roles carry exactly one accent, the 14 system slugs stay Single
         neutral at 16 px, and `refresh-chart`/`remove` are the only solids;
      5. the declared colours: every role is in the approved source table, every
         hex is that role's hex, the accent is a member of the closed accent set
         for its palette, the primary mass is the palette's neutral, and every
         declared ink clears the 3.0 floor against that asset's own surface band;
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
$manifestVersion = 4
$contrastFloor = 3.0

# The declared surface band per palette (Revision 6.1). R1 measures every declared ink
# against both endpoints of the asset's own band and takes the minimum. These endpoints
# are an Office-version assumption the live gate records per theme; they are not a
# sampled measurement and no Office documentation is cited for them.
$surfaceBands = [ordered]@{
    light    = @('#FFFFFF', '#F3F2F1')
    dark     = @('#333333', '#000000')
    darkgray = @('#333333', '#2B2B2B')
}
$paletteNames = @($surfaceBands.Keys)

# The only colour sources an icon may declare. A role outside this table is a
# tertiary brand colour or a chart activity token, and is refused. The hex on the
# right is the declared source: a manifest that pairs a role with any other hex
# fails, so the file cannot quietly introduce a new colour.
$approvedRoles = [ordered]@{
    'neutral-light'     = '#1F1F1F'
    'neutral-mid'       = '#D0D0D0'
    'neutral-dark'      = '#F2F2F2'
    'kroll-blue'        = '#14487F'
    'sky-blue'          = '#4C9FC8'
    'forest-green'      = '#215732'
    'forest-green-lift' = '#46B56A'
    'punch'             = '#D95C52'
}

# The six roles, the three that carry an accent and the two solids (Revision 5.3/6.6).
# A slug outside the system and solid allowlists must be one of the three two-tone roles.
$allRoles = @(
    'general'
    'affirmative'
    'critical'
    'system'
    'solid-affirmative'
    'solid-destructive'
)
$twoToneRoles = @('general', 'affirmative', 'critical')
$solidRoles = @('solid-affirmative', 'solid-destructive')

# The neutral mass each palette requires for a non-solid role, and the closed accent
# set with the palette membership of each member.
$neutralRamp = @{
    light    = 'neutral-light'
    dark     = 'neutral-dark'
    darkgray = 'neutral-mid'
}
$neutralRoles = @($neutralRamp.Values | Sort-Object -Unique)
$accentRoles = @('kroll-blue', 'sky-blue', 'forest-green', 'forest-green-lift', 'punch')
$accentMemberPalettes = @{
    'kroll-blue'        = @('light')
    'sky-blue'          = @('dark', 'darkgray')
    'forest-green'      = @('light')
    'forest-green-lift' = @('dark', 'darkgray')
    'punch'             = @('light', 'dark', 'darkgray')
}

# The closed system and solid allowlists, exact-set tested both ways (Revision 5.5/5.4.2).
$systemSlugs = @(
    'column-visible'
    'column-hidden'
    'cell-lock-closed'
    'cell-lock-open'
    'chart-lock-closed'
    'chart-lock-open'
    'warnings'
    'promote'
    'demote'
    'move-up'
    'move-down'
    'expand-all'
    'collapse-all'
    'calendar'
)
$solidSlugs = @('refresh-chart', 'remove')
$systemCategories = @('state', 'affordance')

# The geometry token each system reason must name (Revision 6.5). A system slug absent
# from this map fails, so a fifteenth system asset cannot arrive without a reason rule.
$systemReasonTokens = [ordered]@{
    'column-visible'    = 'tick'
    'column-hidden'     = 'dash'
    'cell-lock-closed'  = 'shackle'
    'cell-lock-open'    = 'shackle'
    'chart-lock-closed' = 'keyhole'
    'chart-lock-open'   = 'keyhole'
    'warnings'          = 'triangle'
    'promote'           = 'chevron'
    'demote'            = 'chevron'
    'move-up'           = 'shaft'
    'move-down'         = 'shaft'
    'expand-all'        = 'chevron'
    'collapse-all'      = 'chevron'
    'calendar'          = 'frame'
}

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

function Get-RelativeLuminance {
    [CmdletBinding()]
    param([string]$Hex)

    $rgb = ConvertTo-Rgb -Hex $Hex
    if ($null -eq $rgb) {
        return $null
    }

    $linear = foreach ($value in $rgb) {
        $channel = $value / 255.0
        if ($channel -le 0.03928) { $channel / 12.92 }
        else { [Math]::Pow(($channel + 0.055) / 1.055, 2.4) }
    }

    return 0.2126 * $linear[0] + 0.7152 * $linear[1] + 0.0722 * $linear[2]
}

function ConvertTo-LStar {
    [CmdletBinding()]
    param([string]$Hex)

    $luminance = Get-RelativeLuminance -Hex $Hex
    if ($null -eq $luminance) {
        return $null
    }

    if ($luminance -gt 0.008856) {
        return 116 * [Math]::Pow($luminance, 1.0 / 3.0) - 16
    }

    return 903.3 * $luminance
}

function Get-ContrastRatio {
    [CmdletBinding()]
    param(
        [string]$Foreground,
        [string]$Background
    )

    $foregroundLuminance = Get-RelativeLuminance -Hex $Foreground
    $backgroundLuminance = Get-RelativeLuminance -Hex $Background
    if ($null -eq $foregroundLuminance -or $null -eq $backgroundLuminance) {
        return $null
    }

    return ([Math]::Max($foregroundLuminance, $backgroundLuminance) + 0.05) /
        ([Math]::Min($foregroundLuminance, $backgroundLuminance) + 0.05)
}

function Get-AccentRoleList {
    [CmdletBinding()]
    param($Asset)

    # The leading comma keeps a one-element result an array, so a caller's .Count
    # stays valid under Set-StrictMode -Version Latest.
    return ,@($Asset.accentRoles | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
}

function Get-AccentHexList {
    [CmdletBinding()]
    param($Asset)

    return ,@($Asset.accentHexes | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
}

function Test-DeclaredRole {
    [CmdletBinding()]
    param($Asset)

    $label = '{0}-{1}-{2}' -f $Asset.slug, $Asset.palette, $Asset.size
    $role = [string]$Asset.role
    if ([string]::IsNullOrWhiteSpace($role)) {
        return "$label declares no role"
    }
    if ($allRoles -notcontains $role) {
        return "$label declares role '$role'"
    }

    $accentCount = (Get-AccentRoleList -Asset $Asset).Count
    if ($twoToneRoles -contains $role -and $accentCount -ne 1) {
        return "$label`: $role asset carries no accent"
    }
    if (($solidRoles -contains $role -or $role -eq 'system') -and $accentCount -ne 0) {
        return "$label`: $role asset must carry no accent (has $accentCount)"
    }

    $expectedInk = if ($accentCount -eq 1) { 'TwoTone' } else { 'Single' }
    if ($Asset.ink -ne $expectedInk) {
        return "$label declares ink '$($Asset.ink)' with $accentCount accent role(s)"
    }

    if ($role -eq 'system') {
        if ($systemCategories -notcontains $Asset.systemCategory) {
            return "$label`: system category '$($Asset.systemCategory)' is not in {state, affordance}"
        }
    }
    elseif (-not [string]::IsNullOrEmpty([string]$Asset.systemCategory)) {
        return "$label declares system category '$($Asset.systemCategory)' outside the system set"
    }

    if ($systemSlugs -contains $Asset.slug -and $role -ne 'system') {
        return "$label`: system slug declares role '$role'"
    }
    if ($solidSlugs -contains $Asset.slug -and $solidRoles -notcontains $role) {
        return "$label`: solid slug declares role '$role'"
    }
    $isSystemSlug = $systemSlugs -contains $Asset.slug
    $isSolidSlug = $solidSlugs -contains $Asset.slug
    if (-not $isSystemSlug -and -not $isSolidSlug -and $twoToneRoles -notcontains $role) {
        return "$label`: slug is neither system nor solid but declares role '$role'"
    }

    return $null
}

function Test-AccentRole {
    [CmdletBinding()]
    param($Asset)

    $label = '{0}-{1}-{2}' -f $Asset.slug, $Asset.palette, $Asset.size
    $family = @{
        'general'     = @('kroll-blue', 'sky-blue')
        'affirmative' = @('forest-green', 'forest-green-lift')
        'critical'    = @('punch')
    }
    foreach ($role in (Get-AccentRoleList -Asset $Asset)) {
        if ($accentRoles -notcontains $role) {
            return "$label`: accent '$role' is not in the closed accent set {$($accentRoles -join ', ')}"
        }
        $membership = $accentMemberPalettes[$role]
        if ($membership -notcontains $Asset.palette) {
            return "$label`: accent '$role' is not a $($Asset.palette) member"
        }
        if ($family.ContainsKey([string]$Asset.role) -and $family[[string]$Asset.role] -notcontains $role) {
            return "$label`: accent '$role' is not the $($Asset.role) accent"
        }
    }

    return $null
}

function Test-NeutralRamp {
    [CmdletBinding()]
    param($Asset)

    $label = '{0}-{1}-{2}' -f $Asset.slug, $Asset.palette, $Asset.size
    if ($solidRoles -contains $Asset.role) {
        $expected = if ($Asset.role -eq 'solid-affirmative') {
            if ($Asset.palette -eq 'light') { 'forest-green' } else { 'forest-green-lift' }
        }
        else { 'punch' }
        if ($Asset.primaryRole -ne $expected) {
            return "$label`: $($Asset.role) primary '$($Asset.primaryRole)' is not '$expected'"
        }
        return $null
    }

    $expectedNeutral = $neutralRamp[$Asset.palette]
    if ($Asset.primaryRole -ne $expectedNeutral) {
        return "$label`: primary '$($Asset.primaryRole)' is not in the neutral ramp {$expectedNeutral}"
    }

    return $null
}

function Test-SingleAccent {
    [CmdletBinding()]
    param($Asset)

    $label = '{0}-{1}-{2}' -f $Asset.slug, $Asset.palette, $Asset.size
    $accentCount = (Get-AccentRoleList -Asset $Asset).Count
    if ($accentCount -gt 1) {
        return "$label`: asset carries $accentCount accent roles (max 1)"
    }

    return $null
}

function Test-AccentContrast {
    [CmdletBinding()]
    param($Asset)

    $label = '{0}-{1}-{2}' -f $Asset.slug, $Asset.palette, $Asset.size
    $band = $surfaceBands[$Asset.palette]
    if ($null -eq $band) {
        return "$label`: palette '$($Asset.palette)' has no declared surface band"
    }

    $inks = @($Asset.primaryHex) + (Get-AccentHexList -Asset $Asset)
    $worst = $null
    $worstInk = $null
    $worstSurface = $null
    foreach ($ink in $inks) {
        foreach ($surface in $band) {
            $ratio = Get-ContrastRatio -Foreground $ink -Background $surface
            if ($null -eq $ratio) {
                return "$label`: '$ink' or '$surface' is not #RRGGBB"
            }
            if ($null -eq $worst -or $ratio -lt $worst) {
                $worst = $ratio
                $worstInk = $ink
                $worstSurface = $surface
            }
        }
    }

    if ($worst -lt $contrastFloor) {
        return ('{0}: ink {1} measures {2:N2} against {3}, below the {4:N1} floor' -f
            $label, $worstInk, $worst, $worstSurface, $contrastFloor)
    }

    return $null
}

function Test-InkSeparation {
    [CmdletBinding()]
    param(
        [string]$PrimaryRole,
        [string]$AccentRole,
        [string]$PrimaryHex,
        [string]$AccentHex
    )

    if ([string]::IsNullOrWhiteSpace($AccentHex)) {
        return $null
    }

    $primaryIsNeutral = $neutralRoles -contains $PrimaryRole
    $accentIsNeutral = $neutralRoles -contains $AccentRole
    if (-not $primaryIsNeutral -and -not $accentIsNeutral) {
        return $null
    }

    $primaryLStar = ConvertTo-LStar -Hex $PrimaryHex
    $accentLStar = ConvertTo-LStar -Hex $AccentHex
    if ($null -eq $primaryLStar -or $null -eq $accentLStar) {
        return "ink separation cannot be measured from '$PrimaryHex' and '$AccentHex'"
    }

    $gap = [Math]::Abs($primaryLStar - $accentLStar)
    if ($gap -ge 15) {
        return $null
    }

    return ('ink separation is {0:N1} L*, below the 15 L* floor (primary ''{1}'', accent ''{2}'')' -f
        $gap, $PrimaryRole, $AccentRole)
}

function Test-SystemReason {
    [CmdletBinding()]
    param($Asset)

    if ($Asset.role -ne 'system') {
        return $null
    }

    $label = '{0}-{1}-{2}' -f $Asset.slug, $Asset.palette, $Asset.size
    $reason = [string]$Asset.reason
    if ([string]::IsNullOrWhiteSpace($reason)) {
        return "$label`: system reason is empty"
    }

    $token = $systemReasonTokens[$Asset.slug]
    if ($null -eq $token) {
        return "$label`: system slug '$($Asset.slug)' has no reason token rule"
    }
    if ($reason.Trim().Length -lt 20) {
        return "$label`: system reason is shorter than 20 characters"
    }
    if ($reason -notmatch [regex]::Escape($token)) {
        return "$label`: system reason does not name its geometry ('$token')"
    }

    return $null
}

function Test-SystemSet {
    [CmdletBinding()]
    param([string[]]$Slugs)

    $actual = [string[]]@($Slugs | Sort-Object -Unique)
    [Array]::Sort($actual, [System.StringComparer]::Ordinal)
    $expected = [string[]]$systemSlugs.Clone()
    [Array]::Sort($expected, [System.StringComparer]::Ordinal)

    if (($actual -join ',') -ne ($expected -join ',')) {
        return ('system set is [{0}], expected [{1}]' -f ($actual -join ','), ($expected -join ','))
    }

    return $null
}

function Test-SolidSet {
    [CmdletBinding()]
    param([string[]]$Slugs)

    $actual = [string[]]@($Slugs | Sort-Object -Unique)
    [Array]::Sort($actual, [System.StringComparer]::Ordinal)
    $expected = [string[]]$solidSlugs.Clone()
    [Array]::Sort($expected, [System.StringComparer]::Ordinal)

    if (($actual -join ',') -ne ($expected -join ',')) {
        return ('solid set is [{0}], expected [{1}]' -f ($actual -join ','), ($expected -join ','))
    }

    return $null
}

function Test-DeclaredInk {
    [CmdletBinding()]
    param($Asset)

    $problems = [System.Collections.Generic.List[string]]::new()
    $label = '{0}-{1}-{2}' -f $Asset.slug, $Asset.palette, $Asset.size

    if ($paletteNames -notcontains $Asset.palette) {
        $problems.Add("$label declares palette '$($Asset.palette)'")
    }
    if ($Asset.size -ne 16 -and $Asset.size -ne 32) {
        $problems.Add("$label declares size $($Asset.size)")
    }
    if ($Asset.ink -ne 'Single' -and $Asset.ink -ne 'TwoTone') {
        $problems.Add("$label declares ink '$($Asset.ink)'")
    }

    $primarySource = $approvedRoles[$Asset.primaryRole]
    if ($null -eq $primarySource) {
        $problems.Add("$label declares primary role '$($Asset.primaryRole)'")
    }
    elseif ($Asset.primaryHex -ne $primarySource) {
        $problems.Add("$label declares primary hex $($Asset.primaryHex) for role '$($Asset.primaryRole)' (expected $primarySource)")
    }

    $accentRoleList = Get-AccentRoleList -Asset $Asset
    $accentHexList = Get-AccentHexList -Asset $Asset
    if ($accentRoleList.Count -ne $accentHexList.Count) {
        $problems.Add("$label declares $($accentRoleList.Count) accent role(s) and $($accentHexList.Count) accent hex(es)")
    }
    for ($index = 0; $index -lt [Math]::Min($accentRoleList.Count, $accentHexList.Count); $index++) {
        $role = $accentRoleList[$index]
        $source = $approvedRoles[$role]
        if ($null -eq $source) {
            $problems.Add("$label declares accent role '$role'")
        }
        elseif ($accentHexList[$index] -ne $source) {
            $problems.Add("$label declares accent hex $($accentHexList[$index]) for role '$role' (expected $source)")
        }
    }

    foreach ($problem in @(
            (Test-DeclaredRole -Asset $Asset),
            (Test-AccentRole -Asset $Asset),
            (Test-NeutralRamp -Asset $Asset),
            (Test-SingleAccent -Asset $Asset),
            (Test-AccentContrast -Asset $Asset),
            (Test-SystemReason -Asset $Asset))) {
        if ($null -ne $problem) {
            $problems.Add($problem)
        }
    }

    for ($index = 0; $index -lt [Math]::Min($accentRoleList.Count, $accentHexList.Count); $index++) {
        $problem = Test-InkSeparation -PrimaryRole $Asset.primaryRole `
            -AccentRole $accentRoleList[$index] `
            -PrimaryHex $Asset.primaryHex `
            -AccentHex $accentHexList[$index]
        if ($null -ne $problem) {
            $problems.Add("$label`: $problem")
        }
    }

    return $problems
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
        $_ -match '-(light|dark|darkgray)-(16|32)\.png$' -and -not $Referenced.Contains($_)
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
            [string]$Role = 'general',
            [string]$Ink = 'TwoTone',
            [string]$PrimaryRole = 'neutral-light',
            [string[]]$AccentRoles = @('kroll-blue'),
            [string]$PrimaryHex = '#1F1F1F',
            [string[]]$AccentHexes = @('#14487F'),
            [string]$SystemCategory = $null,
            [string]$Reason = ''
        )

        return [pscustomobject]@{
            slug           = $Slug
            size           = $Size
            palette        = $Palette
            role           = $Role
            ink            = $Ink
            primaryRole    = $PrimaryRole
            accentRoles    = $AccentRoles
            primaryHex     = $PrimaryHex
            accentHexes    = $AccentHexes
            systemCategory = $SystemCategory
            reason         = $Reason
        }
    }

    # --- Declared role, neutral ramp, accent membership and count ----------------
    $correctProblems = @(Test-DeclaredInk -Asset (Get-TestAsset))
    if ($correctProblems.Count -ne 0) {
        $selfTestFailures.Add('a correct two-tone declaration was rejected: ' + ($correctProblems -join ' | '))
    }
    if (@(Test-DeclaredInk -Asset (Get-TestAsset -Role '')).Count -eq 0) {
        $selfTestFailures.Add('an asset with no role passed')
    }
    if (@(Test-DeclaredInk -Asset (Get-TestAsset -Ink 'Single' -AccentRoles @() -AccentHexes @())).Count -eq 0) {
        $selfTestFailures.Add('a general asset with no accent passed')
    }
    if ($null -eq (Test-SingleAccent -Asset (Get-TestAsset -AccentRoles @('kroll-blue', 'forest-green') -AccentHexes @('#14487F', '#215732')))) {
        $selfTestFailures.Add('an asset carrying two accents passed')
    }
    if ($null -eq (Test-AccentRole -Asset (Get-TestAsset -AccentRoles @('lime-green') -AccentHexes @('#C4D600')))) {
        $selfTestFailures.Add('a retired lime accent passed the closed set')
    }
    if ($null -eq (Test-NeutralRamp -Asset (Get-TestAsset -PrimaryRole 'kroll-blue' -PrimaryHex '#14487F'))) {
        $selfTestFailures.Add('a chromatic primary passed the neutral ramp')
    }
    if (@(Test-DeclaredInk -Asset (Get-TestAsset -Palette 'darkgray' -PrimaryRole 'neutral-mid' -PrimaryHex '#D0D0D0' -AccentRoles @('sky-blue') -AccentHexes @('#4C9FC8'))).Count -ne 0) {
        $selfTestFailures.Add('a correct darkgray declaration was rejected')
    }
    if ($null -eq (Test-NeutralRamp -Asset (Get-TestAsset -Palette 'darkgray' -PrimaryRole 'neutral-dark' -PrimaryHex '#F2F2F2'))) {
        $selfTestFailures.Add('darkgray declaring neutral-dark passed the neutral ramp')
    }
    if ($null -eq (Test-NeutralRamp -Asset (Get-TestAsset -Palette 'light' -PrimaryRole 'neutral-mid' -PrimaryHex '#D0D0D0'))) {
        $selfTestFailures.Add('neutral-mid passed on the light palette')
    }
    if (@(Test-DeclaredInk -Asset (Get-TestAsset -Palette 'midnight')).Count -eq 0) {
        $selfTestFailures.Add('a fourth palette passed the closed palette set')
    }
    if ($null -eq (Test-AccentRole -Asset (Get-TestAsset -AccentRoles @('sky-blue') -AccentHexes @('#4C9FC8')))) {
        $selfTestFailures.Add('sky-blue passed as a light member')
    }
    if ($null -ne (Test-AccentRole -Asset (Get-TestAsset -Palette 'darkgray' -PrimaryRole 'neutral-mid' -PrimaryHex '#D0D0D0' -AccentRoles @('sky-blue') -AccentHexes @('#4C9FC8')))) {
        $selfTestFailures.Add('sky-blue was rejected as a darkgray member')
    }
    if ($null -eq (Test-AccentContrast -Asset (Get-TestAsset -AccentRoles @('sky-blue') -AccentHexes @('#4C9FC8')))) {
        $selfTestFailures.Add('sky-blue passed the light contrast floor')
    }
    if ($null -eq (Test-AccentRole -Asset (Get-TestAsset -Role 'affirmative' -AccentRoles @('kroll-blue') -AccentHexes @('#14487F')))) {
        $selfTestFailures.Add('a general blue accent passed as the affirmative accent')
    }
    if (@(Test-DeclaredInk -Asset (Get-TestAsset -PrimaryRole 'light-blue' -PrimaryHex '#6AA6D8')).Count -eq 0) {
        $selfTestFailures.Add('a tertiary role passed')
    }
    if (@(Test-DeclaredInk -Asset (Get-TestAsset -PrimaryHex '#00B0F0')).Count -eq 0) {
        $selfTestFailures.Add('an activity token hex passed')
    }
    if (@(Test-DeclaredInk -Asset (Get-TestAsset -Slug 'column-visible' -Size 16 -Ink 'TwoTone' -AccentRoles @('kroll-blue') -AccentHexes @('#14487F') -SystemCategory 'state' -Reason 'The single tick carries the visible state.')).Count -eq 0) {
        $selfTestFailures.Add('a system slug carrying an accent passed')
    }
    if (@(Test-DeclaredInk -Asset (Get-TestAsset -Slug 'remove' -Role 'critical' -AccentRoles @('punch') -AccentHexes @('#D95C52'))).Count -eq 0) {
        $selfTestFailures.Add('remove declared two-tone passed')
    }
    if (@(Test-DeclaredInk -Asset (Get-TestAsset -Slug 'refresh-chart' -Role 'general')).Count -eq 0) {
        $selfTestFailures.Add('refresh-chart declared neutral passed')
    }
    $correct16Problems = @(Test-DeclaredInk -Asset (Get-TestAsset -Size 16))
    if ($correct16Problems.Count -ne 0) {
        $selfTestFailures.Add('a correct 16 px general two-tone declaration was rejected: ' + ($correct16Problems -join ' | '))
    }

    # --- The 3.0 contrast floor (Revision 6.3) -----------------------------------
    if ((Get-ContrastRatio -Foreground '#E2665C' -Background '#F3F2F1') -ge $contrastFloor) {
        $selfTestFailures.Add('the retired #E2665C passed the 3.0 floor')
    }
    foreach ($palette in $paletteNames) {
        foreach ($surface in $surfaceBands[$palette]) {
            if ((Get-ContrastRatio -Foreground '#D95C52' -Background $surface) -lt $contrastFloor) {
                $selfTestFailures.Add("the Punch red failed against $surface")
            }
        }
    }
    if ((Get-ContrastRatio -Foreground '#D95C52' -Background '#E1E1E1') -ge $contrastFloor) {
        $selfTestFailures.Add('the Punch red passed a surface below its numeric break point')
    }
    if ((Get-ContrastRatio -Foreground '#4C9FC8' -Background '#F3F2F1') -ge $contrastFloor) {
        $selfTestFailures.Add('sky-blue passed the light band')
    }

    # --- Ink separation (Revisions 6.4 and 7.4) ----------------------------------
    if ($null -eq (Test-InkSeparation -PrimaryRole 'neutral-light' -AccentRole 'neutral-light' -PrimaryHex '#1F1F1F' -AccentHex '#3A3A3A')) {
        $selfTestFailures.Add('a 12.6 L* separation passed the 15 L* floor')
    }
    if ($null -ne (Test-InkSeparation -PrimaryRole 'neutral-light' -AccentRole 'sky-blue' -PrimaryHex '#1F1F1F' -AccentHex '#4C9FC8')) {
        $selfTestFailures.Add('a 50.3 L* separation was rejected')
    }
    if ($null -ne (Test-InkSeparation -PrimaryRole 'neutral-light' -AccentRole 'kroll-blue' -PrimaryHex '#1F1F1F' -AccentHex '#14487F')) {
        $selfTestFailures.Add('the shipped 18.4 L* minimum was rejected')
    }
    if ($null -eq (Test-InkSeparation -PrimaryRole 'neutral-mid' -AccentRole 'forest-green-lift' -PrimaryHex '#C8C8C8' -AccentHex '#46B56A')) {
        $selfTestFailures.Add('a 14.6 L* darkgray separation passed the 15 L* floor')
    }
    if ($null -ne (Test-InkSeparation -PrimaryRole 'neutral-mid' -AccentRole 'forest-green-lift' -PrimaryHex '#D0D0D0' -AccentHex '#46B56A')) {
        $selfTestFailures.Add('the shipped 17.4 L* darkgray separation was rejected')
    }

    # --- The fourteen system reasons (Revision 6.5) ------------------------------
    $systemReasonSamples = [ordered]@{
        'column-visible'    = 'The single tick carries the visible state; geometry alone, no colour.'
        'column-hidden'     = 'The single dash carries the hidden state; the tick''s absence, not a colour, is the signal.'
        'cell-lock-closed'  = 'The closed shackle meets the lock body, so the locked state is read from a closed loop.'
        'cell-lock-open'    = 'The open shackle ends short of the body; the visible gap is the unlocked state.'
        'chart-lock-closed' = 'A closed shackle over the body, whose keyhole marks the chart''s shapes; the closed loop states locked.'
        'chart-lock-open'   = 'The same body and keyhole with an open shackle; only the gap differs from chart-lock-closed.'
        'warnings'          = 'The triangle with its exclamation stroke and dot states the warning; the mark, not a colour, carries it.'
        'promote'           = 'Three right-hand bars plus a left chevron: the chevron states the move, the bars the list it moves within.'
        'demote'            = 'The same three bars with a right chevron; direction alone separates it from promote.'
        'move-up'           = 'An up chevron on a vertical shaft; the direction is the whole affordance.'
        'move-down'         = 'A down chevron on the same shaft; the mirror of move-up and nothing else.'
        'expand-all'        = 'Two outward chevrons on one axis: top up, bottom down, the list opening.'
        'collapse-all'      = 'Two inward chevrons on the same axis, pointing at each other, the list closing.'
        'calendar'          = 'Two binding posts over a rounded frame with one header rule: the date-picker face.'
    }
    foreach ($slug in $systemSlugs) {
        $asset = Get-TestAsset -Slug $slug -Size 16 -Role 'system' -Ink 'Single' `
            -AccentRoles @() -AccentHexes @() -SystemCategory 'state' -Reason $systemReasonSamples[$slug]
        if (@(Test-DeclaredInk -Asset $asset).Count -ne 0) {
            $selfTestFailures.Add("the authored $slug reason was rejected")
        }
    }
    $emptyReason = Get-TestAsset -Slug 'warnings' -Size 16 -Role 'system' -Ink 'Single' `
        -AccentRoles @() -AccentHexes @() -SystemCategory 'state'
    if ($null -eq (Test-SystemReason -Asset $emptyReason)) {
        $selfTestFailures.Add('an empty system reason passed')
    }
    $unnamedReason = Get-TestAsset -Slug 'warnings' -Size 16 -Role 'system' -Ink 'Single' `
        -AccentRoles @() -AccentHexes @() -SystemCategory 'state' `
        -Reason 'The mark and its stroke state the warning.'
    if ($null -eq (Test-SystemReason -Asset $unnamedReason)) {
        $selfTestFailures.Add('a system reason not naming its geometry passed')
    }
    if ($null -ne (Test-SystemReason -Asset (Get-TestAsset))) {
        $selfTestFailures.Add('a non-system asset with an empty reason was rejected')
    }
    $unknownSystemSlug = Get-TestAsset -Slug 'send-to-word' -Size 16 -Role 'system' -Ink 'Single' `
        -AccentRoles @() -AccentHexes @() -SystemCategory 'state' `
        -Reason 'The tick carries the state; geometry alone, no colour.'
    if ($null -eq (Test-SystemReason -Asset $unknownSystemSlug)) {
        $selfTestFailures.Add('a fifteenth system slug passed without a reason rule')
    }

    # --- The two exact allowlists -------------------------------------------------
    if ($null -ne (Test-SystemSet -Slugs $systemSlugs)) {
        $selfTestFailures.Add('the approved system set was rejected')
    }
    if ($null -eq (Test-SystemSet -Slugs ($systemSlugs + 'send-to-word'))) {
        $selfTestFailures.Add('a fifteenth system slug passed the exact set')
    }
    if ($null -eq (Test-SystemSet -Slugs ($systemSlugs | Where-Object { $_ -ne 'calendar' }))) {
        $selfTestFailures.Add('a missing system slug passed the exact set')
    }
    if ($null -ne (Test-SolidSet -Slugs $solidSlugs)) {
        $selfTestFailures.Add('the approved solid set was rejected')
    }
    if ($null -eq (Test-SolidSet -Slugs ($solidSlugs + 'paste'))) {
        $selfTestFailures.Add('a third solid slug passed the exact set')
    }
    if ($null -eq (Test-SolidSet -Slugs @('remove'))) {
        $selfTestFailures.Add('a missing solid slug passed the exact set')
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
    if (@(Get-GlyphOrphanName -Name @('brand-new-darkgray-32.png') -Referenced $orphanProbe).Count -ne 1) {
        $selfTestFailures.Add('a darkgray asset absent from the manifest was not reported as an orphan')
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
if (-not $manifest.PSObject.Properties['contrastFloor'] -or $manifest.contrastFloor -ne $contrastFloor) {
    $failures.Add("manifest contrastFloor is missing or not $contrastFloor")
}
if (-not $manifest.PSObject.Properties['surfaceBands']) {
    $failures.Add('manifest surfaceBands is missing')
}
else {
    foreach ($palette in $paletteNames) {
        $band = if ($manifest.surfaceBands.PSObject.Properties[$palette]) {
            @($manifest.surfaceBands.$palette)
        }
        else { @() }
        if ($band.Count -lt 2) {
            $failures.Add("manifest surfaceBands.$palette is missing or incomplete")
            continue
        }
        foreach ($surface in $band) {
            if ($null -eq (ConvertTo-Rgb -Hex ([string]$surface))) {
                $failures.Add("manifest surfaceBands.$palette declares '$surface', which is not #RRGGBB")
            }
        }
    }
}

$manifestAssets = @($manifest.assets)
if ($manifestAssets.Count -eq 0) {
    Write-Error "No assets were parsed from $manifestFile."
    exit 1
}

$requiredFields = @(
    'slug', 'size', 'palette', 'role', 'ink', 'primaryRole', 'accentRoles',
    'primaryHex', 'accentHexes', 'systemCategory', 'reason', 'sha256'
)

$seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$referencedFiles = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$systemSeen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
$solidSeen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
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

    if ($asset.role -eq 'system') {
        $null = $systemSeen.Add([string]$asset.slug)
    }
    if ($solidRoles -contains $asset.role) {
        $null = $solidSeen.Add([string]$asset.slug)
    }

    $path = Join-Path $resourceDirectory $file
    if (-not (Test-Path -LiteralPath $path)) {
        $failures.Add("$file is committed in the manifest but missing on disk")
        continue
    }

    $primary = ConvertTo-Rgb -Hex $asset.primaryHex
    $accentHexList = Get-AccentHexList -Asset $asset
    $accent = if ($accentHexList.Count -gt 0) { ConvertTo-Rgb -Hex $accentHexList[0] } else { $primary }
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

$systemProblem = Test-SystemSet -Slugs @($systemSeen)
if ($null -ne $systemProblem) {
    $failures.Add($systemProblem)
}

$solidProblem = Test-SolidSet -Slugs @($solidSeen)
if ($null -ne $solidProblem) {
    $failures.Add($solidProblem)
}

# The catalogue-derived set must be covered by the manifest: every control's declared
# slug/size and every 16 px state constant, in every palette. The 15 callback-driven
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
    foreach ($palette in $paletteNames) {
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

Write-Host ('OK: {0} control(s) and {1} glyph asset(s) verified across all palettes, with no imageMso and no orphan.' -f $declaredIds.Count, $checked)
