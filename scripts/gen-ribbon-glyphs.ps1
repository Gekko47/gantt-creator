#requires -Version 7
<#
.SYNOPSIS
    Regenerates the ribbon's committed glyph images from Lucide geometry.

.DESCRIPTION
    The RibbonX surface cannot be given an SVG and the add-in deliberately carries
    no SVG renderer, so every glyph is rasterised HERE, once, under review, and
    committed as a PNG. The runtime only decodes an embedded PNG.

    Two families of geometry are used:

      * the static control glyphs, one per control, at 32 px on a large control and
        16 px on a normal control or a menu row;
      * the state glyphs, where the picture follows a toggle or a row's own state:
        the column tick and dash, and the two padlock pairs.

    Every glyph is rendered twice, once for a light ribbon and once for a dark
    one, so the callback that answers Excel can pick the pair that matches the
    Office theme (ADR-0063).

    R5.29 increment B (owner ruling 2026-12-09) draws every glyph neutral-first:
    a neutral primary mass plus at most one declared accent on named secondary
    geometry, with Forest Green replacing Kroll Green, Punch at #D95C52, and
    exactly two solid glyphs (refresh-chart green, remove red). Revision 7 adds a
    third palette for the Dark Gray Office theme, whose neutral is #D0D0D0 while
    the Black theme keeps #F2F2F2. The manifest is version 4 and carries the role,
    accent roles, contrast floor and surface band the gate enforces.

    Geometry is Lucide's, verbatim. Each entry below is the `d` attribute Lucide
    publishes for that icon on its 24 x 24 view box, with stroke width 2 and round
    caps and joins; `rect:` and `circle:` entries are the SVG primitives Lucide
    uses in the same icons. Nothing here is retyped from a screenshot.

    WPF's geometry mini-language parses that `d` syntax directly, so the script
    carries no path parser of its own. That is also why rotated arcs such as the
    ones in `table-rows-split` render correctly without special handling.

.PARAMETER ResourceDirectory
    Where the PNGs are written. Defaults to the add-in's Resources folder.

.PARAMETER Verify
    Renders every pair into a temporary folder, compares each SHA-256 with the
    committed PNG and the manifest entry, prints the byte-identical count and
    writes nothing to the repository.

.EXAMPLE
    pwsh -NoProfile -File scripts/gen-ribbon-glyphs.ps1

.EXAMPLE
    pwsh -NoProfile -File scripts/gen-ribbon-glyphs.ps1 -Verify

.NOTES
    Deterministic on a machine: the same script, runtime and assembly produce the
    same pixels, so a diff means the geometry or the ink changed. Run it, look at
    the PNGs, commit them.

    The ink tables are the only source of colour. The generator also emits
    `scripts/ribbon-glyph-manifest.json` from the same tables that draw the PNGs,
    so the manifest cannot drift by hand. `-Verify` renders into a temp folder and
    compares hashes, so a joint regeneration cannot hide a pixel change.

    This script supersedes `scripts/gen-column-visibility-icons.ps1`, which drew
    the same two families by hand with a fixed black pen and therefore could not
    answer a dark ribbon.
#>
[CmdletBinding()]
param(
    [string]$ResourceDirectory = (Join-Path $PSScriptRoot '..\src\GanttCreator.AddIn\Resources'),
    [switch]$Verify
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase

$committedDirectory = $ResourceDirectory
if ($Verify) {
    # Render away from the repository; the catalogues and manifest are not rewritten.
    $ResourceDirectory = Join-Path ([System.IO.Path]::GetTempPath()) ('gantt-glyph-verify-' + [guid]::NewGuid().ToString('N'))
}

$viewBox = 24.0
$strokeWidth = 2.0

# R5.29 increment B (owner ruling 2026-12-09, Revision 5 of the plan as amended by
# Revision 6), extended by Revision 7's darkgray surface neutral. These eight roles
# are the only colours an icon may draw with. RGB is authoritative and the hexes are
# derived from it (#14487F from 20,72,127; #4C9FC8 from 76,159,200; #215732 from
# 33,87,50; #46B56A from 70,181,106; #D95C52 from 217,92,82; #D0D0D0 from 208,208,208).
# The neutral triple is the icon's general mass; the chromatic roles are accents
# confined to declared secondary geometry, except the two solids. Tertiary brand
# colours (Light Blue, Ocean Blue, Cool Gray, Pear Green) are deliberately absent,
# and no role reuses the chart's critical/planned/as-built activity tokens.
#
# Measured with the WCAG 2.1 relative-luminance formula against the declared surface
# band below, taking the worst endpoint of each palette: neutral-light 14.74 on
# #F3F2F1, neutral-dark 11.29 on #333333, neutral-mid 8.19 on #333333, kroll-blue
# 8.30, sky-blue 4.27, forest-green 7.59, forest-green-lift 4.86, punch 3.35 on
# #F3F2F1 and 3.37 on #333333. The band endpoints are an Office-version assumption
# the live gate records per theme; they are not a measured sample and no Office
# documentation is cited for them.
$inkRoles = [ordered]@{
    'neutral-light'     = @(0x1F, 0x1F, 0x1F)
    'neutral-mid'       = @(0xD0, 0xD0, 0xD0)
    'neutral-dark'      = @(0xF2, 0xF2, 0xF2)
    'kroll-blue'        = @(0x14, 0x48, 0x7F)
    'sky-blue'          = @(0x4C, 0x9F, 0xC8)
    'forest-green'      = @(0x21, 0x57, 0x32)
    'forest-green-lift' = @(0x46, 0xB5, 0x6A)
    'punch'             = @(0xD9, 0x5C, 0x52)
}

# The six approved pairings, one per role. Every non-solid pair keeps a neutral
# primary; only the accent changes with the role. Light, dark and the grey Office
# surface swap the member rather than the hue, except Punch, whose darker red clears
# the 3.0 floor on all three. The Grey accent is the dark member; the solids are the
# same ink on Grey as on Dark, so those two files are byte-identical twins.
$pairings = [ordered]@{
    'neutral'      = @{
        Light = @{ Primary = 'neutral-light'; Accent = 'neutral-light' }
        Dark  = @{ Primary = 'neutral-dark'; Accent = 'neutral-dark' }
        Grey  = @{ Primary = 'neutral-mid'; Accent = 'neutral-mid' }
    }
    'neutral-blue' = @{
        Light = @{ Primary = 'neutral-light'; Accent = 'kroll-blue' }
        Dark  = @{ Primary = 'neutral-dark'; Accent = 'sky-blue' }
        Grey  = @{ Primary = 'neutral-mid'; Accent = 'sky-blue' }
    }
    'neutral-green' = @{
        Light = @{ Primary = 'neutral-light'; Accent = 'forest-green' }
        Dark  = @{ Primary = 'neutral-dark'; Accent = 'forest-green-lift' }
        Grey  = @{ Primary = 'neutral-mid'; Accent = 'forest-green-lift' }
    }
    'neutral-red'  = @{
        Light = @{ Primary = 'neutral-light'; Accent = 'punch' }
        Dark  = @{ Primary = 'neutral-dark'; Accent = 'punch' }
        Grey  = @{ Primary = 'neutral-mid'; Accent = 'punch' }
    }
    'solid-green'  = @{
        Light = @{ Primary = 'forest-green'; Accent = 'forest-green' }
        Dark  = @{ Primary = 'forest-green-lift'; Accent = 'forest-green-lift' }
        Grey  = @{ Primary = 'forest-green-lift'; Accent = 'forest-green-lift' }
    }
    'solid-red'    = @{
        Light = @{ Primary = 'punch'; Accent = 'punch' }
        Dark  = @{ Primary = 'punch'; Accent = 'punch' }
        Grey  = @{ Primary = 'punch'; Accent = 'punch' }
    }
}

# The closed role vocabulary and the accent count each role carries. The guard below
# refuses a missing or unknown role and any role/accent mismatch, so a new asset cannot
# be drawn without a classification.
$inkRoleNames = @(
    'general'
    'affirmative'
    'critical'
    'system'
    'solid-affirmative'
    'solid-destructive'
)
$twoToneRoles = @('general', 'affirmative', 'critical')
$solidRoles = @('solid-affirmative', 'solid-destructive')

# The one role-to-pairing map. A role selects its pair here and nowhere else, so the
# PNG ink and the manifest cannot disagree about which pair a role means.
$rolePairs = [ordered]@{
    'general'           = 'neutral-blue'
    'affirmative'       = 'neutral-green'
    'critical'          = 'neutral-red'
    'system'            = 'neutral'
    'solid-affirmative' = 'solid-green'
    'solid-destructive' = 'solid-red'
}

# The category each system slug declares (Revision 5.5). The gate refuses a system
# asset whose category is missing or outside {state, affordance}.
$systemCategoryBySlug = [ordered]@{
    'column-visible'     = 'state'
    'column-hidden'      = 'state'
    'cell-lock-closed'   = 'state'
    'cell-lock-open'     = 'state'
    'chart-lock-closed'  = 'state'
    'chart-lock-open'    = 'state'
    'warnings'           = 'state'
    'promote'            = 'affordance'
    'demote'             = 'affordance'
    'move-up'            = 'affordance'
    'move-down'          = 'affordance'
    'expand-all'         = 'affordance'
    'collapse-all'       = 'affordance'
    'calendar'           = 'affordance'
}

# Lucide geometry. A string is either a path `d`, `rect:x,y,w,h,rx`, or
# `circle:cx,cy,r` / `circle:cx,cy,r,fill` for Lucide's filled dots.
$glyphs = [ordered]@{
    # R5.25: a clock face reads as "duration" at 32 px without borrowing the date
    # pickers' calendar glyph (Lucide `clock`).
    'duration-mode'     = @(
        'circle:12,12,10'
        'M12 6v6l4 2'
    )
    'initialise-sheet'  = @(
        'rect:3,3,18,18,2'
        'M9 8h7'
        'M8 12h6'
        'M11 16h5'
    )
    # Lucide `copy`: two overlapping rounded rectangles, the duplicate verb.
    'duplicate-chart'   = @(
        'rect:8,8,14,14,2'
        'M4 16c-1.1 0-2-.9-2-2V4c0-1.1.9-2 2-2h10c1.1 0 2 .9 2 2'
    )
    # R5.29 increment B: `repair|32` gains the general accent. Lucide's `wrench` is one
    # closed `d`, and the generator accents whole geometry items, so item 2 re-strokes the
    # handle segment on top of the identical full path. The two pens share width 2 and
    # round caps, so the accent covers the neutral stroke along the handle and the
    # silhouette is Lucide's, unchanged: this is an ink split, not a redesign.
    'repair'            = @(
        'M14.7 6.3a1 1 0 0 0 0 1.4l1.6 1.6a1 1 0 0 0 1.4 0l3.106-3.105c.32-.322.863-.22.983.218a6 6 0 0 1-8.259 7.057l-7.91 7.91a1 1 0 0 1-2.999-3l7.91-7.91a6 6 0 0 1 7.057-8.259c.438.12.54.662.219.984z'
        'M13.53 13.47l-7.91 7.91a1 1 0 0 1-2.999-3l7.91-7.91'
    )
    'validate'          = @(
        'M13 5h8'
        'M13 12h8'
        'M13 19h8'
        'm3 17 2 2 4-4'
        'm3 7 2 2 4-4'
    )
    'add-activity'      = @(
        'M6 5h12'
        'M4 12h10'
        'M12 19h8'
    )
    'add-milestone'     = @(
        'M12 13v8'
        'M12 3v3'
        'M4 6a1 1 0 0 0-1 1v5a1 1 0 0 0 1 1h13a2 2 0 0 0 1.152-.365l3.424-2.317a1 1 0 0 0 0-1.635l-3.424-2.318A2 2 0 0 0 17 6z'
    )
    # R5.16a surface revision 2026-11-17. Three concept rows in the add-entity menus
    # needed a picture that differs at 16 px, where detail is lost and only a
    # silhouette survives. `procurement` doubles each bar of the activity motif, which
    # is how the chart shows hatch; `span-delay` is the same motif collapsed to one
    # bar whose second half has slipped. `procurement` and `span-delay` are
    # deterministic compositions of Lucide's 24 x 24 bar metrics, not traced
    # screenshots. `circle-dashed` is Lucide's own draft ring, adopted on the owner's
    # live review after `pen` was rejected: at 16 px the pen's nib read as a padlock
    # beside the two real padlock glyphs, which is the worst possible confusion on a
    # tab where "locked" is a state.
    'procurement'       = @(
        'M6 4h12'
        'M6 7h12'
        'M4 11h10'
        'M4 14h10'
        'M12 18h8'
        'M12 21h8'
    )
    'span-delay'        = @(
        'M3 10h9'
        'M12 15h9'
    )
    'circle-dashed'     = @(
        'M10.1 2.182a10 10 0 0 1 3.8 0'
        'M13.9 21.818a10 10 0 0 1-3.8 0'
        'M17.609 3.721a10 10 0 0 1 2.69 2.7'
        'M2.182 13.9a10 10 0 0 1 0-3.8'
        'M20.279 17.609a10 10 0 0 1-2.7 2.69'
        'M21.818 10.1a10 10 0 0 1 0 3.8'
        'M3.721 6.391a10 10 0 0 1 2.7-2.69'
        'M6.391 20.279a10 10 0 0 1-2.69-2.7'
    )
    # The two critical rows keep their family shape and gain ONE shared gesture: a
    # wide diagonal struck through it, which is how the chart shows a critical
    # interval overlaying a parent bar. Two slugs rather than one because a bar
    # glyph on a milestone row would name the wrong shape, and the diagonal alone
    # would say "something is critical" without saying what.
    'critical-span'     = @(
        'M6 5h10'
        'M4 12h9'
        'M9 19h9'
        'M6 20 18 4'
    )
    'critical-milestone' = @(
        'M12 13v8'
        'M12 3v3'
        'M4 6a1 1 0 0 0-1 1v5a1 1 0 0 0 1 1h13a2 2 0 0 0 1.152-.365l3.424-2.317a1 1 0 0 0 0-1.635l-3.424-2.318A2 2 0 0 0 17 6z'
        'M6 20 18 4'
    )
    'delineator'        = @(
        'M12 3v18'
        'm16 16 4-4-4-4'
        'm8 8-4 4 4 4'
    )
    'spacer'            = @(
        'M12 2v20'
        'm8 18 4 4 4-4'
        'm8 6 4-4 4 4'
    )
    'splitter'          = @(
        'M14 10h2'
        'M15 22v-8'
        'M15 2v4'
        'M2 10h2'
        'M20 10h2'
        'M3 19h18'
        'M3 22v-6a2 2 135 0 1 2-2h14a2 2 45 0 1 2 2v6'
        'M3 2v2a2 2 45 0 0 2 2h14a2 2 135 0 0 2-2V2'
        'M8 10h2'
        'M9 22v-8'
        'M9 2v4'
    )
    'remove'            = @(
        'M10 11v6'
        'M14 11v6'
        'M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6'
        'M3 6h18'
        'M8 6V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2'
    )
    'promote'           = @(
        'M21 5H11'
        'M21 12H11'
        'M21 19H11'
        'm7 8-4 4 4 4'
    )
    'demote'            = @(
        'M21 5H11'
        'M21 12H11'
        'M21 19H11'
        'm3 8 4 4-4 4'
    )
    'move-up'           = @(
        'm5 12 7-7 7 7'
        'M12 19V5'
    )
    'move-down'         = @(
        'M12 5v14'
        'm19 12-7 7-7-7'
    )
    'expand-all'        = @(
        'm7 15 5 5 5-5'
        'm7 9 5-5 5 5'
    )
    'collapse-all'      = @(
        'm7 20 5-5 5 5'
        'm7 4 5 5 5-5'
    )
    'show-columns'      = @(
        'rect:3,3,18,18,2'
        'M9 3v18'
        'M15 3v18'
    )
    'column-visible'    = @(
        'M20 6 9 17 l-5 -5'
    )
    'column-hidden'     = @(
        'M5 12 h14'
    )
    'theme-settings'    = @(
        'M12 22a1 1 0 0 1 0-20 10 9 0 0 1 10 9 5 5 0 0 1-5 5h-2.25a1.75 1.75 0 0 0-1.4 2.8l.3.4a1.75 1.75 0 0 1-1.4 2.8z'
        'circle:13.5,6.5,0.5,fill'
        'circle:17.5,10.5,0.5,fill'
        'circle:6.5,12.5,0.5,fill'
        'circle:8.5,7.5,0.5,fill'
    )
    'chart-title'       = @(
        'M12 4v16'
        'M4 7V5a1 1 0 0 1 1-1h14a1 1 0 0 1 1 1v2'
        'M9 20h6'
    )
    # R5.27 increment 3: the two page-setup primaries. `scaling` is Lucide's
    # resize arrows on a sheet, so Size setup reads as "change the page size";
    # `scan` is Lucide's frame corners, so Margin setup reads as "the page frame".
    # Both are Lucide's published `d` attributes verbatim on the 24 x 24 view box.
    'scaling'           = @(
        'M12 3H5a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7'
        'M14 15H9v-5'
        'M16 3h5v5'
        'M21 3 9 15'
    )
    'scan'              = @(
        'M3 7V5a2 2 0 0 1 2-2h2'
        'M17 3h2a2 2 0 0 1 2 2v2'
        'M21 17v2a2 2 0 0 1-2 2h-2'
        'M7 21H5a2 2 0 0 1-2-2v-2'
    )
    # R5.27 icon refinement increment 3 (owner ruling D6, 2026-12-08): one picture per
    # fixed size preset. The page pair differs by the sheet's own orientation, and the
    # slide pair by the frame's aspect ratio, so the four never share one generic page.
    # Lucide's 24 x 24 box, stroke 2; the triangles are stroked closed paths like Lucide's
    # own play glyph rather than filled marks the generator cannot express.
    'page-portrait'     = @(
        'rect:6,2,12,20,2'
        'M9 7h6'
        'M9 11h6'
    )
    'page-landscape'    = @(
        'rect:2,6,20,12,2'
        'M6 10h12'
        'M6 14h8'
    )
    'slide-16x9'        = @(
        'rect:2,6,20,11,1'
        'M10 9v5l4.5-2.5z'
    )
    'slide-4x3'         = @(
        'rect:4,3,16,12,1'
        'M10.5 7.5v6l5-3z'
    )
    # R5.1a: the plot-date pickers. Lucide `calendar`, shared by both rows:
    # the label column and the supertip name the end, so two glyphs would add
    # an asset pair and a second decode for no gain.
    'calendar'          = @(
        'M8 2v4'
        'M16 2v4'
        'rect:3,4,18,18,2'
        'M3 10h18'
    )
    'refresh-chart'     = @(
        'M3 12a9 9 0 0 1 9-9 9.75 9.75 0 0 1 6.74 2.74L21 8'
        'M21 3v5h-5'
        'M21 12a9 9 0 0 1-9 9 9.75 9.75 0 0 1-6.74-2.74L3 16'
        'M8 16H3v5'
    )
    'warnings'          = @(
        'm21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3'
        'M12 9v4'
        'M12 17h.01'
    )
    'cell-lock-closed'  = @(
        'rect:3,11,18,11,2'
        'M7 11V7a5 5 0 0 1 10 0v4'
    )
    'cell-lock-open'    = @(
        'rect:3,11,18,11,2'
        'M7 11V7a5 5 0 0 1 9.9-1'
    )
    'chart-lock-closed' = @(
        'circle:12,16,1'
        'rect:3,10,18,12,2'
        'M7 10V7a5 5 0 0 1 10 0v3'
    )
    'chart-lock-open'   = @(
        'circle:12,16,1'
        'rect:3,10,18,12,2'
        'M7 10V7a5 5 0 0 1 9.33-2.5'
    )
    'diagnostics'       = @(
        'm12 14 4-4'
        'M3.34 19a10 10 0 1 1 17.32 0'
    )
    'open-log'          = @(
        'M6 22a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h8a2.4 2.4 0 0 1 1.704.706l3.588 3.588A2.4 2.4 0 0 1 20 8v12a2 2 0 0 1-2 2z'
        'M14 2v5a1 1 0 0 0 1 1h5'
        'M10 9H8'
        'M16 13H8'
        'M16 17H8'
    )
    # R6.8: Copy Editable. Lucide `copy` - two overlapping cards, the standard
    # "copy to clipboard" shape; the command puts a verified shape group there.
    'copy-editable'     = @(
        'rect:8,8,14,14,2'
        'M4 16c-1.1 0-2-.9-2-2V4c0-1.1.9-2 2-2h10c1.1 0 2 .9 2 2'
    )
    # R2.11e: Paste activities. Lucide `clipboard-paste` - the clipboard the rows land
    # on, with an arrow into it; distinct from Copy Editable's two cards.
    'paste'             = @(
        'M9 2h6a1 1 0 0 1 1 1v2H8V3a1 1 0 0 1 1-1z'
        'M8 4H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V6a2 2 0 0 0-2-2h-2'
        'M12 11v6'
        'M9 14l3 3 3-3'
    )
    # R2.11f: Undo paste. Lucide `undo-2` - the reverse arrow, the standard undo shape.
    'undo'              = @(
        'M9 14 4 9l5-5'
        'M4 9h10.5a5.5 5.5 0 0 1 5.5 5.5v0a5.5 5.5 0 0 1-5.5 5.5H11'
    )
    # R7.6: Send to PowerPoint. Lucide `presentation` - a board on a stand, the surface
    # the command fills with the verified editable chart group.
    'send-to-powerpoint' = @(
        'M2 3h20'
        'M21 3v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V3'
        'm7 21 5-5 5 5'
    )
    # Lucide `image-down`: the Export PNG button (R8.8).
    'export-png'        = @(
        'M10.3 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2v10l-3.1-3.1a2 2 0 0 0-2.814.014L6 21'
        'm14 19 3 3v-5.5'
        'm17 22 3-3'
        'circle:9,9,2'
    )
}

# Control id -> glyph slug and pixel size. This is the single source for what the
# ribbon consumes; the generated C# catalogue is projected from the same table so
# the two can never disagree.
$controlGlyphs = [ordered]@{
    btnInitialiseSheet      = @{ Glyph = 'initialise-sheet'; Size = 32 }
    btnRepairConfig         = @{ Glyph = 'repair'; Size = 32 }
    btnValidateSheet        = @{ Glyph = 'validate'; Size = 16 }
    entAsPlannedActivity    = @{ Glyph = 'add-activity'; Size = 16 }
    entAsBuiltActivity      = @{ Glyph = 'add-activity'; Size = 16 }
    entBaselineActivity     = @{ Glyph = 'add-activity'; Size = 16 }
    entCustomActivity       = @{ Glyph = 'circle-dashed'; Size = 16 }
    entDelayEvent           = @{ Glyph = 'span-delay'; Size = 16 }
    entCriticalInterval     = @{ Glyph = 'critical-span'; Size = 16 }
    entAsPlannedProcurement = @{ Glyph = 'procurement'; Size = 16 }
    entAsBuiltProcurement   = @{ Glyph = 'procurement'; Size = 16 }
    entBaselineProcurement  = @{ Glyph = 'procurement'; Size = 16 }
    entAsPlannedMilestone   = @{ Glyph = 'add-milestone'; Size = 16 }
    entAsBuiltMilestone     = @{ Glyph = 'add-milestone'; Size = 16 }
    entBaselineMilestone    = @{ Glyph = 'add-milestone'; Size = 16 }
    entCriticalMilestone    = @{ Glyph = 'critical-milestone'; Size = 16 }
    entCustomMilestone      = @{ Glyph = 'circle-dashed'; Size = 16 }
    entDelineator           = @{ Glyph = 'delineator'; Size = 16 }
    entSpacer               = @{ Glyph = 'spacer'; Size = 16 }
    entSplitter             = @{ Glyph = 'splitter'; Size = 16 }
    btnPasteActivities      = @{ Glyph = 'paste'; Size = 32 }
    btnUndoPaste            = @{ Glyph = 'undo'; Size = 32 }
    btnRemove               = @{ Glyph = 'remove'; Size = 32 }
    btnPromoteToParent      = @{ Glyph = 'promote'; Size = 16 }
    btnDemoteToChild        = @{ Glyph = 'demote'; Size = 16 }
    btnMoveUp               = @{ Glyph = 'move-up'; Size = 16 }
    btnMoveDown             = @{ Glyph = 'move-down'; Size = 16 }
    btnExpandAllGroups      = @{ Glyph = 'expand-all'; Size = 16 }
    btnCollapseAllGroups    = @{ Glyph = 'collapse-all'; Size = 16 }
    btnColumnVisibilityAll  = @{ Glyph = 'show-columns'; Size = 32 }
    # R5.27 icon refinement increment 1 (owner ruling D7, 2026-12-08): the theme split is
    # large, so its primary asks for 32 px. A 16 px asset in a large slot is upscaled by
    # Excel and reads soft; the geometry is unchanged and the size is the fix.
    # R5.28 increment 5 (owner ruling D3): the duplicate btnCustomStylesEdit menu row is
    # gone, so the 16 px theme pair is no longer generated or committed.
    btnThemeSettings        = @{ Glyph = 'theme-settings'; Size = 32 }
    btnChartTitle           = @{ Glyph = 'chart-title'; Size = 16 }
    # R5.27 increment 3: the Size and Margin split primaries are large controls, so they
    # ask for 32 px; their galleries and item rows carry no picture at all.
    # R5.27 icon refinement increment 3: btnSizeSetup left this table because its picture
    # follows the stored preset through GetSizeImage; its five possible assets are state
    # glyphs below.
    btnMarginSetup          = @{ Glyph = 'scan'; Size = 32 }
    btnPlotStartCalendar    = @{ Glyph = 'calendar'; Size = 16 }
    btnPlotFinishCalendar   = @{ Glyph = 'calendar'; Size = 16 }
    btnRefreshSheet         = @{ Glyph = 'refresh-chart'; Size = 32 }
    btnDurationMode         = @{ Glyph = 'duration-mode'; Size = 32 }
    btnCopyEditable         = @{ Glyph = 'copy-editable'; Size = 32 }
    btnSendToPowerPoint     = @{ Glyph = 'send-to-powerpoint'; Size = 32 }
    btnExportPng            = @{ Glyph = 'export-png'; Size = 32 }
    btnWarnings             = @{ Glyph = 'warnings'; Size = 16 }
    # R5.27 icon refinement increment 2 (2026-12-09): Duplicate chart is a large direct
    # child of the Sheet group, so its face is served at 32 px rather than upscaled.
    btnDuplicateChart       = @{ Glyph = 'duplicate-chart'; Size = 32 }
    btnDiagnostics          = @{ Glyph = 'diagnostics'; Size = 16 }
    btnOpenLog              = @{ Glyph = 'open-log'; Size = 16 }
}

# Pictures that follow state rather than control identity, as `slug|size`. The three
# add primaries are here because their label follows the last menu pick (R5.18g): a
# button that says "Spacer" while drawing a delineator is the same defect the label
# fix removed, one channel over. The size primary is here for the same reason since
# R5.27 increment 3 of the icon refinement: its face follows the stored preset.
$stateGlyphs = @(
    'column-visible|16'
    'column-hidden|16'
    'cell-lock-closed|16'
    'cell-lock-open|16'
    'chart-lock-closed|16'
    'chart-lock-open|16'
    'add-activity|32'
    'add-milestone|32'
    'delineator|32'
    'spacer|32'
    'splitter|32'
    'procurement|32'
    'span-delay|32'
    'circle-dashed|32'
    'critical-span|32'
    'critical-milestone|32'
    'page-portrait|32'
    'page-landscape|32'
    'slide-16x9|32'
    'slide-4x3|32'
    'scaling|32'
)

# Per-asset ink, keyed by `slug|size` exactly as the gate checks an asset. Every asset
# pair must have one entry; the guard below refuses a silently-missing entry rather than
# defaulting a large icon to the neutral stroke. `Role` selects the pairing and is written
# to the manifest; `Accent` holds 1-based indexes into that slug's geometry array, and
# `@()` means every item draws in the primary colour (the neutral or solid path). `Reason`
# is required and geometry-naming for the fourteen `system` slugs, empty elsewhere.
$ink = [ordered]@{
    # --- general: neutral mass + Kroll Blue accent (28 slugs, 36 pairs) ----------
    'initialise-sheet|32'    = @{ Role = 'general'; Accent = @(2, 3, 4); Reason = '' }
    'paste|32'               = @{ Role = 'general'; Accent = @(3, 4); Reason = '' }
    'undo|32'                = @{ Role = 'general'; Accent = @(2); Reason = '' }
    'show-columns|32'        = @{ Role = 'general'; Accent = @(2, 3); Reason = '' }
    'scan|32'                = @{ Role = 'general'; Accent = @(3, 4); Reason = '' }
    'scaling|32'             = @{ Role = 'general'; Accent = @(3, 4); Reason = '' }
    'duration-mode|32'       = @{ Role = 'general'; Accent = @(2); Reason = '' }
    'copy-editable|32'       = @{ Role = 'general'; Accent = @(2); Reason = '' }
    'theme-settings|32'      = @{ Role = 'general'; Accent = @(2, 3, 4, 5); Reason = '' }
    'duplicate-chart|32'     = @{ Role = 'general'; Accent = @(2); Reason = '' }
    'add-activity|32'        = @{ Role = 'general'; Accent = @(3); Reason = '' }
    'add-milestone|32'       = @{ Role = 'general'; Accent = @(3); Reason = '' }
    'delineator|32'          = @{ Role = 'general'; Accent = @(2, 3); Reason = '' }
    'spacer|32'              = @{ Role = 'general'; Accent = @(2, 3); Reason = '' }
    'splitter|32'            = @{ Role = 'general'; Accent = @(1, 2, 3, 4, 5, 9, 10, 11); Reason = '' }
    'procurement|32'         = @{ Role = 'general'; Accent = @(2, 4, 6); Reason = '' }
    'span-delay|32'          = @{ Role = 'general'; Accent = @(2); Reason = '' }
    'circle-dashed|32'       = @{ Role = 'general'; Accent = @(2, 4, 6, 8); Reason = '' }
    'page-portrait|32'       = @{ Role = 'general'; Accent = @(2, 3); Reason = '' }
    'page-landscape|32'      = @{ Role = 'general'; Accent = @(2, 3); Reason = '' }
    'slide-16x9|32'          = @{ Role = 'general'; Accent = @(2); Reason = '' }
    'slide-4x3|32'           = @{ Role = 'general'; Accent = @(2); Reason = '' }
    'export-png|32'          = @{ Role = 'general'; Accent = @(2, 3); Reason = '' }
    'send-to-powerpoint|32'  = @{ Role = 'general'; Accent = @(3); Reason = '' }
    'repair|32'              = @{ Role = 'general'; Accent = @(2); Reason = '' }
    'add-activity|16'        = @{ Role = 'general'; Accent = @(3); Reason = '' }
    'add-milestone|16'       = @{ Role = 'general'; Accent = @(3); Reason = '' }
    'circle-dashed|16'       = @{ Role = 'general'; Accent = @(2, 4, 6, 8); Reason = '' }
    'span-delay|16'          = @{ Role = 'general'; Accent = @(2); Reason = '' }
    'procurement|16'         = @{ Role = 'general'; Accent = @(2, 4, 6); Reason = '' }
    'delineator|16'          = @{ Role = 'general'; Accent = @(2, 3); Reason = '' }
    'spacer|16'              = @{ Role = 'general'; Accent = @(2, 3); Reason = '' }
    'splitter|16'            = @{ Role = 'general'; Accent = @(1, 2, 3, 4, 5, 9, 10, 11); Reason = '' }
    'chart-title|16'         = @{ Role = 'general'; Accent = @(2); Reason = '' }
    'diagnostics|16'         = @{ Role = 'general'; Accent = @(2); Reason = '' }
    'open-log|16'            = @{ Role = 'general'; Accent = @(4, 5); Reason = '' }

    # --- affirmative: neutral mass + Forest Green accent (1 pair) ----------------
    'validate|16'            = @{ Role = 'affirmative'; Accent = @(4, 5); Reason = '' }

    # --- critical: neutral mass + Punch accent (2 slugs, 4 pairs) ----------------
    'critical-span|32'       = @{ Role = 'critical'; Accent = @(4); Reason = '' }
    'critical-milestone|32'  = @{ Role = 'critical'; Accent = @(4); Reason = '' }
    'critical-span|16'       = @{ Role = 'critical'; Accent = @(4); Reason = '' }
    'critical-milestone|16'  = @{ Role = 'critical'; Accent = @(4); Reason = '' }

    # --- solid-affirmative / solid-destructive: one hue, no accent --------------
    'refresh-chart|32'       = @{ Role = 'solid-affirmative'; Accent = @(); Reason = '' }
    'remove|32'              = @{ Role = 'solid-destructive'; Accent = @(); Reason = '' }

    # --- system: neutral only, 16 px (14 pairs), each reason names its geometry --
    'column-visible|16'      = @{ Role = 'system'; Accent = @(); Reason = 'The single tick carries the visible state; geometry alone, no colour.' }
    'column-hidden|16'       = @{ Role = 'system'; Accent = @(); Reason = 'The single dash carries the hidden state; the tick''s absence, not a colour, is the signal.' }
    'cell-lock-closed|16'    = @{ Role = 'system'; Accent = @(); Reason = 'The closed shackle meets the lock body, so the locked state is read from a closed loop.' }
    'cell-lock-open|16'      = @{ Role = 'system'; Accent = @(); Reason = 'The open shackle ends short of the body; the visible gap is the unlocked state.' }
    'chart-lock-closed|16'   = @{ Role = 'system'; Accent = @(); Reason = 'A closed shackle over the body, whose keyhole marks the chart''s shapes; the closed loop states locked.' }
    'chart-lock-open|16'     = @{ Role = 'system'; Accent = @(); Reason = 'The same body and keyhole with an open shackle; only the gap differs from chart-lock-closed.' }
    'warnings|16'            = @{ Role = 'system'; Accent = @(); Reason = 'The triangle with its exclamation stroke and dot states the warning; the mark, not a colour, carries it.' }
    'promote|16'             = @{ Role = 'system'; Accent = @(); Reason = 'Three right-hand bars plus a left chevron: the chevron states the move, the bars the list it moves within.' }
    'demote|16'              = @{ Role = 'system'; Accent = @(); Reason = 'The same three bars with a right chevron; direction alone separates it from promote.' }
    'move-up|16'             = @{ Role = 'system'; Accent = @(); Reason = 'An up chevron on a vertical shaft; the direction is the whole affordance.' }
    'move-down|16'           = @{ Role = 'system'; Accent = @(); Reason = 'A down chevron on the same shaft; the mirror of move-up and nothing else.' }
    'expand-all|16'          = @{ Role = 'system'; Accent = @(); Reason = 'Two outward chevrons on one axis: top up, bottom down, the list opening.' }
    'collapse-all|16'        = @{ Role = 'system'; Accent = @(); Reason = 'Two inward chevrons on the same axis, pointing at each other, the list closing.' }
    'calendar|16'            = @{ Role = 'system'; Accent = @(); Reason = 'Two binding posts over a rounded frame with one header rule: the date-picker face.' }
}

# Positive guard: a table entry naming geometry that does not exist is a hard
# failure, not a blank glyph at run time.
$missing = @()
foreach ($entry in $controlGlyphs.Values) {
    if (-not $glyphs.Contains($entry.Glyph)) {
        $missing += $entry.Glyph
    }
}
foreach ($pair in $stateGlyphs) {
    $slug = $pair.Split('|')[0]
    if (-not $glyphs.Contains($slug)) {
        $missing += $slug
    }
}
if ($missing.Count -gt 0) {
    throw "Glyph table names geometry that is not defined: $($missing -join ', ')"
}

function Get-GlyphGeometry {
    [CmdletBinding()]
    param([string]$Descriptor)

    if ($Descriptor.StartsWith('rect:', [StringComparison]::Ordinal)) {
        $parts = $Descriptor.Substring(5).Split(',')
        $bounds = [System.Windows.Rect]::new(
            [double]$parts[0], [double]$parts[1], [double]$parts[2], [double]$parts[3])
        $rect = [System.Windows.Media.RectangleGeometry]::new(
            $bounds, [double]$parts[4], [double]$parts[4])
        return @{ Geometry = $rect; Filled = $false }
    }

    if ($Descriptor.StartsWith('circle:', [StringComparison]::Ordinal)) {
        $parts = $Descriptor.Substring(7).Split(',')
        $circle = [System.Windows.Media.EllipseGeometry]::new(
            [System.Windows.Point]::new([double]$parts[0], [double]$parts[1]),
            [double]$parts[2], [double]$parts[2])
        $filled = $parts.Count -gt 3 -and $parts[3] -eq 'fill'
        return @{ Geometry = $circle; Filled = $filled }
    }

    return @{ Geometry = [System.Windows.Media.Geometry]::Parse($Descriptor); Filled = $false }
}

# Parse every descriptor once, so a malformed path fails here rather than at
# render time inside a loop.
foreach ($slug in $glyphs.Keys) {
    foreach ($descriptor in $glyphs[$slug]) {
        $null = Get-GlyphGeometry -Descriptor $descriptor
    }
}

if (-not (Test-Path -LiteralPath $ResourceDirectory)) {
    $null = New-Item -ItemType Directory -Path $ResourceDirectory -Force
}

$written = 0

function Save-Glyph {
    [CmdletBinding()]
    param(
        [string]$Slug,
        [int]$Size,
        [string]$Palette,
        [System.Windows.Media.Color]$Primary,
        [System.Windows.Media.Color]$Accent,
        [int[]]$AccentItems
    )

    $visual = [System.Windows.Media.DrawingVisual]::new()
    $context = $visual.RenderOpen()
    try {
        $primaryBrush = [System.Windows.Media.SolidColorBrush]::new($Primary)
        $primaryPen = [System.Windows.Media.Pen]::new($primaryBrush, $strokeWidth)
        $primaryPen.StartLineCap = [System.Windows.Media.PenLineCap]::Round
        $primaryPen.EndLineCap = [System.Windows.Media.PenLineCap]::Round
        $primaryPen.LineJoin = [System.Windows.Media.PenLineJoin]::Round

        # Single-colour assets reuse the primary brush and pen, so the draw calls
        # are byte-for-byte the same shape the pre-recolour generator made.
        $accentBrush = $primaryBrush
        $accentPen = $primaryPen
        $accentSet = [System.Collections.Generic.HashSet[int]]::new()
        foreach ($index in $AccentItems) {
            $null = $accentSet.Add($index)
        }
        if ($accentSet.Count -gt 0) {
            $accentBrush = [System.Windows.Media.SolidColorBrush]::new($Accent)
            $accentPen = [System.Windows.Media.Pen]::new($accentBrush, $strokeWidth)
            $accentPen.StartLineCap = [System.Windows.Media.PenLineCap]::Round
            $accentPen.EndLineCap = [System.Windows.Media.PenLineCap]::Round
            $accentPen.LineJoin = [System.Windows.Media.PenLineJoin]::Round
        }

        $scale = $Size / $viewBox
        $context.PushTransform([System.Windows.Media.ScaleTransform]::new($scale, $scale))
        $itemIndex = 0
        foreach ($descriptor in $script:glyphs[$Slug]) {
            $itemIndex++
            $item = Get-GlyphGeometry -Descriptor $descriptor
            $brush = $primaryBrush
            $pen = $primaryPen
            if ($accentSet.Contains($itemIndex)) {
                $brush = $accentBrush
                $pen = $accentPen
            }
            if ($item.Filled) {
                $context.DrawGeometry($brush, $null, $item.Geometry)
            }
            else {
                $context.DrawGeometry($null, $pen, $item.Geometry)
            }
        }
        $context.Pop()
    }
    finally {
        $context.Close()
    }

    $bitmap = [System.Windows.Media.Imaging.RenderTargetBitmap]::new(
        $Size, $Size, 96, 96, [System.Windows.Media.PixelFormats]::Pbgra32)
    $bitmap.Render($visual)

    $encoder = [System.Windows.Media.Imaging.PngBitmapEncoder]::new()
    $encoder.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($bitmap))

    $path = Join-Path $ResourceDirectory ('{0}-{1}-{2}.png' -f $Slug, $Palette, $Size)
    $stream = [System.IO.File]::Create($path)
    try {
        $encoder.Save($stream)
    }
    finally {
        $stream.Dispose()
    }

    return (Get-Item -LiteralPath $path)
}

$pairs = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
foreach ($entry in $controlGlyphs.Values) {
    $null = $pairs.Add(('{0}|{1}' -f $entry.Glyph, $entry.Size))
}
foreach ($pair in $stateGlyphs) {
    $null = $pairs.Add($pair)
}

# Positive guard: every asset pair has exactly one ink entry, every ink entry has
# an asset, and every accent index names a real geometry item. A silently-missing
# entry would default a large icon to the neutral stroke, so it is a hard failure.
$inkProblems = @()
foreach ($pair in $pairs) {
    if (-not $ink.Contains($pair)) {
        $inkProblems += "Ink entry $pair is missing from the ink table"
    }
}
foreach ($pair in $ink.Keys) {
    if (-not $pairs.Contains($pair)) {
        $inkProblems += "ink entry $pair has no asset pair"
    }
    $entry = $ink[$pair]
    if (-not $entry.Contains('Role')) {
        $inkProblems += "Ink entry $pair declares no role"
    }
    elseif ($inkRoleNames -notcontains $entry.Role) {
        $inkProblems += "Ink entry $pair declares unknown role '$($entry.Role)'"
    }
    else {
        $accentCount = @($entry.Accent).Count
        if ($twoToneRoles -contains $entry.Role -and $accentCount -eq 0) {
            $inkProblems += "Ink entry $pair is role '$($entry.Role)' and declares no accent geometry"
        }
        if ($solidRoles -contains $entry.Role -and $accentCount -ne 0) {
            $inkProblems += "Ink entry $pair is a solid role and must declare no accent (has $accentCount)"
        }
        if ($entry.Role -eq 'system' -and $accentCount -ne 0) {
            $inkProblems += "Ink entry $pair is a system role and must declare no accent (has $accentCount)"
        }
    }

    $parts = $pair.Split('|')
    $count = $glyphs[$parts[0]].Count
    foreach ($index in $entry.Accent) {
        if ($index -lt 1 -or $index -gt $count) {
            $inkProblems += "$pair names accent item $index outside 1..$count"
        }
    }
}
if ($inkProblems.Count -gt 0) {
    throw "Ink table does not match the asset table: $($inkProblems -join '; ')"
}

# Ordinal order, then numeric size, so the manifest and the write order are stable
# run to run and machine to machine.
$orderedPairs = [string[]]@($pairs)
[Array]::Sort($orderedPairs, [System.StringComparer]::Ordinal)

$assetRecords = [System.Collections.Generic.List[object]]::new()

foreach ($pair in $orderedPairs) {
    $parts = $pair.Split('|')
    $slug = $parts[0]
    $size = [int]$parts[1]
    $entry = $ink[$pair]
    $pairing = $pairings[$rolePairs[$entry.Role]]
    $hasAccent = @($entry.Accent).Count -gt 0
    $inkKind = if ($hasAccent) { 'TwoTone' } else { 'Single' }
    foreach ($palette in @('light', 'dark', 'darkgray')) {
        $theme = if ($palette -eq 'light') { 'Light' } elseif ($palette -eq 'dark') { 'Dark' } else { 'Grey' }
        $roles = $pairing[$theme]
        $primaryRole = $roles['Primary']
        $accentRole = $roles['Accent']
        $primaryRgb = $inkRoles[$primaryRole]
        $accentRgb = $inkRoles[$accentRole]
        $primaryColor = [System.Windows.Media.Color]::FromRgb($primaryRgb[0], $primaryRgb[1], $primaryRgb[2])
        $accentColor = [System.Windows.Media.Color]::FromRgb($accentRgb[0], $accentRgb[1], $accentRgb[2])

        $file = Save-Glyph -Slug $slug -Size $size -Palette $palette -Primary $primaryColor -Accent $accentColor -AccentItems $entry.Accent
        $hash = (Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash.ToLowerInvariant()
        Write-Host ('wrote {0} ({1} bytes)' -f $file.Name, $file.Length)

        $systemCategory = if ($entry.Role -eq 'system') { $systemCategoryBySlug[$slug] } else { $null }
        $assetRecords.Add([ordered]@{
                slug           = $slug
                size           = $size
                palette        = $palette
                role           = $entry.Role
                ink            = $inkKind
                primaryRole    = $primaryRole
                accentRoles    = @(if ($hasAccent) { $accentRole } else { })
                primaryHex     = ('#{0:X2}{1:X2}{2:X2}' -f $primaryRgb[0], $primaryRgb[1], $primaryRgb[2])
                accentHexes    = @(if ($hasAccent) { '#{0:X2}{1:X2}{2:X2}' -f $accentRgb[0], $accentRgb[1], $accentRgb[2] } else { })
                systemCategory = $systemCategory
                reason         = $entry.Reason
                sha256         = $hash
            })
        $written++
    }
}

$manifestPath = Join-Path $PSScriptRoot 'ribbon-glyph-manifest.json'

if ($Verify) {
    $failures = [System.Collections.Generic.List[string]]::new()
    try {
        $manifest = Get-Content -LiteralPath $manifestPath -Raw | ConvertFrom-Json
        $manifestAssets = @($manifest.assets)
        if ($manifestAssets.Count -ne $assetRecords.Count) {
            $failures.Add(('manifest lists {0} asset(s), rendered {1}' -f $manifestAssets.Count, $assetRecords.Count))
        }
        $byKey = @{}
        foreach ($asset in $manifestAssets) {
            $byKey[('{0}|{1}|{2}' -f $asset.slug, $asset.size, $asset.palette)] = $asset
        }

        $identical = 0
        foreach ($record in $assetRecords) {
            $name = '{0}-{1}-{2}.png' -f $record['slug'], $record['palette'], $record['size']
            $committedPath = Join-Path $committedDirectory $name
            if (-not (Test-Path -LiteralPath $committedPath)) {
                $failures.Add("$name is not committed")
                continue
            }
            $committedHash = (Get-FileHash -LiteralPath $committedPath -Algorithm SHA256).Hash.ToLowerInvariant()
            if ($committedHash -ne $record['sha256']) {
                $failures.Add("$name differs from the committed PNG")
                continue
            }
            $key = '{0}|{1}|{2}' -f $record['slug'], $record['size'], $record['palette']
            if (-not $byKey.ContainsKey($key)) {
                $failures.Add("$name has no manifest entry")
                continue
            }
            if ($byKey[$key].sha256.ToLowerInvariant() -ne $record['sha256']) {
                $failures.Add("$name differs from its manifest hash")
                continue
            }
            $identical++
        }
    }
    finally {
        Remove-Item -LiteralPath $ResourceDirectory -Recurse -Force -ErrorAction SilentlyContinue
    }

    if ($failures.Count -gt 0) {
        Write-Error ("verify: {0} asset(s) are not byte-identical:`n  - {1}" -f $failures.Count, ($failures -join "`n  - "))
        exit 1
    }

    Write-Host ('verify: {0}/{0} byte-identical' -f $identical)
    exit 0
}

$manifest = [ordered]@{
    version          = 4
    channelTolerance = 12
    contrastFloor    = 3.0
    surfaceBands     = [ordered]@{
        light    = @('#FFFFFF', '#F3F2F1')
        dark     = @('#333333', '#000000')
        darkgray = @('#333333', '#2B2B2B')
    }
    assets           = @($assetRecords)
}
Set-Content -LiteralPath $manifestPath -Value ($manifest | ConvertTo-Json -Depth 5) -Encoding utf8NoBOM
Write-Host ('wrote {0}' -f (Split-Path -Leaf $manifestPath))

# The C# catalogue is emitted from the SAME tables that drew the PNGs, so a glyph
# cannot exist in one and not the other. scripts/check-ribbon-glyphs.ps1 re-derives
# this file from the ribbon and fails if the two disagree.
$cataloguePath = Join-Path (Split-Path -Parent $ResourceDirectory) 'RibbonGlyphCatalog.g.cs'

$stateConstants = @(
    '    /// <summary>The tick shown on a column row whose column is visible.</summary>'
    '    internal const string ColumnVisible = "column-visible";'
    ''
    '    /// <summary>The dash shown on a column row whose column is hidden.</summary>'
    '    internal const string ColumnHidden = "column-hidden";'
    ''
    '    /// <summary>The closed padlock shown while the cells are locked.</summary>'
    '    internal const string CellLockClosed = "cell-lock-closed";'
    ''
    '    /// <summary>The open padlock shown while the cells are unlocked.</summary>'
    '    internal const string CellLockOpen = "cell-lock-open";'
    ''
    '    /// <summary>The closed padlock shown while the chart shapes are locked.</summary>'
    '    internal const string ChartLockClosed = "chart-lock-closed";'
    ''
    '    /// <summary>The open padlock shown while the chart shapes are unlocked.</summary>'
    '    internal const string ChartLockOpen = "chart-lock-open";'
)

$builder = [System.Collections.Generic.List[string]]::new()
$builder.Add('// <auto-generated>')
$builder.Add('//     Generated by scripts/gen-ribbon-glyphs.ps1 from the Lucide geometry table.')
$builder.Add('//     Do not edit by hand: edit the script and rerun it.')
$builder.Add('// </auto-generated>')
$builder.Add('#nullable enable')
$builder.Add('')
$builder.Add('using System;')
$builder.Add('using System.Collections.Generic;')
$builder.Add('')
$builder.Add('namespace GanttCreator.AddIn;')
$builder.Add('')
$builder.Add('/// <summary>')
$builder.Add('/// The control-to-glyph table, projected from the same source that draws the PNGs.')
$builder.Add('/// </summary>')
$builder.Add('/// <remarks>')
$builder.Add('/// <para>')
$builder.Add('/// <b>One table, two projections.</b> The generator emits the PNG assets and this file')
$builder.Add('/// from the same declarations, so a control cannot carry a glyph the assets do not')
$builder.Add('/// contain. <c>scripts/check-ribbon-glyphs.ps1</c> re-derives the mapping from the')
$builder.Add('/// shipped ribbon and fails when the two disagree.')
$builder.Add('/// </para>')
$builder.Add('/// <para>')
$builder.Add('/// <b>Sizes are declared, not inferred.</b> A menu row is a normal-height row, so it')
$builder.Add('/// asks for 16 px; a large control asks for 32 px. The callback cannot know which it')
$builder.Add('/// is answering, so the table says so once.')
$builder.Add('/// </para>')
$builder.Add('/// </remarks>')
$builder.Add('internal static class RibbonGlyphCatalog')
$builder.Add('{')
foreach ($line in $stateConstants) {
    $builder.Add($line)
}
$builder.Add('')
$builder.Add('    /// <summary>The glyph of one control: the asset slug and the pixel size to serve.</summary>')
$builder.Add('    internal readonly struct Entry')
$builder.Add('    {')
$builder.Add('        /// <summary>Creates an entry.</summary>')
$builder.Add('        /// <param name="glyph">The asset slug, without palette or size.</param>')
$builder.Add('        /// <param name="size">The pixel size to serve: 16 or 32.</param>')
$builder.Add('        internal Entry(string glyph, int size)')
$builder.Add('        {')
$builder.Add('            Glyph = glyph;')
$builder.Add('            Size = size;')
$builder.Add('        }')
$builder.Add('')
$builder.Add('        /// <summary>Gets the asset slug.</summary>')
$builder.Add('        internal string Glyph { get; }')
$builder.Add('')
$builder.Add('        /// <summary>Gets the pixel size to serve.</summary>')
$builder.Add('        internal int Size { get; }')
$builder.Add('    }')
$builder.Add('')
$builder.Add('    private static readonly Dictionary<string, Entry> _controls = new(StringComparer.Ordinal)')
$builder.Add('    {')
foreach ($id in $controlGlyphs.Keys) {
    $entry = $controlGlyphs[$id]
    $builder.Add(('        ["{0}"] = new Entry("{1}", {2}),' -f $id, $entry.Glyph, $entry.Size))
}
$builder.Add('    };')
$builder.Add('')
$builder.Add('    /// <summary>Gets every mapped control, keyed by its RibbonX id.</summary>')
$builder.Add('    internal static IReadOnlyDictionary<string, Entry> Controls => _controls;')
$builder.Add('')
$builder.Add('    /// <summary>Resolves one control id to its glyph, never throwing.</summary>')
$builder.Add('    /// <param name="controlId">The RibbonX control id, or null.</param>')
$builder.Add('    /// <param name="entry">The resolved entry when the id is mapped.</param>')
$builder.Add('    /// <returns>True when the id is mapped; false otherwise.</returns>')
$builder.Add('    internal static bool TryGet(string? controlId, out Entry entry)')
$builder.Add('    {')
$builder.Add('        if (controlId is not null && _controls.TryGetValue(controlId, out Entry found))')
$builder.Add('        {')
$builder.Add('            entry = found;')
$builder.Add('            return true;')
$builder.Add('        }')
$builder.Add('')
$builder.Add('        entry = default;')
$builder.Add('        return false;')
$builder.Add('    }')
$builder.Add('}')

Set-Content -LiteralPath $cataloguePath -Value $builder -Encoding utf8NoBOM
Write-Host ('wrote {0}' -f (Split-Path -Leaf $cataloguePath))

Write-Host ('{0} glyph image(s) written to {1}' -f $written, $ResourceDirectory)
