# ADR-0083 — Ribbon glyphs carry at most one declared accent on a neutral mass, under a 3.0 contrast floor

- **Status**: Accepted
- **Date**: 2026-12-09
- **Work item**: R5.29 (`docs/work-items/R5.29-ribbon-icon-colour-refinement.md`)
- **Amends**: ADR-0063, decision **D1** only. ADR-0063 D2-D7 stand unchanged, including D7 (the chart palette stays theme-independent).

## Context

ADR-0063 D1 said: "Neutral values only, no accent colour, so a glyph never competes with an
Office accent or a chart token." It was accepted when the ribbon was being moved off
`imageMso`, and at the time it described the shipped neutral stroke set.

The owner's ruling of 2026-12-09 reverses that sentence for the product glyphs, in his words:

> "grey or dark drey/black for the general primary sections of the icons and primary colours on
> the secondary sections of the icons that have secondary sections. and then have refresh as one
> solid green, remove as a red."

The ruling is recorded in Revision 5 of the icon refinement plan
(`plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md`) and closed by Revision 6. A future reader must
not conclude from ADR-0063 that the shipped accent set is forbidden, so the reversal is recorded
as its own ADR rather than an in-place rewrite; this is the repository's convention for a
reversal (ADR-0041 amends ADR-0040 D2, ADR-0042 amends ADR-0008 D3).

## Decision

**D1 — Three palettes, two sizes, one geometry, one declared accent.** Every glyph is Lucide
geometry on its native 24 × 24 view box, stroke width 2, round caps and joins, rasterised at
16 px and 32 px in a `light`, a `dark` and a `darkgray` palette. A glyph's primary mass is
neutral: `#1F1F1F` on light, `#F2F2F2` on dark (Black), and `#D0D0D0` (`neutral-mid`) on
darkgray (Dark Gray). At most one declared accent may be chromatic, drawn only on declared
secondary geometry items, chosen from the closed set `{kroll-blue #14487F, sky-blue #4C9FC8,
forest-green #215732, forest-green-lift #46B56A, punch #D95C52}` and matching the palette; on
darkgray the accent is the dark member (`sky-blue`, `forest-green-lift`) and `punch` serves all
three. The 14 system glyphs carry no accent; `refresh-chart` and `remove` are the only two
solid-chromatic glyphs. Basis and authority: the owner ruling of 2026-12-09 recorded in R5 —
"grey or dark grey/black for the general primary sections ... primary colours on the secondary
sections ... refresh as one solid green, remove as a red" — and the owner's feedback of
2026-12-09 recorded in Revision 7 of the plan: "On the grey theme, white is not the best
contrast for it, review an alternative. the black and white theme look good and can stay as it".
ADR-0063 D2-D7 stand unchanged.

**D2 — The contrast floor is 3.0 against a declared surface band.** The generated manifest
declares `contrastFloor: 3.0` and a `surfaceBands` entry per palette (`light`:
`#FFFFFF`-`#F3F2F1`; `dark`: `#333333`-`#000000`; `darkgray`: `#333333`-`#2B2B2B`). The gate
measures every declared ink, per asset, against both endpoints of that asset's own palette band
and requires the minimum to clear the floor; it claims nothing about a surface outside the band.
The endpoints are an **Office-version assumption** the live gate records per theme (Colorful,
White, Light Gray, Dark Gray, Black); they are not a sampled measurement and no Office
documentation is cited for them. If a sampled surface falls outside a band, the band endpoint
moves to the measured hex, the gate is re-run, and any ink that then fails is corrected before
the commit is declared done. The red role `#D95C52` clears 3.0 at any light surface at or above
approximately `#E6E6E6`; a darker surface requires a darker red and an amendment of this ADR,
never a lower floor.

**Amendment — 2026-12-09 (Revision 7, grey theme neutral).** The owner reviewed the shipped
implementation and ruled that the Dark Gray theme's near-white glyphs were the wrong contrast
for that surface, while Black and White were to stay as they were. `#F2F2F2` was inherited by
Dark Gray because the resolver had only two palettes; under this amendment it remains Black's
neutral only. Dark Gray receives `neutral-mid #D0D0D0`, which measures 8.19 against `#333333`,
13.61 against `#000000` and 17.4 L* from `forest-green-lift` (the 15 L* floor requires at least
L* 81.05; `#C8C8C8` fails at 14.6). The third palette has a surface job, not a state job, so
R5.1's "the count is two" is superseded in part. The resolver routes only `UI Theme = 3` to
`darkgray`; an unreadable value, `UI Theme = 6` and an unknown value still fall through to the
Windows theme and never reach the new palette.

**D3 — The neutral system set and the two-solid allowlist are closed and exact.** The 14 system
slugs (`column-visible`, `column-hidden`, `cell-lock-closed`, `cell-lock-open`,
`chart-lock-closed`, `chart-lock-open`, `warnings`, `promote`, `demote`, `move-up`, `move-down`,
`expand-all`, `collapse-all`, `calendar`) are single neutral at 16 px, each with a reason naming
the geometry that carries its state. `refresh-chart` and `remove` are the only solid-chromatic
glyphs. Both allowlists are exact-set tested in both directions, so a fifteenth system glyph or a
third solid fails the build rather than shipping unclassified.

## Consequences

- The R5.29 recolour changed 86 of the then-committed 114 PNGs; the 28 byte-identical files
  were the 14 system slugs in both palettes, which is the proof that the neutral pair and the
  single-stroke draw were not perturbed. Under Revision 7 the `darkgray` palette adds 57 files
  (114 -> 171): the earlier 114 remain byte-identical, including Black's `#F2F2F2`, and
  `gen-ribbon-glyphs.ps1 -Verify` reports `171/171 byte-identical`.
- The gate enforces the role vocabulary, the 0/1 accent array, the closed accent set and palette
  membership, the neutral primary mass, the 3.0 floor, the 15 L* ink separation, the system
  reasons and both exact allowlists, each with a failing-input self-test in the same script.
- Kroll Green `#43B049`, Lime `#C4D600` and Punch `#E2665C` are retired; Forest Green and its
  dark lift are the affirmative hue, and the darker Punch red is the destructive/critical hue on
  both palettes.
- ADR-0063 D7 is untouched: the ribbon palette is chrome, is never written to
  `_GanttCreatorConfig`, and never enters the scene or the chart tokens.
- The live gate remains owed on a human host: five-theme surface samples, the theme menu at zero,
  one and twenty styles, and a light/dark eye check that `refresh-chart` reads as one green and
  `remove` as one red.

## Alternatives considered

- **Keep neutral-only.** Rejected: it contradicts the owner's ruling and leaves the product faces
  without the declared secondary colour he asked for.
- **Keep the 2.9 floor calibrated just below Punch 2.99.** Rejected: a threshold defined as
  "just below the value I want to admit" is a waiver, not an engineering rule; the darker red
  removes the need for one.
- **A single chromatic hex per hue across both palettes.** Rejected: `#215732` measures 1.49
  against the dark band and `#14487F` 1.36, so one hex cannot clear the floor on both themes.
