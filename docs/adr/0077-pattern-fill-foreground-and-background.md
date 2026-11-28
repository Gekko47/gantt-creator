# ADR-0077 — A pattern fill has a foreground and a background colour

- **Status:** Accepted (owner ruling 2026-11-28)
- **Related:** entity guide §18, §20 and the shared colour-token table; ADR-0007 D7 (config-sheet catalogue); ADR-0029 D6 (no migration); R8.3 (raster hatch); R8.8 (PNG export)
- **Supersedes:** the earlier ADR-0077 draft that forced a hatched scene shape's fill to white. That draft is withdrawn; it collapsed the two colours into one and changed the theme value, which the owner rejected.

## Context

The add-in modelled a fill as one colour, `FillColour`. Excel's native pattern fill exposes
two colours, `ForeColor` (the pattern lines) and `BackColor` (the pattern background), and
the raster renderer had to invent a background. The PNG export therefore drew procurement
bars as a solid block while the live chart drew a white background with a visible hatch.

Owner ruling (2026-11-28): a solid fill has one colour; a pattern fill has a foreground and a
background. The theme options must expose both, and procurement bars must offer both. The
pattern foreground is the fill colour.

## Decision

- **D1 — Foreground and solid share `FillColour`.** For a hatched style, `FillColour` is the
  hatch (pattern foreground) colour. For a solid style it is the single fill. This keeps the
  existing token and the owner's "pattern is the fill colour" ruling.
- **D2 — A new stored style property is the pattern background.** `HatchBackgroundColour`
  (`#RRGGBB` or empty) is the pattern background. Empty means no explicit background. The
  three procurement presets default it to white (`#FFFFFF`). A solid style ignores it.
- **D3 — Workbook schema moves to 31.** `tblGanttStyles` gains `HatchBackgroundColour`
  appended after the last column, so no existing column index moves. `CurrentSchemaVersion`
  goes 30 to 31, and the catalogue hash moves with the preset values. There is no migration
  (ADR-0029 D6): an existing workbook reports a mismatch and is repaired or re-initialised.
- **D4 — Scope is per-style for this change.** Built-in presets (procurement) and custom
  styles expose foreground and background. A per-row override would add `tblGanttData`
  columns, ribbon colour controls and validator capability changes; it is deferred and would
  be its own schema ADR.
- **D5 — Office maps both colours by role.** A hatched fill writes pattern foreground from
  `FillColour` and background from `HatchBackgroundColour`; a resolved background is written
  to `BackColor` explicitly, and an empty one leaves the host default. A solid fill is
  unchanged.
- **D6 — The raster paints background then hatch.** The scene carries both colours; the
  renderer fills the shape's area with the background and draws the hatch lines in the
  foreground. No renderer chooses a colour.
- **D7 — The Theme dialog exposes both.** The Entity styles tab and the Custom styles tab
  each gain a Background colour beside the existing Fill, and the Background row is enabled
  only when a hatch pattern is chosen. For a hatched style the Fill row is the foreground.

## Consequences

- A procurement bar renders as `ForeColor` hatch lines over a `BackColor` background in
  Excel and in the PNG, from one scene value.
- Existing workbooks must be repaired once (Fix) or re-initialised; this is the documented
  no-migration path, not a silent change.
- The theme model gains one colour; the catalogue hash and schema version move.
- A custom style can choose any foreground/background pair; the procurement defaults are the
  family fill over white.
- Per-row foreground/background is not expressible yet.

## Alternatives rejected

- **One fill colour with a forced white background (the withdrawn draft).** It cannot express
  a non-white pattern background, and it changed the theme value the owner wanted kept.
- **Hatch drawn from `StrokeColour`.** The owner requires the pattern to be the fill colour.
- **A per-row override in the same change.** It widens the schema to `tblGanttData` and the
  ribbon; deferred to keep this change reviewable.
