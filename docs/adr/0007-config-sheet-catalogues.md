# ADR-0007 — Configuration-sheet catalogues: tables, settings home, and catalogue hash

- **Status**: Accepted; title/period-key portions superseded by [ADR-0014](0014-frame-band-settings.md)
- **Date**: 2026-09-21
- **Context**: Work item R2.7 must materialise the complete first-release
  catalogue on `_GanttCreatorConfig` before Phase 3 reads it
  (roadmap Phase 2 note). Three open questions required human approval
  (manifest decision D-G1): the storage format, the exact table set, and
  the home for the settings catalogue (the architecture contract listed
  `tblGanttTypes`, `tblGanttStyles`, `tblGanttMetrics`, `tblGanttConfig`,
  and the `GanttCreator.TypeOptions` name, but no settings table). The
  architecture allows "single JSON or table block"; the roadmap requires
  settling table names before the first write.
- **Decision** (human-approved 2026-09-21):
  - **D1 — Excel Tables, not JSON.** Each catalogue is a `ListObject` on
    `_GanttCreatorConfig`. Rationale: R2.9's in-cell `Type` dropdown needs
    `GanttCreator.TypeOptions` to refer to a materialised cell range (a
    defined name cannot refer to a JSON string), the architecture contract
    already names the tables, and tables stay inspectable and repairable
    without the add-in (R2.10). The recorded trade-off: tables cost a
    larger COM surface and a wider corruption-detection surface than one
    JSON cell, paid for with the catalogue hash, typed reader refusals,
    and the D4 regeneration policy; JSON additionally caps at 32,767
    characters per cell.
  - **D2 — Table set (5 tables + the later defined name).** `tblGanttTypes`
    (16 rows projected from `EntityTypeCatalog.Entries`),
    `tblGanttStyles` (built-in presets, one per non-empty
    `DefaultStyleKey` — 15 of 16; user customs appended only by R5.10),
    `tblGanttMetrics` (23 rows), `tblGanttSettings` (11 rows), and
    `tblGanttConfig` (schema version, catalogue hash, workbook ID,
    add-in version last used). `GanttCreator.TypeOptions` is defined at
    R2.9 against `tblGanttTypes`. The architecture contract's separate
    `tblGanttLabelPositions` table is deferred: v1 carries the valid label
    choices per entity in the `tblGanttTypes.AllowedLabelPositions`
    column, which is the same grouping the entity guide requires.
  - **D3 — Settings storage: `tblGanttSettings`.** A key/value table
    (`SettingKey`, `SettingValue`; text values), keeping `tblGanttConfig`
    purely add-in metadata. The architecture "VeryHidden configuration
    worksheet contract" table is amended in the same change. Approved
    first-release keys: `ChartTitle` (blank allowed), `ShowTitle` (`TRUE`),
    `TimeScale` (`Month`), `LegendPosition` (`Right`), `ExportIncludeDataPanel`
    (`TRUE`), `ExportIncludeLegend` (`TRUE`), `PlotStartMode` (`DataRange`),
    `PlotFinishMode` (`DataRange`), `AlternateBanding` (`TRUE`),
    `ShowMinorGrid` (`TRUE`), `ShowMajorGrid` (`TRUE`).
    `PlotStartMode`/`PlotFinishMode`/`TimeScale` value enums are fixed by
    R3.3/R5.1; until then the stored text is the default only.
  - **D3 amendment (2026-11-23, schema version 28).** Phase 8's PNG-export
    revision adds two approved keys: `PngExportTarget` (`clipboard` | `file`,
    default `clipboard`) and `LastPngExportFolder` (blank; the folder the last
    successful PNG file export wrote to). Both are written by the export
    command and its split-button target toggle through the existing
    `WriteSettings` path. Per D4 the settings table still regenerates to
    exactly the approved key set, so a version-27 workbook reports a
    catalogue-hash mismatch and the remedy is **Repair**, which preserves
    present values and appends the two defaults. The settings table now
    reaches row 100, so `tblGanttConfig`'s anchor moves from `A100` to
    `A102` to keep the blank buffer row the extent invariant requires.
    `PngExportTarget` is validated against its closed two-value set (a bad
    value is refused, never defaulted behind the user's back);
    `LastPngExportFolder` accepts any text and the consumer falls back to the
    workbook's folder when it names no existing directory.
  - **D4 — Regeneration policy.** The writer never destroys user content:
    `tblGanttTypes` and `tblGanttMetrics` regenerate only from the
    code-owned catalogues; `tblGanttStyles` regenerates built-in keys and
    preserves non-built-in rows; `tblGanttSettings` preserves present
    values and adds missing keys. Settings are written by approved dialogs
    only; R2.7 writes defaults when a key is absent and never overwrites a
    present value. The settings table always regenerates to exactly the
    approved key set: an unapproved key is not carried forward, because
    the reader validates the exact key set (D3) and preserving one would
    leave the workbook unreadable after every regeneration. Dialog-authored
    keys therefore require a schema-version and catalogue-hash decision
    (D5/D6) owned by the settings-dialog work item, not a silent row.
  - **D4a — In-place catalogue rewrite (R5.24, 2026-11-28).** `WriteSettings`
    and `WriteTheme` rewrite a contract table in place when the live table
    already matches its approved shape: the contract anchor, the approved
    headers in order, and exactly one row per contract row. `WriteSettings`
    covers `tblGanttSettings`; `WriteTheme` covers `tblGanttStyles`,
    `tblGanttMetrics`, `tblGanttSettings` and `tblGanttConfig`. Anything else —
    an absent table, a moved anchor, an edited header, or a row-count change
    such as a newly created custom style — regenerates by delete-and-recreate
    as before. Both paths write the same payload, preserve present values and
    keep D4's exact approved key set, so the observable contract is unchanged;
    the settings Value column is formatted as Text before the body is written,
    and the header row is never written. The in-place path exists because
    deleting and re-adding a `ListObject` perturbs the host's selection
    context, and a full ribbon rebuild after such a write activates Excel's
    contextual Table Design tab ([ADR-0058](0058-ribbon-tab-context-and-active-sheet-gating.md)
    amendment). A refused in-place write still rolls back from the pre-write
    snapshot through the same delete-and-recreate restore, so the
    no-mutation guarantee is unchanged.
  - **D4a amendment — the per-chart override table (R11.3f, 2026-12-01).**
    `WriteChartSettings` follows the same rule for
    `tblGanttChartSettings`, with one extension that table needs: its height
    follows how many settings a chart overrides (ADR-0078 D7), so a **growing**
    row set resizes the live table instead of regenerating it. Without that,
    every plot-date and size edit on a duplicated chart deleted and re-added
    the table — the refocus this decision exists to prevent — and because the
    write replaced that chart's whole row set, each edit also dropped the
    other keys the chart had overridden. The write now updates only the keys it
    names (D4's rule, applied per chart), an **empty** map still means "this
    chart has no overrides" (the orphan pruner's and the duplicate
    preparation's shape), and a shrinking row set keeps the
    delete-and-recreate path because only that path clears the vacated cells.
  - **D5 — Schema version stays 1.** v1 never shipped config tables;
    materialising them completes v1's definition. Future catalogue changes
    bump `GanttSchemaVersion.CurrentSchemaVersion` per its remarks.
  - **D6 — Catalogue hash.** `tblGanttConfig` stores a SHA-256 (lowercase
    hex, 64 chars) over a canonical, culture-invariant serialisation of
    the code-owned catalogue definitions (types, styles, metrics, colours,
    typography, settings, schema version), computed by Core
    (`GanttCatalogues.ComputeCatalogueHash()`); never over raw worksheet
    text. Doubles serialise with the round-trip `"R"` format in invariant
    culture; rows join with `|`; tables emit as
    `table|col,col|value|value` lines in contract order.
  - **D7 — Table geometry and `tblGanttStyles` column layout.** Tables are
    anchored at fixed cells on `_GanttCreatorConfig` (deterministic,
    gap-separated, documented in `GanttCatalogues`):
    `tblGanttTypes` at `A1`, `tblGanttStyles` at `A20`, `tblGanttMetrics`
    at `A40`, `tblGanttSettings` at `A70`, `tblGanttConfig` at `A90`.
    `tblGanttStyles` columns: `StyleKey`, `DisplayName`, `FillColour`,
    `StrokeColour`, `HatchPattern` (`None`, `ForwardDiagonal`,
    `BackwardDiagonal`, `Cross`), `HatchPitchPt`, `HatchLinePt`,
    `TextColour`, `StandardOutlinePt`, `ActivityHeightPt`,
    `MilestoneSizePt`, `DefaultLabelPosition`, `AllowedLabelPositions`, `ColourCapability`. **ADR-0009 (2026-09-23) defines the final 14-column `tblGanttStyles` layout so Custom Activity and R3 style resolution have explicit named-style capabilities.** `tblGanttTypes` columns: `TypeName`, `DisplayName`,
    `Kind`, `DateMode`, `DefaultStyleKey`, `ColourCapability`,
    `RequiresStyleKey`, `AllowedLabelPositions` (space-joined).
    `tblGanttMetrics` columns: `MetricName`, `DefaultValue`, `Minimum`,
    `Maximum`. `tblGanttConfig` columns: `ConfigKey`, `ConfigValue`.
  - **D8 — Visible-table appearance (human-approved plan amendment,
    2026-09-21).** Initialise also sets the visible `tblGanttData`
    appearance: `ListObject.ShowAutoFilter = false` and
    `ListObject.ShowTableStyleRowStripes`/`ShowTableStyleColumnStripes`
    `= false`. These are direct boolean properties of `ListObject` in the
    installed PIA (verified by reflection against
    `ExcelDna.Interop` 16.0.0 — no separate `TableStyleInfo` member
    exists there). Banding is neutralised by flipping flags, never by
    assigning a built-in style by name (built-in style names are
    localised; an English name can fail on non-English installs). The
    Table Design contextual ribbon tab itself is Excel shell behaviour
    and is out of scope.
- **Consequences**: Phase 3 (R3.3/R3.9) reads stable table names.
  R2.10's repair contract regenerates through the same writer, so the D4
  guarantees are proven once. The wider per-cell corruption surface is
  detected by typed reader refusals and the stored hash. The catalogue
  enumeration remains owned by the entity guide; any token change is a
  guide change plus a schema-version decision.
- **Alternatives considered**: one JSON document in a single cell
  (rejected — no cell range for the R2.9 defined name, 32,767-character
  cap, not inspectable without the add-in); settings rows inside
  `tblGanttConfig` (rejected — mixes user-mutable values with add-in
  metadata and complicates the R2.10 repair contract).
