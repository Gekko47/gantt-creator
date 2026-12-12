# Gantt visual entity guide — revision 12

> **Revision 12 (2026-10-10) makes period-label visibility measured-fit, so `MM` shows where `MMM` does not.**
>
> **§6 (period header band) only.** A period label is now shown only when its interval is **at least as wide as the label measures** at the shared text seam — the same 8pt seam the chart title already uses. This replaces the fixed `MinimumHeaderLabelWidthPt` floor **for the period band only**; the **year** band keeps the floor, because a year interval always spans the whole plot. The consequence the owner asked for: `MM` (`01`) measures shorter than `MMM` (`Jan`), so it survives on **narrower intervals** — on a cramped plot `MM` renders month headers where `MMM` suppresses them.
>
> **The band stays uniform — there is still no substitution.** This is measured-**fit**, not the reverted MMM→MM ladder (revision 11's first draft, ADR-0039): the format is still one scene-wide choice emitted verbatim, so every *shown* label carries the same form. Only the **show/hide** decision now varies per interval, and it varies by the same rule for all of them. A period whose measurement is unavailable falls back to the fixed floor, so a missing seam can neither open nor close the gate.
>
> **One residual, recorded not hidden.** The shared seam measures at **8pt** while the period header renders at **9pt** (no pinned family, like the `Title` style at 12pt). This is the identical approximation the title ellipsis already ships with — one seam for all text, not a second font-size authority — so B inherits that residual rather than introducing a new one; it is strictly tighter than the title's own 12pt-vs-8pt gap. A borderline label could clip by roughly the 8→9pt ratio; closing that exactly means measuring the period header at its own render size, a deliberate follow-up. **No geometry, style, z-layer, label position, metric token, catalogue, or scene-member change.**
>
> **Revision 11 (2026-10-09) makes the Month period-label format the user's explicit choice.**
>
> **§6 (period header band) only.** The Month scale exposes **both** of its permitted `PeriodLabelFormat` values — `MM` (`01`) and `MMM` (`Jan`) — as two rows of the **Plot Time Scale dropdown itself** (`Month (MM)`, `Month (MMM)`, `Quarter`, `Week`), and the selected form is emitted **verbatim** by every visible interval, so the band is uniform. There is **no automatic step-down**: an interval at or above `MinimumHeaderLabelWidthPt` carries the selected form, an interval below it is suppressed by the existing rule, and a selected `MMM` that does not fit clips with the existing engine behaviour — the host's job, exactly as before. One control selects the scale **and** the form, so there is nothing to grey out and no second surface to keep in step: every row the dropdown offers is a pair the config reader accepts.
>
> **This revision replaces an earlier one that was reverted before merge.** Revision 11 as first drafted (2026-10-09, ADR-0039) had added a width-driven `MMM → MM` step-down inside the scene builder. The owner rejected it on review for two reasons, and both are worth keeping: a per-interval ladder makes the band **non-uniform** — some months at `MMM`, some at `MM` — and it is **effectively unobservable in live use**, because a three-character month at the 8pt measuring seam measures narrower than the 18pt `MinimumHeaderLabelWidthPt` suppression floor, so the step-down window is empty and any interval wide enough to escape suppression already fits `MMM`. The scene-model code was reverted in full; only the surface and the §6 wording remain. **No geometry, style, z-layer, label position, metric token, or scene member changes in this revision, and none changed in the reverted draft either** — the label text was the only thing at stake, and it is now the user's to set.

> **Revision 10 (2026-10-03) adds a reserved anchor row below the body so the plot's BOTTOM stretches.**
>
> (1) **The metric-token table and §7:** a new `ChartAnchorRowHeightPt` (default **0.25**, range 0–4) names the height of a new **reserved anchor row** immediately below the last body row. The bands, vertical grid lines and delineators paint *through* it, so their bottom cell anchor resolves below the row every insert targets and they **stretch** rather than slide when a row is added. `ChartPaddingRowHeightPt` reduces **6 → 5.75**, so the reserved strip below the body is still exactly **6pt** — the same margin it reserved as a single row (ADR-0038 D1/D4). The metric count moves 23 → 24 and the workbook schema version 11 → 12 (no migration; ADR-0029 D6 — the remedy is Initialise, which is also what reserves the anchor row).
>
> (2) **§7, §24 and both equivalence tables:** a new `line chart:plot-closing` at `ZLayer.Frame` closes the stacks at the data boundary, alongside the plot's own bottom edge `line chart:plot:bottom` added the same day. The closing line is **not** `chart:frame:bottom`, which still closes the chart at the bottom of its padding row — **two lines is the intent**, and collapsing them would shrink the chart's bottom margin from 5.75pt to 0.75pt and break ADR-0031 D2. A delineator's line now ends at that same boundary; its **label corners still resolve against `PlotBounds`**. A composition with **no anchor row has no overhang and therefore no closing line**: its plot is closed by `chart:plot:bottom` alone (owner report 2026-11-19, when the editable copy lost that edge).
>
> (3) **The top and bottom fixes are deliberately ASYMMETRIC, and this is the finding worth keeping.** ADR-0037 fixed the top by lifting it a sub-row amount *into* the header row. The bottom cannot be solved that way at all: every row insert targets one row past the body, so the bottom edge needs a cell anchor strictly *below* that point, and **no overlap can create the row an edge anchors into** — hence a reserved row. A future change that "symmetrises" the two edges re-breaks the bottom.
>
> (4) **Revision 10b (2026-10-04) extends ADR-0037's lift to the DELINEATOR**, the one plot-spanning shape ADR-0037 had left on the header/body boundary. A live report — "the delimiter does not lock to the top" — was confirmed by probe: unlifted, a top insert gave `TopDelta +15.75` with `HeightDelta 0` (it **slid**, anchor D2 → D3) while the bands beside it stretched; lifted 0.5pt, `TopDelta 0` with `HeightDelta +15.75`, anchor holding at D1. §24 and the delineator row of the equivalence table are updated. **The two ends stay INDEPENDENT**: the top lift is unconditional, the bottom extension is not, so configuring `ChartAnchorRowHeightPt` to `0` removes the overhang without reintroducing the slide. Label corners still resolve against `PlotBounds`, so neither end drags a corner label with it.
>
> **Zero is the exact prior geometry.** `ChartAnchorRowHeightPt = 0` removes the overhang **and** the closing line together; they switch off as a package, never half of one. The chart **background** is unaffected at both edges — it spans the whole chart, so its top and bottom already sit outside the body.

> **Revision 9 (2026-10-02) retires the external label-width cap and reserves the chart's bottom margin.**
>
> (1) **§22 and the metric-token table:** `MaximumExternalLabelWidthPt` is **retired**. A label's width is now bounded **only by the free space beside its shape**, per the product owner's ruling that a label should not have a length limit of its own — only the space available should limit it. The space-based rules are **unchanged**: a cascade candidate that cannot hold the full text is still refused so the cascade continues, the ADR-0015 widest-gap fallback still truncates with `…` to the gap it measured, and a gap too small for even `…` still suppresses the label with exactly one warning. The token is **retired rather than raised**, because raising the ceiling would leave the identical defect at a larger width. The metric count moves 23 → 22 and the workbook schema version moves 9 → 10 (no migration; ADR-0029 D6 — the remedy is Initialise).
>
> (2) **§3 and the sheet layout:** the chart's bottom margin becomes a **reserved worksheet row** rather than an arithmetic index into rows the add-in does not own (ADR-0035 D2). Version 9 *named* the row below the last activity row as the bottom padding but never reserved it, so it was an ordinary user row that the row-height normaliser resized to 6pt and the panel measurement read as the chart's margin. Both now resolve it from the body's **measured** span and **refuse** rather than write to a row they cannot verify. Nothing in §3's geometry rules changes; what changes is that the margin row is now owned. **Revision 10 adds a second reserved row beneath it** — the anchor row — so the padding row the add-in writes to is now two rows below the body (ADR-0038 D1/D6). Both are resolved and verified independently, each with its own refusal reason.
>
> No other section, token value, z-layer, label position, or geometry rule changes in this revision.

> Created 2 September 2026 under a new filename. **Revision 8 (2026-09-29) records the pre-R4.9 product decisions**, taken from the two tracked input documents [`GanttCreator_R3_R4_Architecture_Roadmap_Review_REV5.md`](GanttCreator_R3_R4_Architecture_Roadmap_Review_REV5.md) and [`GanttCreator_Revised_Implementation_Plan_REV6.md`](GanttCreator_Revised_Implementation_Plan_REV6.md) and resolved by the product owner in [`PRE-R4.9-DECISION-REGISTER.md`](PRE-R4.9-DECISION-REGISTER.md). **Three sections change, and all three reverse something this guide previously stated.** (1) **§9 Lane and the metric-token table:** `LaneHeightPt` is replaced by `GanttRowHeightPt`, and live lane auto-growth is removed. A lane-owning row's lane Top/Height/Bottom are now the measured worksheet row bounds, because a projected child must render on its parent's lane and a lane that grows disagrees with the row it sits in. The former `laneHeight = max(LaneHeightPt, contentHeight)` rule and its "the lane grows" sentence are deleted, not relaxed. (2) **§16 Critical interval, the metric-token table, and both equivalence tables:** the bar becomes a **filled rectangle** of **half the predetermined `ActivityHeightPt`**, vertically centred on its own visual slot, filled with a new `CriticalFill` token carrying `#FF0000`; `CriticalLinePt` is retired with no replacement. **Its geometry is independent of the parent** (owner ruling 2026-09-30): horizontal bounds come from its own Start and Finish like any other activity, so it may be shorter than, equal to, or longer than its parent, and it is clipped only to the plot. The parent governs lane membership and nothing else. **The revision-6 rule that "the scene rect is not the host object" and every renderer draws a line is reversed** — it was never implemented by any renderer (`SceneShapeRenderer` has no critical branch, and the PowerPoint and raster renderers do not exist). **CORRECTION, recorded 2026-09-30: this header previously stated that "the committed golden carries no critical primitive at all". That was FALSE.** The snapshot did carry one, and a second was added when the parent clip was removed, because the fixture's second interval had previously been *deleted* for falling outside its parent. Any earlier reasoning that relied on the golden being critical-free was unsound — the snapshot was the evidence the drift existed, not that it was harmless. The rect is now the host object. (3) **§22 Candidate geometry:** `Above` and `Below` are **removed**; the delineator corners and splitter positions are retained. **ADR-0015 is amended, not superseded**: its widest-gap truncation and nothing-to-place outcomes are unchanged and reused as built. The four delineator corners stay because §24 depends on them. **No other section, token value, z-layer, or geometry rule changes in this revision**, and no scene member is added or removed. The per-entity **field** table's critical row is re-transcribed from *Style stroke + width* to *Style fill*, which is a cell correction tracking the model rather than a model change; the table's keying (primitive kind, owner, lifetime) is untouched. Revision 7 (2026-09-27) records a provisional origin rule in §1** ("Origin and outer padding"), answering the question R3.15 left open: because `ChartBounds` is derived by expanding the content union by `ChartOuterPaddingPt`, a chart whose content starts at the origin has a **negative** bounds origin — which is legal in the scene (`RectD` permits negative coordinates deliberately) but cannot be expressed as an Excel shape offset. The product owner decided that a renderer **translates the chart bounds to a zero origin and carries the delta**, and that **the padding is inside the bounds on all four sides** so the delta must be carried into export bounds too; §1 also says empty whitespace outside the bounds is not exported, so dropping the delta on the way to a crop would silently remove exactly `ChartOuterPaddingPt` of margin. **The rule is provisional:** what the host actually does is a named Step-0 probe obligation in R4.3, not something this revision can settle. Both rules are pinned in Core by two tests, each observed non-vacuous. **No token value, geometry rule, or scene member changed in this revision** — the padding was already inside the bounds, and this makes that explicit and adds the placement rule. Revision 6 (27 September 2026) adds a "Per-entity field contract" table** to "Entity-to-renderer equivalence", after product-owner approval of the R3.16 proposal and decision D-G14. The existing representation table is unchanged; the new table sits beside it and states, per row, the scene primitive and its role-derived identifier, the fields a renderer must read beyond the shared contract, and the translation the host object needs. It exists because the representation table alone was insufficient in three verified ways: the critical interval is a thin `SceneRect` in the scene but a **line** in every host renderer, and the translation was unstated; the data panel and the validation indicator draw **no live host object** at all, which the text did not convey; and seven of the ten rows had no field-level contract. **No token value, label position, or z-layer changes in this revision, and no scene member was added or removed** — the table names only what the model already carries, and every field list was verified field-by-field against the committed golden scene. **Two field-list corrections were made to this table after it was first approved, both bringing the table into line with the code rather than changing the contract:** the data-panel row named a single `ZLayer.Frame`, but `PanelBuilder` emits three layers (body cell fills at `Background` 0, body cell text at `Label` 70, header cells/text and shared borders at `Frame` 80), so the cell now names all three; and the procurement row did not record that `HatchPattern` resolves to `None` for every reference style, so no committed primitive carries a hatch and the field is unexercised. **No token value, z-layer value, label position, or scene member changed in either correction** — the code was already correct in both cases, and a field test transcribed from the uncorrected panel cell would have failed on every body cell. A header-label identifier convention was normalised alongside it (`chart:year-label:{yyyy}` became `chart:year:{yyyy}:label`, matching the period header); that is a model change recorded as R3.17, and it changed two identifiers in the golden snapshot. Revision 5 (26 September 2026) applies [ADR-0016](adr/0016-date-display-format-setting.md): §3 and §23 named the "approved display format" without specifying one, so both now name the approved value `dd/mm/yyyy`, its `DateDisplayFormat` setting, and the culture-invariant rendering rule. This revision also resolves §23's clipped-date policy, which previously referred to an unnamed "one approved chart setting": the product owner decided on 2026-09-26 that a clipped event always shows the **true** date, so the rule is code-owned rather than a workbook setting — a setting with one legal value would not be an option, and it would cost a schema advance for no capability. No token value, label position, or z-layer changes in this revision. Revision 4 (26 September 2026) applied [ADR-0015](adr/0015-label-cascade-and-widest-gap-fallback.md): §12 span `Auto` is `Right → Left → Inside`, §17 states the delay event's `Inside` as a style-level default evaluated once, and §22 gains the widest-gap truncation fallback that replaces the previously undefined "entity's defined fallback". Milestone `Auto`, the §22 placement-priority list, and every token value are unchanged. Revision 3 uses full Type names backed by `GanttCreator.TypeOptions` on `_GanttCreatorConfig`, while keeping schedule rows and per-entity overrides on the visible worksheet. When installed, use the path `docs/07-GANTT-ENTITY-GUIDE.md`.


<!-- SKILL-SUMMARY:START -->
The implementation contract for every visible Gantt entity: shared
geometry/colour/typography tokens, z-order, and a per-entity
geometry/style/label/validation/renderer-equivalence spec for all 26
entity types (chart frame through legend and validation indicators).

Do not get wrong:
- The numeric and colour values in the token tables are **initial
  design defaults, not visually approved facts** — an agent must not
  change them; only an approved product-owner review updates this
  file, tests, and golden images together.
- If a requested visual behaviour is not defined here, it is
  `unknown` — stop for a decision. Never infer it from a screenshot.
- Milestones and delineators use `Start` only for geometry; `Finish`
  is never used for their positioning.
<!-- SKILL-SUMMARY:END -->

<!-- SKILL-TOOLS:START -->
- `vscode-mcp__get_symbol_lsp_info` / `vscode-mcp__get_references` — trace a renderer implementation back to its entity contract.
- `symbols_outline` — index a file or directory to find where geometry tokens and style keys are defined.
- `search_codebase` / `grep_files` — find all usages of a token, z-order constant, or renderer-equivalence entry.
- `combined-mcp-server__read_file` on `docs/07-GANTT-ENTITY-GUIDE.md` — confirm a behaviour is defined before implementing; classify absence as `unknown`.
- `dotnet_test` on golden-image tests — verify cross-renderer equivalence after any visual change.
<!-- SKILL-TOOLS:END -->

## Purpose and authority

This is the implementation contract for every visible Gantt entity. It prevents each renderer—or an LLM—from making independent decisions about geometry, colour, labels, z-order, clipping, or export behaviour.

The named tokens and rules are authoritative for implementation. The numeric and colour values in the initial token tables are **initial design defaults, not visually approved facts**. An agent must not change them. The product owner reviews them through the Phase 3/5 reference render; an approved change updates this file, tests, and golden images together.

If a requested behaviour is not defined here, classify it as `unknown` and stop for a decision. Do not infer it from a screenshot alone.

## Shared entity contract

Every entity has:

- a stable `EntityId` unrelated to worksheet row number;
- an `EntityType` from the supported catalogue;
- an optional `LaneId`, `ParentId`, and `StackIndex` where applicable;
- point-based geometry in the shared immutable scene;
- a named `StyleKey`, resolved before rendering;
- an explicit z-layer and deterministic order within that layer;
- clipping and label behaviour defined below;
- ownership metadata beginning `GanttCreator.` in Excel shapes;
- equivalent Excel, editable-export, PowerPoint, and PNG representations unless explicitly excluded.

Renderers consume resolved scene primitives. They may translate primitives to host objects but must not independently move labels, recalculate dates, substitute colours, change line widths, or reorder entities.

## Required worksheet fields

| Field | Applies to | Rule |
| --- | --- | --- |
| `Id` | all data entities | Stable unique text ID; generated once |
| `Type` | all rows | Supported entity type only |
| `Description` | visible entities | User-facing text; blank permitted only where stated |
| `Start` | span/point events | Required by type |
| `Finish` | span events | Required; must not precede Start |
| `LaneId` | lane-bound entities | Events sharing a visual line use the same value |
| `StackIndex` | lane-bound entities | Schema-v1 compatibility cell; not user-authored and not used as layout authority. Core derives the effective slot from deterministic row/parent-child position |
| `ParentId` | critical/child events | Stable ID of the owning activity when required |
| `LabelPosition` | labelled entities | Supported position; blank resolves to the Type default or `Auto` |
| `StyleKey` | styleable entities | Blank uses type default; otherwise an approved named style |
| `FillColour` | filled rectangles/diamonds/splitters | Blank uses resolved style; override is `#RRGGBB` |
| `StrokeColour` | lines/outlines | Blank uses resolved style; override is `#RRGGBB` |
| `Visible` | optional | Blank/true shows; false suppresses entity and its label |
| `SortOrder` | optional | Stable explicit order before ID tie-break |

**In-cell validation for `StyleKey`/`LabelPosition` (R5.9 Option B contract).** A `StyleKey` cell must be blank or name an approved, currently-defined named style from the configuration catalogue; an unknown or deleted key refuses `UnknownStyleKey` and is not materialised to the scene. A `LabelPosition` cell must be blank or one of the positions allowed for the row's `Type` per §22 (its `AllowedLabelPositions`, intersected with the style's narrowed set when a `StyleKey` is present); anything else refuses `UnknownLabelPosition`. Blank cells resolve to the type default or `Auto` cascade as before. These rules are enforced by the `Validate` command and by guard-first mutation; they do not write cells directly and they do not move data to `_GanttCreatorConfig`.

The first release does not add raw X, Y, width, or height columns. Workbook style controls set shared tokens; named `StyleKey` values provide controlled exceptions. `FillColour`, `StrokeColour`, and `LabelPosition` are row-level overrides because the product explicitly requires individual entity editing.

Property columns may be shown or hidden through the Ribbon's **Show Properties** control, but they remain columns on the visible user worksheet. They are never moved to `_GanttCreatorConfig`.

**One chart per table (ADR-0078).** A worksheet is a chart when it carries a contract-named data table (`tblGanttData`, `tblGanttData_2`, …) and a sheet-scoped `GanttCreator.ChartId`; the first chart may omit the name, and absence means the default chart. Every entity on that sheet resolves its geometry from that sheet's table and its own sheet-scoped `GanttCreator.PlotAnchor`, never from the workbook's first table — a duplicated chart renders from its copy's rows, anchor and settings. The Duplicate command is the only path that creates a second chart: it copies the sheet, assigns the next free `_N` table name and a fresh `ChartId`, and a copy's settings live as overrides in `tblGanttChartSettings` on the one `_GanttCreatorConfig`; no chart gets a second configuration sheet.

## Type catalogue and worksheet dropdown

The `Type` column uses an Excel in-cell dropdown backed by the workbook name `GanttCreator.TypeOptions`, which refers to the materialised built-in catalogue on `_GanttCreatorConfig`. The code-owned `EntityTypeCatalog` remains authoritative. Initialisation and migration write it deterministically to `tblGanttTypes`; the domain parser, worksheet validation, Ribbon controls, entity guide, and tests use the same definitions. No renderer maintains its own type list.

Initial catalogue:

| Dropdown value | Meaning | Dates read | Default style | Fill/colour capability | Allowed label positions |
| --- | --- | --- | --- | --- | --- |
| `Splitter` | Section header | none | Splitter | Fill | DataPanelLeft, PlotCentre, Both, None |
| `Spacer` | Blank vertical space | none | Spacer | none | None |
| `As-Built Activity` | As-built activity | Start + Finish | AsBuiltActivity | Fill + outline | Auto, Left, Right, Inside, Above, Below, None |
| `As-Planned Activity` | As-planned activity | Start + Finish | AsPlannedActivity | Fill + outline | Auto, Left, Right, Inside, Above, Below, None |
| `Baseline Activity` | Baseline activity | Start + Finish | BaselineActivity | Fill + outline | Auto, Left, Right, Inside, Above, Below, None |
| `Critical Interval` | Critical child interval | Start + Finish | CriticalInterval | Stroke | None |
| `Delay Event` | Explicit delay span | Start + Finish | DelayEvent | Fill + outline | Auto, Left, Right, Inside, Above, Below, None |
| `As-Built Procurement` | As-built procurement | Start + Finish | AsBuiltProcurement | Hatch + outline | Auto, Left, Right, Inside, Above, Below, None |
| `As-Planned Procurement` | As-planned procurement | Start + Finish | AsPlannedProcurement | Hatch + outline | Auto, Left, Right, Inside, Above, Below, None |
| `Baseline Procurement` | Baseline procurement | Start + Finish | BaselineProcurement | Hatch + outline | Auto, Left, Right, Inside, Above, Below, None |
| `Custom Activity` | Named custom span | Start + Finish | required `StyleKey` | style-defined | style-defined subset |
| `As-Built Milestone` | As-built milestone | Start only | AsBuiltMilestone | Fill + outline | Auto, Left, Right, Above, Below, None |
| `As-Planned Milestone` | As-planned milestone | Start only | AsPlannedMilestone | Fill + outline | Auto, Left, Right, Above, Below, None |
| `Baseline Milestone` | Baseline milestone | Start only | BaselineMilestone | Fill + outline | Auto, Left, Right, Above, Below, None |
| `Critical Milestone` | Critical milestone | Start only | CriticalMilestone | Fill + outline | Auto, Left, Right, Above, Below, None |
| `Custom Milestone` | Named custom milestone | Start only | required `StyleKey` | style-defined | style-defined subset |
| `Delineator` | Full-height vertical date line | Start only | DefaultDelineator | Stroke | Auto, TopLeft, TopRight, BottomLeft, BottomRight, None |

Full display names are used because the VeryHidden range removes the direct-list length limitation. These exact values form part of the workbook schema; localisation or renaming requires a schema migration. The `GanttEntityType` enum values and names are the separate durable machine identity: a display-name migration must not renumber or rename the domain enum. The catalogue has exactly **17 selectable Types** — the sixteen listed above through `Delineator` plus `Custom Milestone`, which this table omitted until the 2026-11-17 owner ruling corrected the count against `EntityTypeCatalog.TypeCount`; this guide's other sections describe the broader visual/entity taxonomy and do not add dropdown values.

Dropdown implementation requirements:

- Apply validation to every current and newly added table body cell in the `Type` column.
- Set validation formula to the workbook-defined name `=GanttCreator.TypeOptions`; do not construct an inline comma-separated list.
- Keep the named range limited to active display-name cells in `tblGanttTypes`, with no blank tail cells.
- Maintain the single approved `_GanttCreatorConfig` sheet; do not create additional list sheets or duplicate catalogues.
- Validate the catalogue hash and named range before applying validation or parsing Type values.
- Unknown pasted text is a blocking validation error; do not guess the closest type.
- Changing Type does not delete dates or overrides. On Refresh, incompatible fields are reported and ignored only where the entity contract explicitly says so.

`Start Label` and `Finish Label` are label roles owned by a span event, not initial Type dropdown entries. Dependency arrows, progress bars, and current-date lines are also excluded until approved.

### VeryHidden catalogue and style rules

`_GanttCreatorConfig` materialises the built-in catalogue and stores workbook style/metric presets so data validation and user customisation remain portable and offline.

- `tblGanttTypes` is regenerated only from the code-owned catalogue and is not user-editable through ordinary UI.
- `tblGanttStyles` and `tblGanttMetrics` are changed through approved Ribbon dialogs; the add-in writes and validates the underlying rows. Every style carries an explicit `DefaultLabelPosition`, `AllowedLabelPositions`, and `ColourCapability` (ADR-0009); `Custom Activity` resolves these from its required named `StyleKey`.
- Built-in style keys cannot be deleted. R5.6a owns approved user named-style creation/rename/delete with those capability fields.
- Per-row `FillColour`, `StrokeColour`, and `LabelPosition` remain on the visible event row and override the resolved helper-sheet style.
- The helper sheet contains no schedule/event data and is never used as an export or rendering surface.
- Sheet protection and `xlSheetVeryHidden` reduce accidental edits but provide no confidentiality or tamper-security guarantee.
- A catalogue/style schema version and hash are checked on initialise and Refresh. Unsafe repair requires user confirmation.

## Selected-row property editing

Per-entity Ribbon properties operate only when selection resolves to one expanded, visible entity row in `tblGanttData`.

A valid `SingleEntitySelection` requires:

1. exactly one table body row selected;
2. the row is visible and not a collapsed roll-up/summary representation;
3. the row has a valid stable `Id` and recognised `Type`;
4. the entity capability supports the requested property.

When selection is a collapsed parent/roll-up, splitter without the requested capability, spacer, header, total row, multiple rows, or a cell outside the table, per-entity controls are disabled. The add-in does not guess which child entity the user intended.

For a valid selected rectangle or diamond:

- **Shape Fill** opens an offline colour picker. Choosing a colour writes uppercase `#RRGGBB` to that row's `FillColour` cell.
- **Use Type Default** clears `FillColour`; effective fill again comes from `StyleKey` or the Type default.
- **Label Position** shows only positions allowed by the selected Type and writes the selected value to that row's `LabelPosition` cell.
- The Ribbon displays the effective colour and label position, while clearly indicating whether each is inherited or overridden.

For line-only entities such as `CP Interval` and `Delineator`, Shape Fill is disabled and **Line Colour** writes `StrokeColour`. Procurement exposes hatch-family colour through `StrokeColour`; background fill remains style-defined unless the approved procurement style supports a fill override.

Changing a property edits the table only. It does not directly format the existing generated shape. A successful property write schedules the coalesced refresh defined by R5.11; the renderer continues to derive the shape from the table and scene model.

Tests cover selection inside each table column, full-row selection, multiple rows, collapsed parents, expanded leaf rows, every capability combination, inherited/overridden state, colour parsing, allowed label positions, and preservation through sort/save/reopen.

## Refresh and automatic-update contract

Chart-affecting edits schedule a coalesced automatic refresh. Do not render on selection/navigation changes, intermediate dialog edits, or unsuccessful/cancelled commands. The refresh reads and validates the complete current table and configuration, builds the complete scene, and only then reconciles owned shapes. A burst of edits produces one refresh from the final workbook state. The explicit Ribbon **Refresh** remains a full validation and repair pass.

Chart-affecting changes include row creation/deletion, Type and entity data, dates and descriptions, move/reorder/parent/expand state, per-row style overrides, style/theme/title/chrome settings, plot range, scale/time-scale and label settings, and any metric that affects geometry. Successful command/dialog commits enqueue refresh after their table/config write completes. Cancelled dialogs and refused writes do not enqueue. Selection changes update ribbon capability state only.

Initialization creates an empty chart frame/title once, after the worksheet/config/table setup succeeds. Repeated Initialize must not duplicate or clear it. An empty or all-structural table after initialization renders a valid empty chart state and removes stale owned event shapes while retaining the frame/title.

Automatic-update outcomes are preventative and non-modal during ordinary editing: blocking validation keeps the previous chart, identifies the affected row or field, updates the warning/validation surface and pending/failed state, and leaves the user able to correct the input. Do not show repeated pop-up windows for each edit. The warnings surface must distinguish the last successful scene from current validation state. Explicit user commands may report one concise typed refusal where an operation cannot be made safe by disabling it.

Partial refresh means partial host mutation, not partial validation: always validate the full table and create a complete desired scene first. Then compare deterministic entity payload signatures and apply only changed shape writes plus necessary creates/deletes/z-order operations. A full reconcile is required on cache miss, initialization, workbook switch, explicit Refresh, configuration/theme-wide invalidation, or after any failed partial mutation. Keep cache in memory only. Defer incremental scene building until profiling proves scene construction is the bottleneck and its invalidation dependencies are tested.

Automated tests prove trigger coverage and non-triggers, debounce/coalescing, complete validation before mutation, shape delta correctness and full-fallback behavior. Real Excel tests cover representative edit families, errors, empty initialization, recovery, and idempotence.

## Shared metric tokens

All dimensions are points. Store them once in a versioned workbook style configuration. Validate before building the scene.

| Token | Initial default | Valid initial range | Meaning |
| --- | ---: | ---: | --- |
| `ChartOuterPaddingPt` | 6 | 0–36 | Padding inside the exported chart frame |
| `TitleBandHeightPt` | 24 | 12–72 | Title row height |
| `YearBandHeightPt` | 18 | 10–48 | Year header height |
| `PeriodBandHeightPt` | 16 | 10–48 | Month/period header height |
| `MinimumHeaderLabelWidthPt` | 18 | 6–72 | Minimum visible width before suppressing a **year** label, and the fallback floor for a period whose text cannot be measured |
| `PeriodLabelReferencePlotWidthPt` | 480 | 120–1200 | **The plot width a PERIOD label's fit is judged against (ADR-0041 amendment, 2026-11-20).** A period label is shown when its band would be at least as wide as the label measures *at this plot width*, not at the measured one. The band's measured width is scaled into the reference (× reference ÷ measured), so the decision is a function of the dates, the format and this token — never of which table columns are visible. Raise it for fewer, roomier labels; lower it for more. The band's own Left/Right stay measured, so the label still renders inside its real band and the host clips it when the two disagree; `0` restores the pre-amendment behaviour for a caller that wants it |
| `PlotBandHeaderOverlapPt` | 0.5 | 0–4 | How far plot-spanning bands and vertical grid lines extend up into the header row (ADR-0037 D1). Live-anchoring only: Excel resizes a shape on a row insert only when the insert is strictly below its cell anchor, so the top edge must sit inside the header row for a row added at the top to stretch the bands rather than slide them. Must stay sub-row; the 4pt ceiling is what makes that structural. `0` restores the pre-ADR-0037 geometry exactly. Does not affect the chart background, which already spans above the header. |
| `ChartAnchorRowHeightPt` | 0.25 | 0–4 | Height of the **reserved anchor row** immediately below the last body row (ADR-0038 D1). Live-anchoring only, and deliberately **not** the mirror of `PlotBandHeaderOverlapPt`: every row insert targets one row past the body, so the plot's bottom edge needs a cell anchor strictly below that point, and only a reserved row creates one. Must stay sub-row. `0` removes the overhang **and** the closing line together, restoring the pre-ADR-0038 geometry exactly — the two switch off as a package, never half of one. |
| `ChartPaddingRowHeightPt` | 5.75 | 0–72 | Height of the worksheet rows forming the chart's top and bottom margins. The bottom margin is **anchor + padding** = 6pt, unchanged from the single row it replaces (ADR-0031 D2, ADR-0038 D4); the top margin is this row alone. A separate token from `YearBandHeightPt` because a band is drawn content and a padding row is empty margin. |
| `GanttRowHeightPt` | 18 | 10–72 | Normal managed row height, and the matching lane height |
| `SplitterHeightPt` | 18 | 10–72 | Section-header lane height |
| `SpacerHeightPt` | 9 | 0–72 | Blank separator height |
| `LanePaddingTopPt` | 3 | 0–18 | Space above the first stack band |
| `LanePaddingBottomPt` | 3 | 0–18 | Space below the last stack band |
| `ActivityHeightPt` | 8 | 2–36 | Standard rectangle height |
| `StackGapPt` | 2 | 0–12 | Vertical gap between stacked events |
| `MilestoneSizePt` | 8 | 3–36 | Diamond tip-to-tip width and height |
| `LabelGapPt` | 3 | 0–18 | Gap between a shape bound and external label |
| `LabelHeightPt` | 10 | 6–36 | **Retired as a box height (owner ruling 2026-11-13).** It no longer feeds any label box: the box is one worksheet row less `LabelPlanner.BoxVerticalInsetPt` at each edge (§22). The token stays in the catalogue so existing workbooks keep reading; removing it is a later schema-bump decision, not a behaviour change |
| ~~`MaximumExternalLabelWidthPt`~~ | — | — | **Retired in revision 9** (ADR-0035 D1). A label's length is bounded **only by the free space beside its shape**. The absolute 144pt cap truncated a description while the gap next to it was wide enough to hold the text whole |
| `StandardOutlinePt` | 0.75 | 0–6 | Activity/milestone outline width |
| ~~`CriticalLinePt`~~ | — | — | **Retired in revision 8** (ADR-0027). The critical bar's height is **half the predetermined `ActivityHeightPt`**, not a separate absolute token, and it is not derived from the parent's resolved height either |

| `MajorBoundaryPt` | 1 | 0.25–6 | Year/plot/frame boundary width |
| `DelineatorLinePt` | 0.75 | 0.25–6 | Vertical delineator width |
| `HatchPitchPt` | 4 | 2–18 | Procurement hatch spacing |
| `HatchLinePt` | 0.5 | 0.25–3 | Procurement hatch stroke width |

Validation rejects NaN, infinity, negative dimensions, and combinations that cannot form a lane. It reports the specific token; it does not silently clamp invalid settings.

## Shared colour and typography tokens

Hex values are initial defaults. Colours include an explicit alpha of `FF` unless transparency is named.

| Token | Initial value | Use |
| --- | --- | --- |
| `ActualFill` | `#00B0F0` | As-built activity/milestone |
| `ActualOutline` | `#0070C0` | As-built outline |
| `PlannedFill` | `#92D050` | As-planned activity/milestone |
| `PlannedOutline` | `#548235` | As-planned outline/hatch |
| `BaselineFill` | `#00B050` | Baseline activity/milestone |
| `BaselineOutline` | `#006100` | Baseline outline/hatch |
| `CriticalStroke` | `#FF0000` | Critical interval/milestone |
| `CriticalOutline` | `#C00000` | Critical milestone/delay outline |
| `DelayFill` | `#FF0000` | Delay event |
| `DelayText` | `#FFFFFF` | Label inside delay event |
| `DefaultText` | `#000000` | General labels/table/header text |
| `ChartBackground` | `#FFFFFF` | Chart/table background |
| `DataPanelFill` | `#FFFFFF` | Exported data cells |
| `HeaderFill` | `#FFFFFF` | Data/period header cells |
| `YearHeaderFill` | `#D9D9D9` | Year band |
| `SplitterFill` | `#FFE699` | Section/splitter band |
| `AlternateBandFill` | `#F2F2F2` | Alternating period band |
| `MinorGridStroke` | `#D9D9D9` | Table and export-panel border colour (the former minor grid; the plot draws no grid lines) |
| `MajorGridStroke` | `#D9D9D9` | Year/plot/frame boundary — **one uniform soft grey** (owner ruling 2026-10-20; the year boundary keeps its own `MajorBoundaryPt` width, so it reads as a boundary without a second colour) |
| `DelineatorStroke` | `#404040` | Default delineator |
| `WarningFill` | `#FFF2CC` | Non-exported validation indication |

Typography tokens:

- `FontFamily`: `Aptos` initial default; the reference machine records the exact installed version.
- `BodyFontSizePt`: `8`.
- `HeaderFontSizePt`: `9`, regular — the type the chart's period band renders, because the
  table's header row **is** the period band's row ([ADR-0030](adr/0030-live-chart-vertical-anchoring.md) D5) and the two read as one heading ([ADR-0060](adr/0060-live-table-header-and-outside-border-match-the-chart.md)).
- `YearFontSizePt`: `9`, bold.
- `TitleFontSizePt`: `11`, bold.
- `DelineatorFontSizePt`: `8`, bold.

The style dialog must show a contrast warning when text/fill combinations are difficult to read. It may not silently replace an entered colour. Golden images use the pinned reference font; missing fonts produce a clear error or approved fallback, never an unreported substitution.

## Shared coordinate rules

- `ChartBounds` encloses the selected data panel, headers, and plot—not temporary staging space.
- `PlotBounds` begins below the period header and excludes the data panel.
- X coordinates derive only from `TimeScale`; Y coordinates derive only from lane/stack layout.
- `TimeScale.DateToX(date)` maps the start of that calendar day. Activity dates are inclusive: `DurationDays = Finish.DayNumber - Start.DayNumber + 1`; the activity left edge is `DateToX(Start)`, its width is `DurationDays * DayWidth`, and its right edge is `left + width`. The `Finish` value is never incremented. Milestones and delineators are point events: `centreX = DateToX(EventDate)`. Do not add half a day or inherit the activity duration rule.
- **`Duration` is a display-only text value (R5.25, ADR-0079).** Calendar-day mode writes `n c/d`, working-day mode writes `n w/d`. The working count filters the same inclusive span by the workbook's working week and holiday list; a non-working endpoint simply does not count and `0 w/d` is a legal value carrying a non-blocking `DurationNoWorkingDays` warning. The text never feeds geometry: bar width stays the inclusive calendar-day count above, in both modes.
- Dates before/after the time range are clipped at `PlotBounds.Left/Right`.
- An event wholly outside the time range emits no bar/marker but may produce a warning according to validation policy.
- Use one edge-rounding pass when translating points to Excel `Single` geometry or raster pixels.
- Labels use visible/clipped shape bounds unless a specific entity says otherwise.
- Equal z-layer entities order by lane, stack, sort order, then stable ID.

## Z-order contract

| Layer | Entities |
| ---: | --- |
| 0 | chart/data-panel background |
| 10 | alternate time bands |
| 20 | lane separators (reserved; the plot draws no grid lines) |
| 25 | delineator lines |
| 30 | splitter/section backgrounds |
| 40 | baseline, planned, actual, procurement, delay, and custom activity bodies |
| 50 | critical interval overlays |
| 60 | milestone diamonds |
| 70 | activity/milestone/date labels |
| 75 | delineator labels |
| 80 | plot frame, table borders, period/year headers |
| 90 | chart title and optional legend |

Within activity-body layer 40, use this additional order from back to front: baseline, planned, actual, baseline/planned/actual procurement immediately above its corresponding base family, custom, then delay. After subtype priority, order by lane, stack, `SortOrder`, and stable ID. This makes same-stack overlaps reproducible without pretending they do not exist.

An agent must not call `BringToFront` opportunistically. The renderer applies this complete ordering deterministically.

## 1. Gantt document and chart frame

**Purpose:** root entity defining the complete exportable visual.

**Source:** workbook title/settings, visible data panel bounds, selected time range, lanes, and export inclusion settings.

**Geometry:** `ChartBounds` is the union of the title, data panel, time headers, and plot plus `ChartOuterPaddingPt`. The outer frame follows the final bounds. Empty whitespace outside these bounds is not exported.

**The live frame encloses the visible data table (ADR-0048).** A live chart's title is an owned textbox placed in the table's **own** columns, so the title and the table sit to the **left** of the plot. The live frame is therefore drawn on the union of the chart's rectangle and the **measured** visible-table rectangle: one rectangle whose top and bottom are the chart's margins, whose right is the plot's, and whose left is the leading gutter's outer edge — the frame encloses the gutter (owner ruling 2026-11-16); ADR-0061 D9's "the table's first visible column" wording is stale against that ruling. The top and bottom rules extend across the columns between the table and the plot, and a vertical rule closes the rectangle at the frame's left edge. **Only the border uses the union** — the background, the bands, the grid and the closing line keep the plot's rectangle, because a background over the table would paint the user's own cells. The export compositions draw their own panel and are unchanged.

**On the live sheet a frame stroke is drawn inside the rectangle it closes ([ADR-0061](adr/0061-initialise-presents-the-chart-surface.md) D4).** Each of the four centre lines moves inwards by **half its own stroke width**, while its extent still spans the whole outline, so the corners overlap and stay closed rather than being notched. The reason is a host fact, not a preference: the live frame's left edge is the leading gutter's outer edge, which is the worksheet's own left edge, so a stroke centred there loses half of itself outside the sheet and the border reads as three sides (live report 2026-11-15). The export compositions carry no such abutment and keep their geometry exactly.

**Origin and outer padding.** The padding is *inside* `ChartBounds` on all four sides; it is not a renderer-side margin. Because the bounds are derived by expanding the content union, a chart whose content starts at the origin has a **negative** `ChartBounds` origin, and negative coordinates are legal in the scene (`RectD` permits them deliberately). Two rules follow. The first was **provisional pending the R4.3 Step-0 probe and is now settled by it**; the second remains a renderer rule for R6.1.

- A renderer **translates the chart bounds to a zero origin and carries the delta**. Excel cannot express a negative shape offset, so the placement must be computed, not copied. The translation is uniform across every primitive kind — a rect's `Bounds`, a line's `From`/`To`, a polygon's `Points`, and a text's `TextBounds` all shift by the same constant — and it must not change any relationship inside the scene, including whether a label sits outside the chart.
- **The delta must be carried into the export bounds.** Since empty whitespace outside the bounds is not exported, dropping the delta on the way to an export or PNG crop would silently remove exactly `ChartOuterPaddingPt` of the margin the token exists to create.

**Host behaviour, probed 2026-09-28 (R4.3).** A negative shape `Left`/`Top` is **silently clamped to zero** — not rejected, not re-anchored — and a zero offset anchors to the sheet origin, cell `$A$1`. Because the clamp raises no error, an untranslated renderer produces a visibly wrong chart with nothing to catch it: the failure mode is content silently stacked at the origin. The translation is therefore structural, carried by `ChartOriginDelta` and applied by `SceneShapeRenderer`, rather than a caller convention. Negative values remain legal in the scene and legal nowhere in the host.

`FrameBandsBuilderTests.The_outer_padding_is_inside_the_chart_bounds_on_all_four_sides` and `SceneBuilderTests.The_outer_padding_is_included_and_translating_the_chart_to_a_zero_origin_changes_no_relationship` pin both rules in Core; `ChartOriginDelta`/`SceneShapeRenderer` contract tests and `ShapeRenderIntegrationTests` pin them against the live host.

**Style:** `ChartBackground`, `MajorGridStroke`, and `MajorBoundaryPt`.

**Labels:** none; the title is a separate entity.

**Validation:** positive width/height, valid time range, at least one visible lane for a chart render. An empty data table may show setup guidance but is not a valid export.

**Tests:** exact union/crop bounds, zero/invalid dimensions, chart-only versus data-plus-chart export, no surrounding PNG whitespace, grouped export bounds.

**Margin size and border weights (owner rulings 2026-11-15 and 2026-11-16).** The chart's four margins are **4pt**: `ChartOuterPaddingPt` is 4 and `ChartPaddingRowHeightPt` is 3.75, so the anchor row plus the padding row is still exactly the outer padding (ADR-0038 D4) and the leading gutter, which reads the same token, is the left margin. The gutter sits **inside** the frame (ADR-0061 D12): the frame's left edge is the gutter's outer edge, so the margin reads the same on all four sides. It closed on the table's first column between 2026-11-15 and this ruling because a stroke *centred* on the sheet's left edge was clipped by the host; every live frame stroke is now drawn inside the rectangle it closes (D4), so the left rule lies wholly on the sheet and the geometry can follow the contract. **Every border is one weight** — the table's own lines, each year and period cell, the plot's four-sided rectangle, and the frame all take the major weight (0.25pt, Excel's hairline) — because the rendered sheet showed a plot border at the minor weight looking lighter than the table beside it. Only the **interior grid** between periods keeps the minor weight. Uniformity across the table and the chart is the rule; the grid is the one thing that is deliberately not a border.

**The live plot starts 2pt inside its anchor column (ADR-0061 D11).** The engine columns between the visible table and the anchor column are hidden, and a hidden column has **zero width**, so the anchor column's left edge and the table's visible right edge are one coordinate. Excel resolves a shape's cell to the **first** column at or before its left edge, which in that run of zero-width columns is the first hidden engine column: a plot started on the edge is anchored behind a hidden column, does not follow the anchor when those columns are un-hidden, and its hairline disappears inside the table's 1pt outside border. Measured on Excel 16.0, offsets of 0, 0.25 and 0.5pt all anchor to the hidden column and 1pt or more anchors to the anchor column, so the live plot starts **`LivePlotOriginInsetPt` = 2pt** to the right of the anchor column's left edge, taken as the plot's **left chrome** out of the preset's width budget. Export compositions are unaffected — the inset is live-only.

## 2. Chart title

**Purpose:** identify the visual, for example “As-Built with Critical Path”.

**Source:** workbook settings `ChartTitle` and `ShowTitle`. Initialisation writes the nonblank default `Gantt Chart`; an approved settings dialog may update the stored title. `ShowTitle=true` always emits a populated band, and only `ShowTitle=false` hides it.

**Zero visible columns (ADR-0065 D4, owner amendments 2026-11-17 and 2026-11-21):** the live title is **disabled** while every table column is hidden. Its textbox spans the table width, so at zero columns it either collapses or — widened over the plot — overlaps the chart, which the owner observed. The title request is omitted, the reconciler deletes the owned `ChartTitle` shape (deletes run before any other write, ADR-0053 amendment 2026-11-21, so the title leaves before the year band is redrawn), and the next refresh that finds any visible column re-creates it as the last write. **The Columns setting is the authority when the configuration carries one:** the title is disabled only when `HiddenColumns` names every toggleable column, so a partially applied toggle that momentarily measures zero columns keeps its title; with no `HiddenColumns` key the measured zero-column grid decides, as before. The export title is unaffected: an export composition with no panel has nothing to overlap.

**Geometry:** spans the configured export width above both data panel and plot. Height is `TitleBandHeightPt`. Text is horizontally centred and vertically middle-aligned.

**Style:** `HeaderFill`, major bottom border, `TitleFontSizePt`, bold, `DefaultText`.

**Labels:** the entity is text; no secondary label.

**Validation:** a valid configuration has nonblank `ChartTitle`; a visible blank title is a typed refusal and is never rendered as an empty band. Enforce a documented maximum length; overflow uses ellipsis in the live view and a warning, not an automatic font-size reduction.

**Tests:** default/user title, show/hide policy, nonblank refusal, centring, long text, Unicode, save/reopen retention, and export equivalence.

## 3. Visible data panel

**Purpose:** display and edit the source fields alongside the Gantt.

**Source:** `tblGanttData`, visible approved columns, current Excel column widths, and row heights.

**Geometry:** live view uses cells. Export composition reproduces each included cell as a background rectangle plus text and shared borders using the exact measured cell bounds in points. The panel's right edge is the table's origin plus the measured column widths, and the live plot begins **exactly at that edge** — on the column boundary, so the table, the frame and the plot line up with no overlap and no gap (owner ruling 2026-11-14, after a 1pt inset was tried and rejected as visibly off the edge). Each body row uses its own measured height, in worksheet row order, and the panel's bounds are **derived** from the measured column widths and row heights rather than supplied alongside them. A body whose rows differ in height is reproduced faithfully, not refused.

**Zero visible columns is a supported live state (ADR-0065 D1/D4).** Every user-visible column may be hidden from the ribbon. With none visible, the measured column list is empty, the panel's measured width is zero, the header and body still exist in the table, and the live grid's right edge is the plot-anchor column's left edge — measured on Excel 16.0 as the table origin. The plot therefore begins at the origin and expands into the vacated table width. The live title is **disabled** while no column is visible — its table-width textbox would otherwise collapse or overlap the chart — and the next refresh that finds any visible column re-creates it (owner amendments 2026-11-17 and 2026-11-21; section 2 decides it on the Columns setting when that setting is present). A hidden column is never measured (a hidden column reports width `0`, which `PanelCellGrid` correctly refuses), and a hidden column is never exported: with no visible column the export is the chart plot alone, over and above `ExportIncludeDataPanel` (ADR-0065 D6). The engine columns' hidden and locked state remains the schema's; only the six user columns are the user's choice.

**A hidden row is not a data-panel row ([ADR-0067](adr/0067-hidden-rows-contribute-no-panel-primitives.md), owner ruling 2026-11-19).** An outline-collapsed child's worksheet row is hidden, and Excel reports its height as zero. Section 3 reproduces the **visible** table, so a hidden row keeps its positional slot and its zero measured height — which is what keeps every later row on its measured edge — and contributes **no** `panel-cell`, `panel-text`, or border primitive. A zero-height entity has no pixels and Excel cannot create a zero-height auto-shape, so nothing visible is lost; the plot shapes for the collapsed row are unchanged, because collapsing hides the data-panel row, not the chart. This is distinct from `Visible=false` (section 4), which suppresses the entity and its label and still reproduces the panel row.

**The copy reproduces the chart's geometry, not its own ([ADR-0068](adr/0068-the-copy-composes-with-the-live-geometry-rules.md), owner rulings 2026-11-19).** The editable composition follows the same rules as the sheet: the drawn title takes the data panel's left edge and width on the year band's row — the live title textbox's own box, never a full-width band above every band, and it reserves no height above the plot; **every lane is anchored to the same measured row grid the panel is laid out from**, so a row that owns no lane leaves its band empty instead of pulling every later lane up one row; and the panel's shared borders take the workbook's `GridLinePt` width, so a chart and its copy cannot disagree about a line. The export has **no worksheet rows, so it carries no anchor row**: the panel, the plot, its plot-spanning bands and the plot's bottom border all end on the panel's last row, and the bottom outer margin is the same uniform padding as the other three sides. With no anchor row there is no overhang, so no `chart:plot-closing` is drawn; the copy's plot is closed by its own `chart:plot:bottom` edge, which **every** composition emits — inset half a stroke inside the last body row on the live sheet, where the cells clip the outer half, and exactly on the boundary in an export, where it is the one rule the copied table and plot share (owner report 2026-11-19). Carrying the live anchor row left the copied chart a few points below its table (owner report 2026-11-19), which supersedes ADR-0068 D4. The delineator label corner is re-measured on the live copy (see [`../plans/R6.8-export-live-geometry-parity-plan.md`](../plans/R6.8-export-live-geometry-parity-plan.md)).

**Style:** workbook cell styles in the live sheet; export uses `DataPanelFill`, `DefaultText`, and the resolved border/font tokens. User-defined arbitrary cell formatting is not automatically interpreted as Gantt semantics.

**Labels:** column headings are separate header entities. Body text follows cell alignment policy; dates use the approved display format `dd/mm/yyyy`, selected by the `DateDisplayFormat` setting and rendered culture-invariantly ([ADR-0016](adr/0016-date-display-format-setting.md)).

**Column width (owner ruling 2026-11-17):** Initialise gives every **visible** column **60 pixels** — `GanttTableAppearance.DefaultVisibleColumnWidthPx`, applied as its 45pt equivalent because Excel's width properties are points while its dialog reports pixels — so a fresh table's data panel is readable instead of Excel's narrow Normal-font default. A rebuilt sheet gets the same width; a Repair or Refresh over an existing table never rewrites it, so a user's own column resize survives. The panel is still measured, so the plot origin follows the width the sheet actually carries. Engine columns are skipped because they are hidden and carry zero width.

**Cell date format (owner ruling 2026-11-13):** the `Start` and `Finish` worksheet columns carry the workbook date format on the **whole worksheet column**, not just the table body. Excel stores a date as a serial number, so a General-formatted cell shows the serial; formatting the entire column is what covers the empty cells and the rows that do not exist yet. The pattern is the host format code derived from the same display-format authority as the rendered date text (`dd/mm/yyyy` for `DdMMyyyy`, `dd-mmm-yy` for `DdMMMyy`), and the scene text and the cell code are deliberately two spellings of one decision. The format is applied on Initialise and re-applied on repair; a column that already carries it is not rewritten, so a correct sheet is never left dirty. Which columns are dates is named once, in `GanttTableSchema.DateColumnNames`, so the initialiser and the recovery cannot disagree.

**Cell alignment and typography (owner rulings 2026-11-13 and 2026-11-14):** every visible table cell is **middle-aligned**, because a table row is one worksheet row and a top-aligned cell sits against the row above as soon as that row grows. `Start`, `Finish` and `Duration` are centred horizontally as short comparable values; `Type`, `Activity ID` and `Description` read from the left. The font family and body size are the chart theme's own typography tokens, written onto the whole worksheet column so a row that does not exist yet already carries them. **The exported panel reads the same authority:** `GanttTableAppearance.SceneAlignmentFor` converts `AlignmentFor` to the scene's text alignment, and the panel measurement stamps it on every `PanelColumn`, so the copy's centred value cells cannot drift left (owner report 2026-11-19). The header row takes the **period band's own fill and type**: `PeriodHeaderColour` (default `AlternateBandFill`, `#F2F2F2`) and `HeaderFontSizePt`, **9pt and regular**. The header row is the period band's row (ADR-0030 D5), so the band and its column labels are one heading — the fill is read through `GanttChartChrome`'s role, never restated, and the bold flag is written explicitly rather than left to Excel's table style, because a header the adapter never unbolds stays bold ([ADR-0060](adr/0060-live-table-header-and-outside-border-match-the-chart.md)). The authority is `GanttTableAppearance` in Core, derived from the same catalogue the chart and the exported panel use, so the live table and the export cannot drift apart.

**Table borders (owner rulings 2026-11-13 and 2026-11-14):** the chart's own frame already extends around the table and its header, and that is what draws the table's outer boundary. Every cell border takes its **colour** from the theme's minor grid stroke, so a cell boundary and a grid line are one boundary colour rather than two near-misses. Interior borders keep the **weight** the table's own style gives them, and that style is the **neutral built-in one** — Excel's *Table Style Light 1*, no banding and no fill — assigned by Initialise and Repair. The reason is a host behaviour: hiding or re-showing a table column makes Excel re-apply the table style, and that re-application can drop the add-in's direct formatting, so the style has to be one whose own lines are the lines the guide describes ([ADR-0060](adr/0060-live-table-header-and-outside-border-match-the-chart.md)). The table's **outside edge** is the one exception: it takes the chart frame's structural weight, `MajorBoundaryPt` (0.25pt since 2026-11-15, written as Excel's `xlThin` because a cell border cannot be finer than that), so the frame and the table meet as one boundary instead of stepping down to one another. Excel's `Border.Weight` is a closed set rather than an arbitrary point width, so a user-raised frame width is not mirrored on a cell; the shipped 1pt default is.

**The border colour is re-asserted after a row insert (owner-confirmed fix 2026-11-16).** The write Initialise makes covers the table's range **as it existed then**, and extending the table can drop a rule the host had been drawing from the style. Measured on Excel 16.0: with the validation report's pastel fill on both of a body row's date cells, the next Add leaves the new row's Start-to-Finish rule `xlNone` through both `Borders` and `DisplayFormat`, while every other boundary on the same rows keeps its rule — read on screen as "the divider between Start and Finish disappears when entities are added", which is the only boundary the report fills and therefore the only one affected. The row-insert adapter therefore re-asserts `GanttTableAppearance.BorderColour` over the table range after it writes the row ([ADR-0060](adr/0060-live-table-header-and-outside-border-match-the-chart.md) D6). It is the same colour authority, not a second grid: **no line style and no weight is drawn** by the add-in, and a Refresh still writes no cell formatting — a fill with no following Add is harmless, so the repair belongs where the extension happens.

**Child indentation (owner rulings 2026-11-13 and 2026-11-19):** a grouped row's `Description` cell carries one indent step and a row the outline does not group carries none, written in the same pass that writes the outline levels. On the live sheet the indent is **cell formatting only** — no value, id, or date changes — so the reader and the chart are untouched. The step is derived from the same outline plan the bracket comes from, never from `ParentId` alone: a row can name a parent the sheet declines to group (the parent is not a row of this table, or the child sits above it), and indenting that row would draw a step with no bracket. One step, not depth-many, because the supported hierarchy is two levels deep; the step is written as `EntityHierarchyCatalog.MaxDepth - 1` so raising that limit fails a test rather than silently understating the nesting. If the indentation already matches, nothing is written, so a no-op Refresh leaves the workbook clean; a table missing the visible `Description` column is skipped rather than refused, because the structure is the Repair command's concern and the outline has already applied. **The editable copy reproduces the step.** It draws the panel as shapes, so the indent cannot ride a cell's `IndentLevel`; instead `PanelRowProjection` derives the same outline plan, `PanelRow.IndentLevel` carries it, and `PanelBuilder` writes it as `SceneText.LeftInsetPt` on the Description text. The Office renderer consumes that inset as `TextFrame2.MarginLeft`. `HierarchyIndentation.ChildIndentWidthPt` is the one-step point width (a code constant, not a catalogue metric, so the catalogue hash does not move); it approximates Excel's host- and font-derived indent step because the host exposes no point value for it.

**The diagnostic fill is cleared on insert and reconciled by colour (owner-confirmed fix 2026-11-16).** The validation report's pastel fill is a cell format, so the row an Add creates inherits it: a milestone added under an invalid activity arrived pink on `Start` **and** `Finish`, and a milestone reads `Start` only, so that `Finish` fill was never a finding. Two rules follow ([ADR-0062](adr/0062-diagnostic-fill-is-cleared-on-insert-and-reconciled-by-colour.md)). The row-insert adapter clears the new row's fill after writing its values, so a row never starts filled. The reconcile then owns the reported rows: a row whose findings changed is cleared and repainted (the sheet, not the tracker, is the authority for it), a cell whose finding changed severity is repainted rather than skipped, and one cell carrying two findings takes the worse colour. A row the report never mentions keeps its fill — a valid row's fill, or a user's own cell colour, is not the report's to clear.

**Validation:** required columns exist once; no merged body cells; supported date/value types; every visible column's width is positive when any column is visible, and an empty visible set is a valid measurement rather than a refusal.

**An empty chart says why it is empty (owner ruling 2026-11-16).** A table in which no row can be drawn — the normal state after the first Add, whose scaffold has no dates yet — renders the **empty chart**: the frame and its period bands, no bars, with the rows still filled pink so the missing inputs are visible. The scene carries a warning (`SceneWarningCodes.EmptyChart`) that the Warnings panel reports, so the reason a blank plot is blank survives the refresh that produced it. A refresh that finds no drawable row while a chart is **already** on the sheet still refuses, because a transient all-invalid edit must not wipe a chart the user was looking at ([ADR-0050](adr/0050-empty-live-chart-and-coalesced-refresh.md) D5).

**Tests:** adjacent bounds, row alignment with lanes, date formatting, long descriptions, hidden/optional column inclusion, editable shape replication, one-sheet invariant.

**Initialise presents the chart surface ([ADR-0061](adr/0061-initialise-presents-the-chart-surface.md)):** three rules, all applied by Initialise (and, where they touch cell presentation, by Repair). **Excel's own gridlines are switched off** on the window, read-before-write and only after every other step has succeeded, because the frame is now one clean border and the sheet's grid was the remaining ruling inside it. **The engine columns are hidden before the header row is written**, addressed as whole worksheet columns, so the host never paints twelve schema names at the default width before the presentation pass hides them; a rollback restores their visibility first, because the header-write and table-Add paths leave no table for the presentation restore to find. And **the leading gutter is the frame's left margin measured with the same token as the other three** - `ChartOuterPaddingPt`, which ADR-0038 D4 keeps equal to the anchor row plus the bottom padding row - with at most two measured corrections, because Excel's characters-to-points relation is affine and a single ratio from a near-one-character column lands nowhere near the target.

## 4. Data-panel header

**Purpose:** label the visible fields: Type, Activity ID, Description, Start, Finish, and Duration.

**Ribbon control ids (live evidence 2026-11-17):** the Columns control is a `splitButton` (`spbColumnVisibility`) whose primary button (`btnColumnVisibilityAll`) toggles all six columns — none hidden hides all, any hidden shows all — and whose menu (`mnuColumnVisibility`) holds the per-column rows. The rows use `col` plus the display name with spaces removed — `colType`, `colActivityID`, `colDescription`, `colStart`, `colFinish`, `colDuration`. RibbonX types `id` as `ST_UniqueID` and refuses a space, so `colActivity ID` failed to load; the header and the cell text remain `Activity ID`. The primary's label states the action (`Hide all columns` / `Show all columns`), because a split button has no pressed state; each row's label states its current state (ADR-0065 D3).

**Source:** schema display names and localisation resources.

**Geometry:** follows live header-cell bounds. Export uses rectangles/text with shared borders. Header height aligns exactly with the period-header bottom. The header row's height is measured **separately** from the body rows — it is its own worksheet row and reusing a body height would be an assumption rather than a measurement. The panel reproduces **every** source row, in worksheet row order, including a `Splitter`, `Spacer`, `Delineator`, `Critical Interval`, or a row with `Visible=false`: `Visible` suppresses the entity and its label, not the data-panel row.

**Style:** the period band's fill (`PeriodHeaderColour`, default `AlternateBandFill`) and its type (`HeaderFontSizePt`, 9pt regular), centred unless the schema defines left alignment for Description. The **live** header row writes the token's regular flag and the band's fill because it shares its heading with the period band ([ADR-0060](adr/0060-live-table-header-and-outside-border-match-the-chart.md)); an export composition's drawn header text keeps the bold flag its panel theme supplies.

**Labels:** header text only. Sort/filter icons from the Excel Table are not reproduced in export.

**Validation/tests:** unique names, no clipped required heading at supported minimum widths, exact alignment with the plot header and first lane.

## 5. Year header band

**Purpose:** group periods by calendar year.

**Source:** selected plot start/finish and `TimeScale`.

**Geometry:** one clipped rectangle per year intersecting the plot. Left/right edges use exact date mapping. Text centres in the visible portion. Height is `YearBandHeightPt`.

**Style:** `YearHeaderFill`, major border drawn as four `:border:*` lines from [`AddHeaderBorder`](../src/GanttCreator.Core/Scene/FrameBandsBuilder.cs) (owner ruling 2026-11-15), `YearFontSizePt`, bold. The border is what separates one year from the next at the same fill.

**Labels:** four-digit year. A partial year remains labelled if its visible width is at least `MinimumHeaderLabelWidthPt`; otherwise it suppresses text but keeps boundaries.

**Validation/tests:** cross-year ranges, partial years, leap years, very narrow ranges, exact shared boundary with period headers.

## 6. Period header band

**Purpose:** show the selected time subdivision, initially month, quarter, or week.

**Source:** selected plot start/finish and the closed `TimeScale` (`Month`, `Quarter`, `Week`) plus `PeriodLabelFormat` settings.

**Geometry:** one clipped cell per period below the year band. Height is `PeriodBandHeightPt`. The plot draws no interior lines: the period boundaries above the plot are the header cell edges, and inside the plot the alternating bands carry the period separation (owner ruling 2026-11-27).

**Style:** alternating neutral fills may follow plot bands. The header cell edges are drawn at the **major weight** (0.25pt) by `AddHeaderBorder`, and **each edge has exactly one owner** (owner ruling 2026-11-27): a cell always draws its LEFT edge and only the last cell in a row draws a RIGHT edge; the year row draws its TOP and BOTTOM (the bottom being the period row's top), and the period row draws no horizontal edge because `chart:plot:top` is its bottom. The header therefore reads as a heading without any edge being drawn twice.

**Labels:** `PeriodLabelFormat` is a stored, culture-independent setting with closed values `MM`, `MMM`, `Quarter`, and `Week` (default `MMM`). Compatibility is exact: `Month` permits `MM`/`MMM`, `Quarter` permits `Quarter`, and `Week` permits `Week`; every other combination is invalid. The selected form is emitted **verbatim** — there is no width-driven substitution of any kind, so the whole band carries one form and the choice is the user's, made from the two `Month` rows of the Plot Time Scale dropdown (revision 11, ADR-0040). A period label is shown only when its interval is at least as wide as the label **measures** at the shared text seam, so `MM` survives on narrower intervals than `MMM`; a period whose measurement is unavailable falls back to the `MinimumHeaderLabelWidthPt` floor (revision 12, ADR-0041). Suppress rather than overlap when too narrow; issue a warning if all labels disappear.

**The `Year` scale is retired (R5.2).** The upper band is fixed as the year, so a `Year` lower band would duplicate it. A stored `Year` is refused rather than silently coerced, and it is compatible with no format. A workbook written before this ruling carries the older closed set; the reader reports `CatalogueMismatch` and the remedy is `Initialise` (ADR-0029 D6, no migration).

**Validation/tests:** every supported scale/format, partial periods, boundary alignment, narrow widths, locale independence.

## 7. Plot background and alternating time bands

**Purpose:** provide readable temporal columns behind all events.

**Source:** period sequence and banding setting.

**Geometry:** each band spans `PlotBounds.Top` through `PlotBounds.Bottom`; it never extends through the title or data panel.

**Live anchoring at both edges (ADR-0037 D1, ADR-0038 D2/D3).** In a live worksheet the shared vertical span of the bands, the plot's edge lines, and the delineators is deliberately **not** exactly `PlotBounds`:

- The **top** is lifted `PlotBandHeaderOverlapPt` **up** into the header row, so its cell anchor resolves to the header and a row added at the top stretches the shape instead of sliding it.
- The **bottom** is extended `ChartAnchorRowHeightPt + MajorBoundaryPt / 2` **down** through the reserved anchor row, so its cell anchor resolves *below* the row every insert targets. The bottom fix is **not** the mirror of the top fix: the top is a sub-row overlap because a reserved row above the plot would paint over user content, whereas the bottom cannot be an overlap at all — no overlap can create the row an edge needs to anchor into. A change that "symmetrises" the two edges re-breaks the bottom.
- A closing line (`chart:plot-closing`, `ZLayer.Frame`) is drawn at that extended boundary, terminating the stacks and covering the overhang. It is **not** `chart:frame:bottom`, which still closes the chart at the bottom of its padding row.
- `ChartAnchorRowHeightPt = 0` removes the extension and the closing line **together**, reproducing the geometry above exactly.
- The chart **background** is unaffected at both edges: it spans the whole chart, so its top and bottom already sit outside the body.

Export compositions carry no worksheet rows to anchor to, so they pass `0` and paint no overhang; the geometry change is applied through the same code path in both cases rather than only to live output, because diverging live and export geometry would break renderer equivalence.

**Style:** alternating `ChartBackground` and `AlternateBandFill`; no independent outline.

**Labels:** none.

**Validation/tests:** exact coverage without gaps/overlaps, correct parity after clipped first period, correct crop and z-layer.

## 8. Time grid and major boundaries

**Purpose:** align event dates and distinguish important time boundaries.

**Source:** period/year boundaries and show/hide settings.

**Geometry:** vertical lines use exact `TimeScale` X positions. The plot draws **no interior lines** (owner ruling 2026-11-27): the alternating bands and the header cells carry the period boundaries. The plot's own border - its left and right edges, its bottom edge `chart:plot:bottom`, and its top edge (both added 2026-11-15) - takes the **major** weight, the same 0.25pt hairline as the table's lines, the header cells and the frame (owner ruling 2026-11-15: borders are one weight, only the grid between periods is minor). The bottom edge is emitted in **every** composition: inset half a stroke inside the last body row on the live sheet, where the cell fills would clip it, and exactly on `PlotBounds.Bottom` in an export, where there are no cells and the copied panel ends on the same edge, so one rule closes both (owner report 2026-11-19). The closing line `chart:plot-closing` is a **separate** primitive: it terminates the anchor-row band overhang and exists only while `ChartAnchorRowHeightPt` is non-zero (ADR-0038 D3), so an anchor-less export has the bottom border and no closing line. Horizontal lane separators span the data panel and plot only when configured.

**Style:** `MinorGridStroke` or `MajorGridStroke`; solid unless an approved style specifies a dash pattern.

**Layer:** the two lines that **close the plot** — its left and right edge — sit at the frame layer (80), because the period band is a filled rectangle at that layer which begins exactly on the plot's left edge; a grid-layer edge line is painted over inside the header row and the table-to-plot boundary disappears (owner report 2026-11-14, when the plot was moved onto the column edge).

**Placement on the live sheet:** the two edge lines are drawn **inside** the plot, each shifted inwards from its boundary by half its own stroke ([ADR-0061](adr/0061-initialise-presents-the-chart-surface.md) D4). The plot's left edge is the table's right edge, and the panel's last cell fill covers everything to its left, so a line centred on that boundary lost its left half and read as no separator at all (live report 2026-11-15). Interior period lines are unaffected: nothing abuts them. Export compositions keep their geometry.

**Labels:** none.

**Validation/tests:** no duplicate coincident header lines, the plot frame closes cleanly on all four sides, each header edge drawn exactly once, common zoom/DPI point tolerance.

## 9. Lane

**Purpose:** stable visual line shared by one or more events.

**Source:** `LaneId`, lane description/parent information, ordered visible events, and deterministic display position. ADR-0012 makes the effective stack index a Core-derived value; the visible schema-v1 `StackIndex` cell is compatibility data and is neither trusted nor required for layout.

**Geometry (revision 8 — fixed height, ADR-0026):** the live lane's Top, Height and Bottom are the **measured worksheet row bounds** of the row that owns the lane. A lane-owning row's lane must equal its adjacent visible Excel row exactly:

```text
Excel Top    == Scene lane Top
Excel Height == Scene lane Height
Excel Bottom == Scene lane Bottom
```

The add-in normalises every ordinary managed row to `GanttRowHeightPt` on Initialise, on hierarchy mutation and on Refresh, and restores a user-altered managed row height on the next Refresh. **`LaneHeightPt` and live lane auto-growth are retired.** The previous rule — `laneHeight = max(LaneHeightPt, contentHeight)`, with "the lane grows; events are never silently compressed" — is **removed**, because a lane that grows disagrees with the row it is meant to sit in, and a projected child must render on its parent's lane.

`Splitter` and `Spacer` rows use `SplitterHeightPt` and `SpacerHeightPt` in the same way: Core and the worksheet normalise to the same value, so the two cannot disagree.

**Slots and projected children:** R3.4 orders events within each lane by visible row position (extended by parent/child display position in R5.3), then assigns consecutive effective stack values `0, 1, 2, …`. Visible sparse or contradictory values cannot create empty height. The geometry model still compacts sparse effective values and permits duplicate effective values for imported/legacy compatibility. Multiple events assigned the same effective value use the same vertical centre, allowing sequential or overlapping events on one line.

A **projected child creates no lane and consumes no lane height.** It renders on its parent's lane, and several children may overlap on that one lane, distinguished by horizontal date geometry, Type, style, z-order and label. `StackIndex` remains an internal deterministic ordering concept but **never drives lane-height growth**.

**Slot placement within the lane (ADR-0034 D2):** the content block — the slots plus their inter-slot `StackGapPt` gaps — is centred between the two paddings, which are both real insets. `slotTop = laneTop + LanePaddingTopPt + free/2` where `free = max(0, laneHeight − LanePaddingTopPt − LanePaddingBottomPt − blockHeight)`. A single 8pt slot in an 18pt row with 3pt paddings lands at `top = 5` with its centre the row's own centre (9); a block that already fills the lane (`free = 0`, e.g. parent + one child at 8 + 2 + 8 = 18) is unmoved. `Splitter`/`Spacer` lanes fill their fixed height whole and carry no stack content to centre.

**When content does not fit:** if several projected children cannot be kept legible within the fixed height, the scene emits a warning or refuses. It **never grows the lane**. Growing the lane is the defect this section exists to prevent, and the condition is now reported instead of silently accommodated.

**Style:** transparent entity with optional horizontal separator.

**Labels:** lane description may be represented by the first/parent row in the data panel; it is not automatically duplicated in the plot.

**Validation:** stable lane ID and non-negative effective stack indices. Duplicate effective indices are valid. Same-stack overlap is rendered using deterministic subtype/sort/ID z-order and may produce a non-blocking ambiguity warning; it is never silently moved. A negative visible compatibility value remains a cell-validation error but never supplies layout geometry.

**Tests (revision 8):** generated indices independent of visible compatibility values; single/multiple generated slots; duplicate/sparse effective compatibility values; several events sharing one slot; mixed bars/diamonds; reordered rows; same-stack overlap; **exact equality of every visible lane-owning row's lane bounds with its measured Excel row bounds**; **a projected child creating no lane and consuming no height**; **lane height unchanged when content exceeds the fixed height, with the documented warning**. The former "automatic growth" test is **deleted**, not weakened.

## 10. Splitter or section header

**Purpose:** visually separate and name groups such as work packages.

**Source:** `Type=Splitter`, `Description`, ordering, optional parent relationship.

**Geometry (owner ruling 2026-11-19, [ADR-0068](adr/0068-the-copy-composes-with-the-live-geometry-rules.md)):** occupies a complete lane across the **plot**. It has no date geometry. Height is `SplitterHeightPt`. The band spans the plot's left edge to its right edge and the full `SplitterHeightPt` of the lane, at `ZLayer.Section` (30); the band never paints the data panel, which is the table rather than the lane. The band is a fill only: it draws no border and no rule (owner ruling 2026-11-27, ADR-0074). A `Splitter` occupies its own lane: a shared `LaneId` does not merge it into a neighbouring activity's lane.

**Style:** `SplitterFill`, fill only; no border, no outline, no activity fill. The style is the code-owned `Splitter` preset, so a change to the `SplitterFill` token changes the rendered band.

**Labels:** supported positions are `PlotCentre`, `Both`, and `None`; the default is `PlotCentre` (owner ruling 2026-11-13, R5.18l). `DataPanelLeft` is **not** offered: a section heading tucked into the data panel's left edge reads as a cell value rather than as a band over the chart, and `Both` is the supported way to have a label on both sides. The builder refuses `DataPanelLeft` for a splitter with its typed `UnsupportedLabelPosition` rather than drawing the band and silently dropping the label, and the row's blank position resolves to the type's own preset default — never to a literal in the scene builder, which is what kept asking for a position the catalogue had stopped offering. `Both` deliberately creates two scene text entities with stable role-derived IDs (`splitter-label` and `splitter-label-plot`); the panel-side one is suppressed rather than emitted at zero width when there is no panel. A blank `Description` renders the band and no label.

**Validation/tests:** no required dates, deterministic group placement, export span, expand/collapse interaction where supported.

## 11. Spacer

**Purpose:** add deliberate vertical separation without a visible event.

**Source:** `Type=Spacer` and optional named spacer size.

**Geometry:** blank lane of `SpacerHeightPt`. No plot shapes other than background/bands continuing through it.

**Style/labels:** no foreground fill, border, or label unless a later approved design says otherwise.

**Validation/tests:** dates ignored with warning, height range, plot band continuity, no exportable foreground shape.

## 12. General span activity

**Purpose:** shared geometry contract for planned, actual, baseline, procurement, delay, and custom spans.

**Source:** `Start`, `Finish`, `LaneId`, `StackIndex`, `Description`, `StyleKey`, and `LabelPosition`.

**Geometry:** use the shared inclusive span rule, clip to the plot, and create a rectangle centred on the stack band. Height is the resolved activity-height token. A one-day activity has exactly one day of width and must not collapse to zero.

**Style:** resolved by subtype. Fill and outline are explicit; no renderer defaults.

**Label positions:** `Auto`, `Left`, `Right`, `Inside`, `None`. Manual value wins. `Auto` tries Right → Left → Inside. When no `Auto` candidate accepts the full text, the widest-gap truncation fallback in §22 applies. (`Above` and `Below` were removed in revision 8; see §22.)

**Clipping:** use visible rectangle bounds for label candidates. An arrow or continuation glyph is not shown unless later approved.

**Validation/tests:** missing/reversed dates, one day, off-range/clipped range, minimum visible width, label candidate order, stack alignment, all renderer representations.

## 13. As-planned activity

**Purpose:** represent the planned programme span.

**Base:** general span activity.

**Default style:** `PlannedFill`, `PlannedOutline`, standard outline, standard activity height. Label uses `DefaultText` and `Auto` unless explicitly set.

**Overlap rule:** may occupy the same lane and dates as actual/baseline events. Different `StackIndex` values separate them vertically; equal values deliberately share the same line. It is not shortened, moved, or hidden because another subtype overlaps.

**Tests:** style-token mapping, planned/actual same-lane overlap, label side, Excel/PNG colour equivalence.

## 14. As-built activity

**Purpose:** represent the actual execution span.

**Base:** general span activity.

**Default style:** `ActualFill`, `ActualOutline`, standard outline and activity height.

**Critical relationship:** critical child intervals reference this or another parent by `ParentId`; critical geometry is not encoded as ad-hoc red formatting on the activity.

**Tests:** style-token mapping, multiple critical children, clipped actual, stable parent/child IDs.

## 15. Baseline activity

**Purpose:** represent an approved baseline distinct from current planned/actual data.

**Base:** general span activity.

**Default style:** `BaselineFill`, `BaselineOutline`, standard outline and activity height.

**Overlap rule:** same as planned/actual. The user selects its stack band; the renderer does not infer which bar belongs above another. Equal stack values intentionally share the same line.

**Tests:** baseline style, three-way lane stack, unchanged ordering after sort/refresh.

## 16. Critical interval

**Purpose:** identify one or more critical portions of a parent activity.

**Source:** `Type=Critical`, `Start`, `Finish`, `ParentId`, optional `LaneId`; the parent supplies lane/stack when omitted.

**Geometry (revision 8 — filled rectangle, ADR-0027; geometry independence revised 2026-09-30; vertical placement revised by ADR-0034 D3, owner ruling 2026-10-02):** the critical interval is an **ordinary span**. Apply the inclusive span rule to **its own Start and Finish** and clip to the plot. It is **not** clipped to, or otherwise constrained by its parent's span: it may be shorter than, equal to, or longer than its parent, and an interval lying wholly outside its parent is still drawn. The bar is a **filled rectangle** whose height is **half the predetermined `ActivityHeightPt`** (not the parent's resolved height), **top-aligned with the top edge a full-height activity in its slot would have** rather than centred on the slot — the one entity ADR-0034 exempts from centring, so the 4pt rect and its 8pt parent read as one band when the child overlays it. It is filled with `CriticalFill` (`#FF0000`, the same red as `CriticalStroke`). `CriticalLinePt` is retired and no replacement token exists, so there is nothing to configure. The rectangle **is** the host object: Excel, PowerPoint and raster each draw the primitive they are given, and **no renderer reinterprets it as a line**. This replaces revision 6's rule that the rect was a bounds carrier and every renderer drew a line along its top edge — that rule was never implemented by any of the three. Multiple critical intervals may project onto one parent. The bar consumes no lane height. The **parent link still governs lane membership** (a projected child renders on the parent's lane) but nothing else; a standalone critical span is still invalid unless an approved style explicitly supports it.

**Style:** solid `CriticalFill` (`#FF0000`); a per-row `FillColour` override is **permitted** and replaces the fill. `CriticalLinePt` is retired and no replacement token exists, so there is nothing to configure. It must remain visually above the body and below labels/milestones.

**Labels:** none by default. A critical milestone is a milestone subtype, not a zero-length interval.

**Validation:** parent exists and is a span; the Critical Interval parent relationship is acyclic; start ≤ finish. The parent link is checked for **existence and acyclicity only** — the interval is deliberately **not** required to intersect its parent, and no out-of-parent warning or clip exists (owner ruling 2026-09-30). Out-of-**plot** portions warn and clip per the plot policy.

**Tests:** multiple disjoint/adjacent/overlapping children, plot clipping, top-alignment with the activity shape's top edge (ADR-0034 D3; every other shape stays slot-centred), half height, fill (preset and override), z-order, missing parent, acyclicity, and an interval lying wholly outside its parent.

## 17. Delay event

**Purpose:** highlight a delay period as an explicit event rather than inferred schedule logic.

**Base:** general span activity.

**Default style:** `DelayFill`, critical/red outline, `DelayText`, standard activity height. `Inside` is the named style's default label position, not merely the first `Auto` candidate: it is evaluated once and never re-entered. If the text does not fit inside, the remaining cascade is Right then Left — `Inside` is not retried — and the text changes to `DefaultText` outside the red body. The Delay Event's style default therefore overrides the general span cascade in §12.

**Semantics:** dates and description are supplied by the user. The add-in does not calculate responsibility, causation, or entitlement.

**Tests:** inside/outside text-colour switch, narrow delay bar, overlap with actual/critical events, explicit manual label position.

## 18. Procurement activity

**Purpose:** distinguish procurement/manufacture periods from solid construction activities.

**Base:** general span activity.

**Default style:** transparent/white background with diagonal hatch and outline using the selected planned/actual/baseline colour family. Hatch angle is 45 degrees, pitch is `HatchPitchPt`, and stroke width is `HatchLinePt`.

**Renderer rule:** the scene defines hatch angle, pitch, line width, clip rectangle, and colour. Excel/export may use a native pattern only if the compatibility test proves equivalent bounds and adequate appearance; otherwise emit editable clipped hatch lines as group children. PNG uses the same scene parameters and the export-parity rule below.

**Foreground and background (ADR-0077).** A pattern fill has two colours: `FillColour` is the hatch (pattern foreground) and `HatchBackgroundColour` is the pattern background (white by default for procurement). A solid fill has one colour, `FillColour`. Excel maps the pattern's `ForeColor` from `FillColour` and `BackColor` from `HatchBackgroundColour`; the raster fills the background and then draws the hatch in the foreground. A hatched style with no explicit background uses white. The live writer sets the fill **type** before the two colours, because the host replaces the colour pair when the fill switches to a pattern (live defect 2026-11-28: the copy-editable hatch kept the host's default colours while the PNG showed the style's).

**R4.6 Step-0 probe (2026-09-28), host-confirmed.** The native pattern facility is `FillFormat.Patterned(MsoPatternType)`, and `msoPatternLightDownwardDiagonal` / `msoPatternLightUpwardDiagonal` / `msoPatternDiagonalCross` are distinct members, so forward, backward, and cross are each expressible. **`MsoPatternType` has no member controlling pitch or line width, so `HatchPitchPt` and `HatchLinePt` are not honoured by the native pattern.** This is the "compatibility test" the rule above refers to, run: it does not prove equivalence, so the deviation is recorded for R8.3's equivalence policy rather than approximated, and §18's group-children alternative remains the fallback if R8.3 rejects it. An unmapped `GanttHatchPattern` member is **refused** (thrown), never drawn as the nearest pattern.

**Export parity (R8.3 R2, owner ruling 2026-11-28).** The native pattern is a fixed device-pixel tile, so it does not grow with DPI. A 300-DPI PNG that scaled `HatchPitchPt`/`HatchLinePt` through the export transform therefore drew a hatch several times coarser than the plot on the same bar (live report: the copy-editable shapes showed a fine hatch, the PNG a coarse one). The raster now converts both tokens at the 96-dpi baseline — 4 pt becomes 5.33 px and 0.5 pt a one-pixel line — so a PNG placed beside the chart shows the same pixel density and line weight. The tokens keep their meaning as the tile's nominal size at the host's screen baseline; the raster is the only channel that can honour them and now interprets them the way the host draws them.

**Labels:** subtype style may place description Inside when contrast is sufficient; otherwise general `Auto`.

**Tests:** each colour family, hatch clipping/spacing, narrow spans, group editability, Excel/PowerPoint/PNG visual comparison.

## 19. Custom activity

**Purpose:** support an approved named style without changing geometry code.

**Base:** general span activity.

**Style:** `StyleKey` is required and must resolve to a stored named style. An unknown key is a validation error; the renderer must not invent or fall back silently.

**Shape extensions:** optional tail/head markers are permitted only when the named style schema explicitly defines them. Their geometry becomes separate scene primitives and tests.

**Labels/tests:** use general span rules; test unknown style, resolved colours/markers, export group order, and no arbitrary custom code execution.

## 20. General milestone diamond

**Purpose:** represent an event occurring on one date.

**Source:** event date in `Start` or the approved milestone-date field, plus lane, stack, description, style, and label position.

**Geometry:** build a four-point polygon—not a rotated square—centred at the date X and stack-band centre Y:

```text
top    = (centreX, centreY - size/2)
right  = (centreX + size/2, centreY)
bottom = (centreX, centreY + size/2)
left   = (centreX - size/2, centreY)
```

`size = MilestoneSizePt`. This makes the tip-to-tip bounds exact and consistent across Excel, PowerPoint, and PNG.

**Label positions:** `Auto`, `Left`, `Right`, `None`. `Inside` is invalid at the initial minimum size. `Auto` tries Right → Left, testing the full bounds. With no vertical candidate left, a milestone boxed in on both sides **suppresses its label** under the §22 nothing-to-place outcome rather than escaping above or below its shape.

**Clipping:** a centre outside the plot suppresses the diamond with a warning. A centre exactly on an edge is permitted; the marker is clipped to the plot/export policy defined in the work item.

**Tests:** exact tips/bounds, each position, right-edge flip, same-date stacked milestones, plot-edge policy, editable polygon output.

## 21. Planned, actual, baseline, and critical milestones

All use the general milestone geometry.

| Subtype | Fill | Outline | Default label |
| --- | --- | --- | --- |
| Planned milestone | `PlannedFill` | `PlannedOutline` | Auto |
| Actual milestone | `ActualFill` | `ActualOutline` | Auto |
| Baseline milestone | `BaselineFill` | `BaselineOutline` | Auto |
| Critical milestone | `CriticalStroke` | `CriticalOutline` | Auto |

A milestone does not inherit critical styling merely because it shares a date with a critical interval. Its `Type`/`StyleKey` controls styling.

**Tests:** complete subtype style matrix, equal date/different stacks, label collisions, stable z-order above bars and critical lines.

## 22. Activity or milestone description label

**Purpose:** display the entity description without changing the underlying shape.

**Source:** `Description` or an approved label template. The first release supports explicit safe fields only; it does not execute formulas or arbitrary template code.

**Position precedence:** explicit row value → named style default → `Auto` candidates → deterministic fallback plus warning.

**Candidate geometry:**

- Right: label left = shape right + `LabelGapPt`; vertically centred. **The preferred position** for `Auto`.
- Left: label right = shape left − `LabelGapPt`; vertically centred.
- Inside: centred in the visible rectangle; allowed only when measured text fits the inner bounds. Shown as **Centre** in the Ribbon.
- ~~Above~~ / ~~Below~~: **removed in revision 8** (ADR-0028). Neither is selectable nor reachable through a named style. They existed because a label could sit outside its bar; with the fixed row height of §9, that placement either overlapped the adjacent row or was clipped at the plot edge, and a collision is never resolved by changing row height.

The four delineator corner positions (`TopLeft`, `TopRight`, `BottomLeft`, `BottomRight`) and the splitter positions (`DataPanelLeft`, `PlotCentre`, `Both`) are **retained**: they are the corners of a full-height line, not above/below placements, and §24's delineator cascade depends on them.

**Label box height (owner ruling 2026-11-13).** The box is **one worksheet row less a 1pt inset at the top and bottom** — the code-owned `LabelPlanner.BoxVerticalInsetPt`, resolved once by `LabelPlanner.BoxHeightFor` and used by §23's date labels and by the clipped-date fallback as well, so every row-anchored label on one row is the same height. The inset keeps the box centred on its row while giving it **clearance at both edges**: a box that fills its row exactly shares an edge with the rows above and below, and Excel can then anchor it to the neighbouring row — which is how a label was left on screen after an outline group was expanded before the coalesced refresh ran. It is a structural clearance, not a design default, so it is a constant rather than a metric token and no workbook schema changes.

Candidate acceptance requires containment within allowed chart bounds and no intersection with registered foreground shapes or higher-priority labels, except an `Inside` label may occupy its own parent rectangle. **A label's width is the measured width of its own text, bounded only by the free space available at the chosen position** (ADR-0035 D1/D4, revision 9); the former `MaximumExternalLabelWidthPt` absolute cap is retired. The measurement comes from the **real advance widths of the typography families** (Aptos and Aptos Narrow, Regular and Bold), scaled by the font size, with a **3 percent margin** covering the small difference between a font's declared advances and what the host reports. The margin is a margin, not the limit: the space-based rules are unchanged — a candidate that cannot hold the full text is refused so the cascade continues, the widest-gap fallback truncates with `…` to the gap it measured, and a gap too small for even `…` suppresses the label with one warning.

Placement priority is: explicit manual positions first; then critical milestones, other milestones, delay labels, actual labels, planned labels, baseline labels, procurement/custom labels, date labels, and delineator labels. Within a priority use lane, stack, sort order, then stable ID. If no candidate is clear, use the widest-gap truncation fallback below and emit one warning; do not move labels differently on each refresh.

**Widest-gap truncation fallback.** When no `Auto` candidate accepts the full text, measure the free horizontal space at each of the entity's applicable positions — for a span, `Left`, `Right`, and `Inside` — and place the label at the widest. Free space is the distance from the shape's edge to the nearest obstruction, where obstructions are in-lane shapes, already-placed higher-priority labels, and the `PlotBounds` boundary alike. The label text is cut to the measured width with a single-character ellipsis `…` and exactly one warning is emitted; the font is never shrunk and the text is never wrapped. Equal-width gaps are broken by the entity's `Auto` order, so the placement is stable across refreshes. If every measured gap is too small to hold even the ellipsis, the label is suppressed and exactly one warning is emitted; no position is invented and no label is drawn over an obstruction.

**Text measurement:** use one injected deterministic text-metrics service during scene construction. The service implementation/version/font is pinned for tests. Excel and raster renderers consume the resulting label bounds and do not reselect the side.

**Overflow:** no automatic font shrinking. Apply the approved wrap, ellipsis, or warning policy for that style. External labels may use an approved maximum width.

**Tests:** every position, manual precedence, candidate boundary flip, deterministic collisions, Unicode, long/blank text, renderer bounds equivalence.

## 23. Start-date and finish-date labels

**Purpose:** optionally show dates independently of the description.

**Source:** event Start/Finish and the approved invariant display format `dd/mm/yyyy`, selected by the `DateDisplayFormat` setting and rendered culture-invariantly ([ADR-0016](adr/0016-date-display-format-setting.md)).

**Geometry:** start label anchors Left of the visible bar by default; finish label anchors Right. Explicit positions may use the same external choices as a span label. They are separate scene text entities with IDs derived from the parent event ID and label role. The date box uses the same row-height authority as §22 — one row less a 1pt inset at each edge, from `LabelPlanner.BoxHeightFor` — so a date label, a description label, and the clipped-date fallback on the same row cannot disagree about their height.

**Style:** body font and default text unless a named style says otherwise.

**Validation:** no start/finish date label for a field the event type does not use. A clipped event always displays the **true** date, even when that date falls outside the plot; the off-plot date is never suppressed. The policy is code-owned and resolved in the scene, never inferred per renderer (product owner, 2026-09-26).

**Type-dependent cell vocabulary (owner ruling 2026-10-14, extended 2026-11-13).** The `DateLabelPosition` table cell is one column with two vocabularies, and the row's `Type` decides which one applies: every dated *bar* type (span, milestone) uses the which-date vocabulary (`Auto`/`Both`/`Start`/`Finish`/`None`), while the **delineator** uses the label-position vocabulary of §24's corner set (`Auto`/`TopLeft`/`TopRight`/`BottomLeft`/`BottomRight`/`None`) — it positions its single start-date label (see §24) instead of choosing between two dates it never has. The workbook schema is unchanged; the validator parses the cell per type, so a corner written to a span (not a defined `GanttDateLabelPosition` member) refuses `UnknownDateLabelPosition`, and a which-date-only value written to a delineator (such as `Start` or `Both`) refuses `UnknownDateLabelPosition` as well (it names no corner). **`Auto` and `None` are members of both enums**, so the validator cannot tell which type wrote them and accepts either.

**A Type change resets the cell (R5.23, owner ruling 2026-11-27).** Because the two vocabularies share `Auto` and `None`, their meaning would change silently when a Type edit crosses the which-date ↔ placement boundary. The updater therefore blanks `DateLabelPosition` on that boundary, whatever the token; a value that names only the other vocabulary is cleared the same way on any type. A token that names neither vocabulary is left for the validator, never deleted by the updater.

**The default is no date labels, and `Both` is the explicit both-dates choice (owner ruling 2026-11-13).** A blank cell — and a stored `Auto`, kept only so a pre-ruling workbook parses — resolves to the **type default**, which is `None` for every date-bearing type: a bar or a milestone shows no dates until the user asks for one. `Both` emits the start and the finish label together and is offered only to a span; `Finish` and `Both` are excluded for a `StartOnly` type, which reads no finish date. The ribbon presents the clear item as **Default** rather than `Auto`. This changes the visible default (bars no longer show two dates), which is why the reference scene's canonical fixture names `Both` and `Start` explicitly on the two rows that keep the §23 labels represented.

**Tests:** display formats, clipping policy, same date, independent visibility, collision with description label, stable IDs, per-Type option projections (including the delineator's corner set).

## 24. Vertical delineator line and label

**Purpose:** mark a significant date across the complete Gantt plot height.

**Source:** `Type=Delineator`, the single event date in `Start`, description, style, stroke override, and label position. `Finish`, `LaneId`, and `StackIndex` are not read for geometry.

**Creation workflow:** the user selects `Delineator` directly from the Type dropdown (R2.8's inserter with the catalogue preset `DefaultDelineator`); on confirmation it adds one visible table row with a generated stable ID. The successful row commit schedules the coalesced refresh; it does not format a shape directly.

**Editing/removal:** changing the row's `Start`, `Description`, `LabelPosition`, `StrokeColour`, or `Visible` schedules refresh after commit. The `StyleKey` cell is engine-owned and always carries `DefaultDelineator`. **Remove Selection** deletes a selected valid delineator row after the standard confirmation/undo policy (R2.7a), then schedules refresh. Direct click-to-draw interaction on the chart is excluded from the first release.

**Geometry:** X is the exact date position. The line runs from `PlotBounds.Top` **lifted `PlotBandHeaderOverlapPt` up into the header row** (ADR-0037 D1) to the plot's **closing boundary** — `PlotBounds.Bottom` plus the live-anchoring overhang of §7 (ADR-0038 D2), which is zero when `ChartAnchorRowHeightPt` is `0`. The title, data and time-header bands are excluded: the line reaches only a sub-row amount into the header, never through the title or period bands. Width is the `DelineatorLinePt` metric through the `DefaultDelineator` preset; the preset's stroke, dash, width and text are edited in Theme settings.

A delineator is a **plot-spanning shape** and shares the bands' and the plot edge lines' vertical span at BOTH ends, so that all of them stretch together on a row insert at either end. Measured live 2026-10-04 (`scripts/probe-delineator-top.ps1`): with its top exactly on the header/body boundary, a row added at the top of the body moved the line by `TopDelta +15.75` with `HeightDelta 0` — it **slid**, while the bands beside it stretched correctly.

**The two ends are deliberately independent and must not be "symmetrised."** The top lift is **unconditional**: it reaches into an existing row, needs no reservation, and works with no anchor row at all. The bottom extension is **conditional on the anchor row**, because only a reserved row can create the cell anchor below the insert point. Tying the top to the anchor row would leave the line sliding again whenever the anchor row is configured to `0` — the opposite of what that token is for.

Its **label corners still resolve against `PlotBounds`**, at both ends — extending that box would drag every corner label with it.

**Style:** the `DefaultDelineator` preset (`DelineatorStroke`, `DelineatorLinePt`, dash and text colour), edited on the Theme dialog's Entity styles tab. A row `StyleKey` is never honoured; the engine writes the preset into the cell. Line stays below activity bodies but remains visible in uncovered plot areas.

**Label positions:** `Auto`, `TopLeft`, `TopRight`, `BottomLeft`, `BottomRight`, `None`. `Auto` tries TopRight → TopLeft → BottomRight → BottomLeft. The label box is offset by `LabelGapPt` from the line and contained within chart bounds. The label carries the resolved `DefaultText` description-label style — the same predetermined style every other description label carries (`SceneBuildRequest.LabelStyle`), never the line's own style — and follows §22's overflow rule: a description that measures wider than its corner's available width is clipped with an ellipsis to that width with one `LabelTruncatedToFit` warning, and a request with no resolved label style emits no label, exactly as the span and splitter label passes do. Orientation is horizontal initially; rotated text requires a later approved style token and tests.

**Date label (owner ruling 2026-10-14).** The delineator also renders its `Start` date (`dd/mm/yyyy`, the §23 invariant) as a second text entity, `text {row}:date-start` — the same role-ID scheme the bar date labels use (`DateLabelBuilder.StartRole`), so the identifier stays one family. The cell is the same `DateLabelPosition` column; for the delineator it carries this section's corner vocabulary `Auto` / `TopLeft` / `TopRight` / `BottomLeft` / `BottomRight` / `None` (R5.14 D6), not the which-date vocabulary a span or milestone carries (§23). `Auto` tries the same corner order as the description label. The date label is planned **after** the description label with the same occupant avoidance — it avoids the line's ends, the title, the panel, the time scale, and **the description label's box**; both labels share one stack slot, which advances by the taller box. Alignment mirrors the description label: left corners right-align against the line, right corners left-align away from it. A date label is **never ellipsised** — a truncated date is not a date — so a corner too narrow for the full `dd/mm/yyyy` text is declined (`DateLabelSuppressedCode`), not clipped; the description label's §22 overflow rule does not apply to it. `None` suppresses the date label only; the description label is unaffected.

**Multiple delineators:** same-date lines are drawn once per resolved line style when identical; distinct labels are stacked deterministically with `StackGapPt`. Near-date labels use normal collision checks and may flip side. The date label of each row stacks with its own description label only (the shared slot above), never with another row's labels.

**Validation:** `Start` is required and must be within or on the plot range; blank description is allowed only when label is `None`. A populated `Finish`, `LaneId`, or `StackIndex` is retained but produces a non-blocking “not used by Delineator” warning so data is never silently deleted. The Type-change updater follows the same rule (R5.23 R4): it retains those three on a change into `Delineator`, so the warning is the only effect.

**Tests:** Type dropdown creation, Start-only date semantics, ignored-field warnings, no render before Refresh, edit/remove/visibility workflow, full plot height, exact X, every label corner, left/right plot edge, same-date stacking, z-order behind bars, preset style (the `DefaultDelineator` preset is the only style; no custom style applies), and export equivalence.

## 25. Optional legend

**Purpose:** explain the styles used in the current visual.

**Status:** optional first-release entity; hidden by default unless the product owner approves it.

**Source:** only style categories actually visible in the scene, in fixed category order. It must not reproduce the legacy configuration sheet. Supported `LegendPosition` values are `Right` and `Bottom`; blank uses `Right`.

**Geometry:** a bounded group outside the plot but inside `ChartBounds`, placed according to `LegendPosition`. It reuses miniature body/marker primitives and text labels.

**Style:** derived from the exact resolved tokens used by entities.

**Validation/tests:** no duplicate entries, stable order, correct representative symbol, bounds included in export ratio, editable child shapes.

## 26. Validation and warning indicators

**Purpose:** explain bad data without corrupting the chart.

**Live-only rule:** validation indicators may highlight cells or appear in a Ribbon/dialog warning list. They are not included in editable or PNG exports unless an explicit diagnostic-export feature is approved.

**Behaviour:** blocking errors prevent scene replacement and leave the last valid chart unchanged. Warnings permit rendering and are sorted by severity, row, field, then code.

**Style:** `WarningFill` or accessible equivalent; original cell formatting must be restorable.

**Tests:** blocking/no-mutation, warning/render, deterministic order, restoration after correction, export exclusion.

## Ownership, editability, and refresh

- Live shapes are generated artifacts. Direct manual formatting of them is not a persistent input and may be overwritten on Refresh.
- User changes persist through table fields, Ribbon style settings, or approved named styles.
- Editable export and PowerPoint shapes are unlocked normal Office shapes; every rectangle, diamond, line, and label can be selected after ungrouping.
- The live renderer writes two ownership members on every shape it creates: the shape **name**, which is the stable scene primitive identifier, and the shape **alternative text**, which carries the ownership tag `GanttCreator.Owned.v1:{hash}`. The alternative-text member is the carrier because the Excel shape object has no `Tag` member (ADR-0019).
- Refresh touches only shapes whose alternative text carries a valid `GanttCreator.Owned.v1:` tag.
- Unknown or malformed ownership tags are reported; unowned shapes are never deleted.

## Entity-to-renderer equivalence

| Entity | Live worksheet | Editable composition / PowerPoint | PNG |
| --- | --- | --- | --- |
| Data panel/header | Excel cells | rectangle/text/line shapes | raster primitives |
| Title/time headers | cells or owned shapes per approved renderer | grouped native shapes | raster primitives |
| Bands/grid/frame | owned shapes or cell formatting under one policy | native shapes | raster primitives |
| Activity/delay | rectangle shapes | rectangle shapes | raster rectangles |
| Procurement | pattern or editable hatch group after compatibility proof | editable hatch group | clipped raster hatch |
| Critical interval | **rectangle** | **rectangle** | filled rectangle |
| Milestone | diamond auto-shape at the polygon's bounding box | diamond auto-shape | raster polygon |
| Labels | text box shapes | text box shapes | raster text at scene bounds |
| Delineator | line plus text box | line plus text box | raster line/text |
| Validation indicator | live cells/dialog only | excluded | excluded |

If a renderer cannot represent a primitive faithfully, implementation stops for an ADR. It must not silently substitute a flattened image in the editable composition.

### Per-entity field contract

The table above states which **representation** each entity takes in each
renderer. This one states what a renderer must **read** to produce it, and
what it must translate. "§Shared" means the nine items every entity already
has in "Shared entity contract"; this table adds only what is row-specific,
so the two cannot drift into a duplicate contract.

| Entity | Scene primitive and role ID | Required fields beyond §Shared | Live worksheet | Editable / PowerPoint | PNG | Translation |
| --- | --- | --- | --- | --- | --- | --- |
| Data panel/header | chart: `rect chart:header-cell:{column}`, `text chart:header-text:{column}`, `line chart:panel-border-v:{index}`; row: `rect {row}:panel-cell:{column}`, `text {row}:panel-text:{column}` | `Bounds`, `From`/`To`, `Text`, `TextBounds`, `Alignment`, resolved panel/header/`DefaultText` styles, and **three** z-layers: `ZLayer.Background` (0) for body cell fills, `ZLayer.Label` (70) for body cell text, and `ZLayer.Frame` (80) for the header cells, the header text, and every shared border line | **Excel cells — draw no shapes** | rectangle/text/line shapes at the measured cell bounds | raster primitives | the scene primitives exist for the **export** composition; the live renderer must not draw them over the visible table. **No committed scene contains these primitives** — the panel theme is optional and the reference build omits it, so the golden contains no panel primitive. This row is nevertheless exercised: the `EquivalenceThinSliceTests` data-panel field and z-layer tests assert it against `SceneBuilderTests.BuildSceneWithPanel()`, a panel-bearing build that never touches the golden |
| Title | `rect chart:title-band`, `text chart:title-text` | `Text`, `TextBounds`, `Alignment` (centred), `Bounds`, resolved title style, `ZLayer.Title` | cells or owned shapes per approved renderer | grouped native shapes | raster primitives | a hidden title (`ShowTitle=false`) emits **no** primitives; do not draw an empty band |
| Year header | `rect chart:year:{yyyy}`, `text chart:year:{yyyy}:label` | `Bounds`, `Text`, `TextBounds`, `Alignment` (centred), resolved year style, `ZLayer.Frame`; **no lane/stack keys** | cells or owned shapes per approved renderer | grouped native shapes | raster primitives | a year too narrow for its label emits the rectangle but **no** label primitive; do not re-add the text |
| Period header | `rect chart:period:{yyyy-MM-dd}`, `text chart:period:{yyyy-MM-dd}:label` | as Year header, resolved period style | as Year header | grouped native shapes | raster primitives | same suppression rule |
| Bands/grid/frame | `rect chart:background`, `rect chart:band:{index}`, `line chart:grid:{yyyy-MM-dd}`, `line chart:grid:edge:{left,right}`, `line chart:plot:bottom`, `line chart:plot-closing`, `line chart:frame:{top,bottom,left,right}` | `Bounds`, `From`/`To`, resolved background/band/grid styles, `ZLayer.Background`/`AlternateBand`/`Grid`/`Frame`, the scene's derived `ChartBounds` | owned shapes or cell formatting under one policy | native shapes | raster primitives | chart-owned: never a row-reconciliation deletion candidate. **`chart:plot-closing` is new in revision 10** (ADR-0038 D3): it closes the plot at the data boundary and is a SEPARATE entity from `chart:frame:bottom`, which still closes the chart at its padding-row margin. It is emitted only when `ChartAnchorRowHeightPt > 0`; do not synthesise it when the overhang is absent. **The live `chart:frame:*` rules are drawn on the union of the chart's rectangle and the measured visible-table rectangle** (ADR-0048), so they enclose the title and the table as well as the plot; `chart:background` and the bands are NOT, because a background over the table would paint the user's cells. **An interior grid line is identified by the date its band ENDS on, and a plot edge by which edge it is — never by its x position** (see the identifier-scope note below) |
| Activity/delay | `rect {row}:bar` | `Bounds` (already plot-clipped), `Style` fill + stroke + width, no hatch, `ZLayer.ActivityBody`, lane/stack order keys | rectangle shapes | rectangle shapes | raster rectangles | draw the clipped rectangle; do not recompute the span from dates |
| Procurement | `rect {row}:bar` with `HatchPattern` | as Activity/delay, plus `HatchPattern` and its pitch/line tokens | **unresolved** — native pattern or editable hatch group | editable hatch group | clipped raster hatch | host representation is `unknown` until the R4.6/R8.3 compatibility proof; do not choose one here. **The hatch field is also unexercised**: the reference style set resolves `HatchPattern` to `None` for every style, so no committed scene primitive carries a hatch. Assert the scene fields, not a hatch value |
| Critical interval | **`rect {row}:critical`**, height = **half the predetermined `ActivityHeightPt`** | `Bounds` (already plot-clipped from the row's **own** Start/Finish, **top-aligned** with the top edge a full-height activity in the same slot would have, height = `Style.ActivityHeightPt / 2`), `Style` **fill** (`CriticalFill` = `#FF0000`), `ZLayer.CriticalOverlay` | **rectangle** | **rectangle** | filled rectangle | **the scene rect IS the host object** (revision 8, ADR-0027). Every renderer draws the filled rectangle it is given; no renderer reinterprets it as a line. Revision 6 required the opposite — a line along the rect's top edge — and no renderer implemented that. **Do not read the parent.** There is no parent in the scene request: the horizontal extent comes from the row's own dates and may be shorter than, equal to, or longer than the parent's span, and the vertical extent is the predetermined half-height placed at the **slot's** activity top, not the parent's. A renderer that **clips to** a parent bar is implementing a rule that was removed on 2026-09-30. It must **not** re-centre the rect on the slot either: the top edge is contractual (ADR-0034 D3), and it is the parent's *lane* the child shares, never the parent's own bounds |
| Milestone | `polygon {row}:marker`, four points | `Points` (exactly four), tip-to-tip = `MilestoneSizePt` on both axes, `Style` fill + stroke, `ZLayer.Milestone` | diamond auto-shape at the points' bounding box | diamond auto-shape | raster polygon | the four points are the *source*; the host object is a diamond auto-shape placed at their bounding box. The renderer must **refuse** a polygon that is not a symmetric axis-aligned diamond rather than approximating it — see "Milestone host object" below |
| Description/date labels | `text {row}:label`, `{row}:date-start`, `{row}:date-finish` | `Text`, `TextBounds` (already measured), `Alignment`, `Style` (`DefaultText`/`DelayText`), `ZLayer.Label`, lane and stack order keys **present** | text box shapes | text box shapes | raster text at scene bounds | the label **side is already resolved into `TextBounds`**; do not re-measure, re-truncate, or reselect a side |
| Delineator | `line {row}:delineator` + `text {row}:delineator-label` + `text {row}:date-start` | line: `From` at `PlotBounds.Top` **lifted by `PlotBandHeaderOverlapPt`** (ADR-0037 D1, into the header row) and `To` at the **closing boundary** (ADR-0038 D2 — `PlotBounds.Bottom` plus the overhang, zero when `ChartAnchorRowHeightPt` is `0`); the two ends are **independent** — the top lift is unconditional, the bottom is not — and both may sit slightly outside `PlotBounds`; `Style` stroke + width, `ZLayer.Delineator`. description label: `Text`, `TextBounds`, `Alignment`, `Style` (`DefaultText`), `ZLayer.DelineatorLabel`, **no lane/stack keys**; date label: `Text` (`dd/mm/yyyy`), `TextBounds`, `Alignment`, `Style` (`DefaultText`), `ZLayer.DelineatorLabel`, **no lane/stack keys** — both labels' corners resolve against `PlotBounds`, NOT the lifted ends, and the two labels share one stack slot (§24) | line plus text boxes | line plus text boxes | raster line/text | a same-date pair emits **one shared line** but **one label per row**; the line's owner may be a `Rows` set, so a membership change is remove-then-recreate, never in-place |
| Validation indicator | **none** | none | cells/dialog only | **excluded** | **excluded** | the model carries no primitive; a renderer must not invent one |
| Legend (§25, optional) | **none today** | none | not built | not built | not built | an optional, product-owner-gated feature with no scene primitive yet |

Five notes that govern the whole table:

- **The panel row is exercised against a panel-bearing build, not the golden.**
  Panel primitives are emitted only when a `PanelTheme` is supplied, and the
  canonical reference scene does not supply one — so the committed golden
  contains no panel primitive. The `EquivalenceThinSliceTests` data-panel field
  and z-layer tests therefore assert this row against
  `SceneBuilderTests.BuildSceneWithPanel()`, a purpose-built scene that adds only
  the panel and never changes the golden. The contract and its coverage are both
  real; only the golden is panel-free.
- **The procurement hatch is unexercised too.** The reference style set resolves
  `HatchPattern` to `None` for every style, so no committed scene primitive
  carries a hatch. A test may assert the procurement row's other scene fields,
  but it may not assert a hatch *value* until a scene resolves a non-`None`
  pattern. This is separate from the row's host representation, which is
  `unknown` until the R4.6/R8.3 compatibility proof.
- **Identifier scope.** The role suffix and the `{placeholder}` structure are
  contractual, because the identifier is the shape name and the reconciliation
  key. The *formatting* of an interpolated value is not — but *which value*
  stands in for the placeholder is: it names the entity, never its position.
  `chart:period:{yyyy-MM-dd}` is the date the band ends on,
  `chart:grid:{yyyy-MM-dd}` that same date for the interior line closing the
  band, and `chart:grid:edge:{left,right}` / `chart:frame:*` name the edge.
  Interpolating a width-derived coordinate here (`chart:grid:{x}` before
  2026-11-20) renamed every grid line whenever the plot's width changed, so a
  column toggle deleted and re-created the whole grid — 446–1325 ms for a control
  whose whole job is to change the plot's width. Changing an interpolated value
  still renames every affected shape, so it remains an owned-set replacement and
  a golden regeneration with a stated reason, never a cosmetic edit.
- **Ownership inputs.** The scene supplies `OwnerId` and the role-derived
  `PrimitiveId`; the `GanttCreator.`-prefixed ownership tag is written by the
  shape-write adapter, not by the scene.
- **Grouping is out of scope here.** `SceneGroup` membership and child order
  belong to the editable-export work. Their absence from this table means "not
  yet specified", not "not required".
- **Milestone host object — why a diamond auto-shape, not a freeform.** The
  scene models a milestone as a four-point `ScenePolygon`, but the live Excel
  object is a **diamond auto-shape placed at that polygon's bounding box**. This
  was changed from a freeform after measurement, not preference (R4.5, Office
  `16.0.20326.20158` x64). `BuildFreeform` stores each vertex on a whole-EMU
  grid, so a freeform's span lands **+1 EMU** (1 EMU = 1/12700 pt) off the scene
  value — measured at +1.005, +0.993, +1.017, +0.969 and +0.969 EMU across exact
  spans of 10, 20, 37.5, 100 and 253 pt, i.e. a **fixed one-unit quantisation,
  not drift** (constant across a 25× size range). A diamond auto-shape is
  *derived* from its `Left`/`Top`/`Width`/`Height` box rather than storing
  absolute vertices, and measured **0.000 EMU at every span**, so it is exact
  and the milestone row needs no tolerance of its own: `GeometryMath.Epsilon`
  governs every family. A polygon that is **not** a symmetric axis-aligned
  diamond is **refused** with a typed refusal, not approximated — a rotated or
  skewed quadrilateral is not a diamond, and silently drawing it as one would
  break the "renderers consume resolved primitives" rule.
- **Cross-renderer fidelity tolerances (test acceptance only, CR11).** The
  four-output comparison (live Excel, editable group, direct PowerPoint transfer,
  decoded PNG) is acceptance evidence, not a production check: the production
  `PowerPointPasteValidator` stays structural (count, one `msoGroup`, bounds).
  Tolerances reuse existing constants and invent no new numbers: scene-to-scene
  geometry is exact (`GeometryMath.Epsilon`); live non-host-owned shapes match
  within `GeometryMatchTolerancePt` (0.01 pt) per axis; host-owned extents
  (full-height bands/delineators, full-width frame rules) allow
  `HostResizeTolerancePt` (0.5 pt) on the stretched axis only; fill/stroke
  colours, text content and z-order sequence are exact in every output. PNG
  dimensions and 300-DPI density are exact; no live pixel comparison is made.
  Live runs use the sole `supported` matrix row (`runner-primary`) only. The
  procurement hatch's host representation remains `unknown` and is excluded
  from pass/fail until proven.

## Minimum visual reference fixture

The golden/reference fixture must contain:

- planned, actual, and baseline spans on one lane;
- two disjoint critical intervals on an actual span;
- a narrow delay event with an external fallback label;
- each procurement hatch colour family;
- planned, actual, baseline, and critical milestones, including two on one date;
- three stacked events on one lane;
- left/right-clipped activities;
- each manual label position and at least two `Auto` flips;
- two same-date delineator labels and one near the right boundary;
- a splitter, spacer, title, partial first/last period, and cross-year header;
- long text, Unicode text, and one non-blocking warning;
- an unrelated manual Excel shape proving ownership isolation.

This one fixture does not replace focused unit tests. It is the common visual comparison across Excel, editable paste, PowerPoint, and PNG.

## Explicitly unsupported until approved

Do not implement or infer:

- dependency arrows or logic links;
- percent-complete/progress fills;
- current-date/status line separate from a user delineator;
- weekends/holiday calendars;
- automatic CPM or delay-liability calculations;
- free dragging of live shapes as a data-edit mechanism;
- arbitrary formulas/scripts in labels;
- automatic font shrinking;
- 3D effects, shadows, gradients, animation, or theme-dependent colours;
- renderer-specific label placement or geometry corrections.

Adding one requires a work item, entity-contract amendment, tests for every renderer, and product-owner approval.
