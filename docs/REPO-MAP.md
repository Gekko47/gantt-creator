# Repository map

Navigation only; [AGENTS.md](../AGENTS.md) retains requirement precedence. Verify current source before editing.
Source-reviewed 2026-10-31; this date does not detect subsequent or uncommitted changes.

| Project | Current responsibility and entry points |
| --- | --- |
| [AddIn](../src/GanttCreator.AddIn/) | Lifecycle: AddInHost; Ribbon: GanttRibbon / RibbonStateService (time-scale dropdown whose Month rows carry the label form, margin combobox, plot-width display; the R5.5 **Labels** group carries the per-row description-label dropdown (`ddnDescriptionLabel`, labelled by a `Description label` row label; item list projected from the selected row's `Type` at query time, gated on exactly one resolved body row; the parallel date-label dropdown shares the group and likewise projects from the row's `Type` — which-date choices for span/milestone rows, the delineator's corner set (R5.14 D6)); the R5.3 **Ordering** group carries the Promote-to-parent / Demote-to-child buttons, gated on workbook + initialised; the R5.4 **Outline** group carries the Expand-all-groups / Collapse-all-groups buttons, which drive the native Excel outline through the Office port's `SetCollapsed` and are gated on workbook + initialised); diagnostics: DiagnosticsService; errors: CommandBoundary; commands: InitialiseSheetCommand (sheet initialisation), AddRowCommand (R2.8 scaffold rows), CollapseGroupsCommand (R5.4 collapse/expand ALL the groups over the native outline, silent on success and on a sheet with no group), the R5.3 pair PromoteToParentCommand / DemoteToChildCommand (thin outcome-to-message translation over the Office mutator port, shared ParentChildRefusalTranslator), and SetDescriptionLabelCommand (R5.5 per-row `LabelPosition` cell write, same translator shape), and SetDateLabelPlacementCommand (R5.14 per-row `DateLabelPosition` cell write — which-date for span/milestone rows, a corner for the delineator — over `DateLabelRefusalTranslator`, same command shape), and SetStyleKeyCommand (R5.6a per-row `StyleKey` cell write — the hidden cell the **Custom style** ribbon dropdown sets on a Custom Activity or Custom Milestone row — over `IStyleKeyMutator`, with `StyleKeyRefusalTranslator`); dialogs: `ThemeSettingsForm` (R5.6a the theme dialog's three scope tabs — **Entity styles**, **Chart**, **Custom styles** — each a master–detail view of one object's properties) and `ChartTitleForm` (R5.6b the chart-title and title-visibility dialog) |
| [Core](../src/GanttCreator.Core/) | PointD, SizeD, RectD, ColourHex, GeometryMath, the immutable `Scene/` model (rectangle, line, polygon, text, group, warnings, z-order, scene creation, canonical snapshots, explicit `SceneOwnerId` row/chart ownership, and the pure R3.4 lane/stack geometry `LaneLayoutBuilder`/`LaneGeometry`/`SlotGeometry`/`LaneOrdering`, plus **ADR-0034's `LaneRowAnchorResolver`** (the LIVE composition's per-lane worksheet-row anchor: it resolves a lane's `Top`/`Height`/`Bottom` to the **measured** row it renders on, positional by body-row ordinal, with `PanelCellGrid.RowTopsPt` derived once so the anchor and the panel cannot disagree; a row that owns no lane leaves its own band empty instead of pulling every later lane upwards, an EXPORT composition passes no anchors and keeps the R3.4 stacking, and a failed resolution is a typed refusal — `InvalidRowAnchors`/`UnresolvableLaneAnchor` — never a silent fall back to stacking, because that fallback is precisely how a lane ends up one row from its row with nothing reporting it), plus R3.5 frame/band geometry `ChartFrameGeometry`/`BandSequence`/`FrameBandsBuilder` (**ADR-0033**: the year band is the UPPER strip and the period band sits directly above the plot, and `AddHeaders` consumes the resolved `ChartFrameGeometry` rather than recomputing band placement — it previously did so in the opposite order, so the emitted primitives were mirrored relative to the geometry the same method returned; **ADR-0037's `PlotSpanGeometry.LiftTopIntoHeader`**, which lifts the alternate period bands and vertical grid lines 0.5pt UP into the header row so Excel's cell anchoring *stretches* them when a row is added at the top of the body rather than sliding them — the top edge moves because the plot's bottom is a contract boundary several entity contracts are stated against, and the chart **background is deliberately NOT lifted** because it spans the whole chart and its top already sits above the header, so shrinking it to the plot would leave the headers unpainted; **ADR-0038's `PlotSpanGeometry.ExtendBottomIntoAnchorRow`/`ClosingLineBottomPt`/`HasAnchorRow`**, which extend the same set — bands, vertical grid lines **and delineators** — 0.75pt DOWN through a new 0.25pt reserved anchor row and emit a `chart:plot-closing` line at `ZLayer.Frame` to terminate the stacks, because **the bottom is deliberately NOT the mirror of the top**: every insert targets one row past the body, so the bottom edge needs a cell anchor strictly below it and no overlap can create the row to anchor into, whereas the top is a sub-row overlap into an existing row. `HasAnchorRow` is what makes `0` restore the prior geometry *exactly* — the extension and the closing line switch off as a package, never half of one), and the R3.6 `ITextMetrics`/`TextMeasurement`/`FakeTextMetrics`/`LabelText` text-metrics seam, `SpanBarBuilder` (inclusive-span bars, `Try*`-based plot clipping, role-derived `:bar` ids), `LabelPlanner` (entity-guide §22 precedence, the ADR-0015 `Right → Left → Inside` span cascade, the delay event's style-level `Inside` default, the widest-gap truncation fallback with the single-character `…`, and typed `LabelRefusal` outcomes; **ADR-0033**: the occupant list is `LabelOccupant` rather than a bare `RectD` so a box carries the lane and stack it came from, and `Blocked` skips an occupant naming the **same lane and a different slot** — a stack is a deliberate layout, not a collision. Same-slot, cross-lane, and unidentified occupants all still block. The label box is one worksheet row tall (`RowHeightPt`, fed by `GanttRowHeightPt`, not the retired `LabelHeightPt`) and centred on the shape, which is itself centred on its slot), and R3.7's `MilestoneMarkerBuilder` (four-point §20 diamonds at `MilestoneSizePt` tip-to-tip on both axes, `Start`-only geometry, layer 60, role-derived `:marker` ids), and R3.8's `CriticalOverlayBuilder` (Critical Interval as a **filled rectangle** at half the predetermined `ActivityHeightPt`, derived from its **own** Start/Finish clipped **only to the plot** — the parent is never read for geometry and survives only as an R4.7B lane-membership link; **ADR-0034 D3 supersedes ADR-0027's slot-centring**: the rect is **lane-centred on its own visual slot but TOP-ALIGNED**, positioned by `SlotCentreY` and `PredeterminedHeightPt` as `top = SlotCentreY − PredeterminedHeightPt/2`, height `PredeterminedHeightPt/2`, so it shares the top edge a full-height activity in that slot would have instead of sitting as a stripe in its middle; `CriticalLinePt` retired, layer 50, role-derived `:critical` ids, typed `CriticalOverlayRefusal`), and R3.9's `LaneEventLayout` (the §9 per-lane grouping feed that binds each event to the R3.4-derived visual slot centre and emits the deterministic lane/slot/subtype/sort/ID placement order)), and R3.10's `DelineatorBuilder`/`DelineatorLayout` (entity-guide 24 full-plot-height lines, four corner labels with the `Auto` TopRight to BottomLeft cascade, same-date dedup into one shared-owned line, and `StackGapPt` label stacking), and R3.12's `SceneBuilder` (the single orchestrator composing the R3.4-R3.11 builders; measured panel geometry is an *input*, never measured or defaulted, and scene chart bounds are *derived* from the frame geometry rather than supplied, so a scene can never declare bounds its own chart:background does not have) and `SceneValidator` (zero-throwing pre-`TryCreate` invariant inspector owning only the reachable invariants), R3.11's validated `PanelCellGrid`/`PanelColumn` measured-cell input model (input-only; it never measures), its `PanelBuilder` (the section 3 panel and section 4 header emitted at the measured grid, with `HeaderBottomPt` supplied and all borders emitted once per shared edge), and its `DateLabelBuilder` (section 23 start/finish date labels planned through the shared `LabelPlanner`, with the D-G11 never-suppress rule for a plot-clipped event and typed `DateLabelRefusal` outcomes), plus the ADR-0018 `GanttTextAlignment` enum that separates text alignment from `GanttLabelPosition` (centre is not a label position), the deterministic `TimeScale` (culture-free date-to-X mapping, inclusive duration, activity right-edge, and point-event geometry), plus VersionInfo, Logging, workbook schema contract (GanttTableColumns with the R4.7C `GanttColumnAccess` classification enum / ADR-0029 D8, GanttSchemaVersion at 20, GanttWorkbookContract), the code-owned EntityTypeCatalog, the code-owned configuration catalogues + catalogue hash (GanttCatalogues/GanttCatalogueTokens/GanttChartSettings, including the public `MetricDefault`/`IsMetricToken` metric authority — every layout metric is resolved through these rather than through a local literal, because the scene-request factory's own literals diverged from the catalogue), the ADR-0016 approved `GanttDateDisplayFormat` enum and the single invariant `GanttDateFormatting` rendering helper (schema v3), named-style capability registry (GanttStyleRegistry), stable row identity (GanttRowId), DTO-to-event all-errors validation (GanttRowValidator/GanttEvent), **R4.7F's `DurationCalculator`** (pure, interop-free: `TryInclusiveDays`, `TryCalculate`, `Plan` — switches on **`EntityDateMode`, not `EntityKind`**, because a Delineator is a structural drawing primitive that still reads `Start` as its single date; a point entity shows `-`, a Splitter/Spacer is **blank**, and an invalid date produces a typed refusal **plus a clear** rather than `0`/`-1`/a stale carry-over), **R4.7H's `SizePreset`/`SizePresets`** (A4 portrait and landscape, Presentation 16:9 and 4:3, with **exact** dimensions, a landscape preset that is the exact transpose of portrait, and an aspect ratio **derived** rather than stored so it cannot drift from its own dimensions; `ByKey` returns null for an unknown key rather than defaulting), and **R4.7H's `PlotGeometryResolver`** (the **single authority** deriving `PlotBounds`: `PlotWidth = PresetWidth - TextPanelWidth - Chrome`, with the measured text panel carried through **untouched** — a preset never resizes a user's column — and a typed `InsufficientPlotWidth` refusal that **carries the shortfall** so the message can name it; `PlotGeometryOutcome.Succeeded` is `Geometry.Succeeded`, not a null check, because the refusal returns a populated geometry), and **R4.11's `GanttStyleResolver` text-colour resolution** (a named style's `TextColour` is carried into `GanttResolvedStyle` from either the registry definition or the built-in preset; `null` means "resolved no colour" and is never substituted, and a malformed value is rejected by `GanttStyleDefinition`'s constructor before it can reach the resolver), and the pure R2.10 configuration-integrity findings/repair-plan model (`ConfigIntegrity/`); the R5.6a–R5.6e additions: `ChartTitleEditRequest` (the chart title's non-blank validation), `ThemeEditRequest` (the theme dialog's typed request — the built-in style edits, the user-authored style edits with their null-means-not-carried rule, and the editable metric set) with `ThemeContrast` (the WCAG contrast advisories), `GanttStyleFamilies` (the code-owned map from a style key to the entity family it is presented under), `GanttChartChrome` (the chart-chrome colour roles and their token defaults), and `StyleKeyWritePlanner` (the per-row `StyleKey` repair — a row of a style-key type whose key is no longer in the catalogue is healed to the type's own default rather than left dangling); no Office or UI dependency |
| [Office](../src/GanttCreator.Office/) | ExcelTableAdapterBase: the shared, test-seamed table traversal (one authority for the sheet/table walk; D1 release policy in plans/office-refactor-plan.md; adopted first by ExcelDurationWriter); IExcelApplicationAdapter / ExcelApplicationAdapter: active-workbook facts and event subscriptions; IWorkbookInitialiser / ExcelWorkbookInitialiser: sheet initialisation (adopt/create, headers, table + neutral appearance, config sheet, catalogues, plot anchor, TypeOptions); IGanttTableReader / ExcelGanttTableReader: bulk-read tblGanttData via Value2 into Core GanttRowDto (R2.4); IGanttRowInserter / ExcelGanttRowInserter: guarded R2.8 scaffold-row insertion that is **conditional on the active cell** (**ADR-0035 D3**) — inside the table the new row goes directly below the selection, otherwise it appends before the padding row — and **every branch shifts the sheet down exactly once with a genuine WORKSHEET row** (**ADR-0036 D1/D5/D6**) — never `ListRows.Add(position)`, which shifts nothing (**probe Q1: delta=0 on every shape**, and it consumes the row below the table). A positional insert writes a real row *inside* the table's range and reads it back via `GetListRowAt`; the `ListObject` absorbs it (**probe Q2**: `delta=18`, `TopLeftCell` following, ListRows auto-expands). The append inserts one row *below* the table so the 6pt padding row is displaced rather than claimed, and still pairs it with `ListRows.Add()` because a row inserted below does **not** auto-expand the table (**probe Q4**). The new body row's height is written from the `GanttRowHeightPt` token. A **positional** insert (R5.13) also assigns the new row the enclosing outline group's parent — read from the post-insert body via the shared pure `ExcelGanttRowProjection` — and rebuilds the native outline through `IOutlineGroupPort` -- whose `Apply` rebuilds the groups and whose R5.4 `SetCollapsed` collapses or expands EVERY group by hiding or showing the grouped child rows, the same state the native per-group `+`/`-` controls write, through the `EntireRow.Hidden` accessor the host accepts (a plain `Range.Hidden` write is refused with COMException `0x800A03EC`), so the request is row-scoped and cannot touch the user's own outline groups -- so a row inserted below a group child joins that group instead of landing top-level (an append stays top-level; a refused positional insert refuses before any read, write, or regroup). **After** the row is written, the inserter calls an injected `IRowHeightNormalisationPort` to restore the two reserved rows below the body (**ADR-0038 D1**) — without this they kept Excel's default height on the Add-Activity path, measured live at 15pt each after Initialise plus three appends, leaving the chart's bottom margin at ~30pt of visible sheet instead of the 6pt the layout reserves. It delegates to the verified port rather than writing heights itself, because re-deriving "the row below the body" here would be the second authority ADR-0035 D2 removed. A refusal does not undo the insert (the row is already in the sheet) but is reported as `GanttRowInsertOutcome.ReservedRowsNormalised`, which `AddRowCommand` presents with its own message, distinct from `PaddingRowLostMessage` because the two have different remedies. `Shape.Placement` needs no write (**ADR-0036 D2**): a four-family probe measured `AddShape`, `AddLine`, `AddTextbox` and the milestone diamond all defaulting to `xlMoveAndSize`, and a worksheet row insert moved every shape down exactly one body-row height with `TopLeftCell` following — so the chart tracks the sheet with no repositioning and no render. Two ADR-0035 claims are **withdrawn**: that a positional `ListRows.Add` inserts a real worksheet row (it does not), and that Excel refuses a worksheet row inserted inside a `ListObject` (it does not). Both the row-height normaliser and the panel measurement resolve the chart's bottom margin through `GanttSheetLayout.ResolveBottomPaddingRow` from the body's **measured** span and refuse rather than write to a row they cannot verify (**ADR-0035 D2**) — the normaliser with the typed `PaddingRowNotOwned`, the measurement by reporting the margin absent; **ADR-0038 D1/D6** adds a SECOND reserved row between the body and the padding row — `GanttSheetLayout.AnchorRowIndex` / `ResolveAnchorRow` (with their own `AnchorRowRefusalReason`), the padding row's expected index moving from `lastBodyRow + 1` to `+ 2` in both adapters, and the normaliser writing the anchor row to its own sub-row token under a distinct `AnchorRowNotOwned` refusal. The two rows are resolved **independently and before any write**, and the chart's bottom margin is `PanelCellGrid.TotalBottomMarginHeightPt` (anchor + padding) so the frame still closes on the padding row. `ExcelRowHeightNormaliser.TryFindTable` skips a worksheet whose `ListObjects` collection is absent rather than dereferencing it, so the helper degrades to the typed `TableMissing` refusal instead of throwing out of the Add-Activity path (**ADR-0008**); **R4.1: IShapeWritePort / ExcelShapeWriter** (create/update/delete an owned shape by stable scene ID, ListOwned, relative z-order; writes the ADR-0019 `Name` + `AlternativeText` ownership pair) (**office refactor Phase 4: ShapeAppearanceWriter** — the style and text containment half of the writer, driven through the internal `IShapeAppearanceHost` surface so the writer's `internal virtual` seams remain the only host access) (**office refactor Phase 4: the ExcelShapeWriter partial family** — `ExcelShapeWriter.cs` (declarations, batch state, refusal records) plus `.Creation`, `.Update`, `.Identity`, `.Geometry`, `.Ownership`, `.Placement`, `.Host`, `.Appearance`, and `.Text`; one type and one entry point, read as one adapter by the protection-guard architecture scan in its declared part order), **IPanelGridMeasurementPort / ExcelPanelGridMeasurement** (measures live column widths and row height into Core `PanelCellGrid`), **ShapeOwnershipTag** (the bounded `GanttCreator.Owned.v1:{hash}` carrier), and **IInsertedRowSelector / ExcelInsertedRowSelector** (moved here from the AddIn in R4.1 so the COM proxy chain lives in the Office layer); **R4.3: ChartOriginDelta** (the uniform zero-origin translation, required because a live host *silently clamps* a negative shape offset to zero) **and SceneShapeRenderer** (translates a `GanttScene` into `OfficeShapeRequest`s for rectangles, lines, and text and polygons as of R4.5, so every primitive family now renders; only `SceneGroup` is reported in `SceneTranslationOutcome.Deferred` rather than drawn (grouping is Phase 6 export work); holds no worksheet, table, or reader reference, which is what makes D4's no-table-read guarantee structural). R4.4 text rendering uses the **`Shape.TextFrame2`** path (`TextRange2.TextRange.Text`, `.Font.Font2`, `.ParagraphFormat.Alignment: MsoParagraphAlignment`) rather than the legacy `TextFrame.Characters` path, whose font members are `Object`-typed; `MapAlignment` throws on an undefined alignment rather than defaulting. **R4.5** renders a milestone `ScenePolygon` through `ExcelShapeWriter.AddDiamond`, which places a **`msoShapeDiamond` auto-shape at the polygon's bounding box**. A host freeform was measured and rejected: `BuildFreeform` stores vertices on a whole-EMU grid and lands a fixed **+1 EMU** off (constant across spans of 10-253 pt), while a diamond auto-shape is derived from its box and measures **0.000 EMU at every span**. So `GeometryMath.Epsilon` (1e-6) governs **every** shape family and the project has no second tolerance. `SceneShapeRenderer.TryGetDiamondBounds` refuses any polygon that is not a symmetric axis-aligned diamond (`SceneTranslationRefusalReason.NotADiamond`) rather than approximating it; **R4.6 added `OfficeStyleMapper`** (pure, interop-free: `SceneStyle` -> the host's fill/line values; the host packs a colour least-significant-byte-first as `blue * 65536 + green * 256 + red` per MS-OI29500 6.1.2.7.1.11, so a token's `#RRGGBB` is repacked, never reinterpreted) and `ExcelShapeWriter.ApplyStyle`, which writes it through **`Shape.Fill`** (`Solid()`/`Patterned(MsoPatternType)`, `ForeColor.RGB`, `BackColor.RGB`, `Transparency`, `Visible`) and **`Shape.Line`** (`ForeColor.RGB`, `Weight`, `Transparency`, `Visible`) on **both** the create and the update path, so a refresh that changes only a colour no longer leaves the old one behind. `MapHatchPattern` is closed over `GanttHatchPattern` and **throws** on an unmapped member rather than approximating. `OfficeShapeRequest` gained a `HatchPattern` member so the Core token reaches the host; before R4.6 the renderer dropped `SceneStyle` for every family except text, so bars, lines, and diamonds reached the writer with no colour at all. A line is stroke-only: `OfficeStyleMapper.CarriesFill` is false for `Line`, so a line's `FillColour` is nulled rather than forwarded. **`HatchPitchPt`/`HatchLinePt` are NOT honoured** — the Step-0 probe found no `MsoPatternType` member controlling pitch or stroke width, which is the deviation entity-guide §18 anticipates; it is recorded for R8.3's equivalence policy, not approximated. **R4.11 propagates the label text colour end to end**, closing the gap R4.6 recorded: `GanttResolvedStyle` now carries the named style's `TextColour` (from the registry definition or the built-in preset, with `null` meaning "resolved no colour" rather than black), `SceneStyle` gained a `TextColour` member plus a `WithTextColour` named copy (its members are get-only and constructor-validated, so an `init` accessor would let a copy bypass that validation), and `SceneBuilder` supplies the label planner's `OutsideTextStyle` argument — which both call sites had been omitting, making entity-guide §17's inside/outside switch unreachable. No planner logic changed. The colour crosses the port as `OfficeShapeRequest.TextColour` → `OfficeShapeStyle.TextRgb` and is written by `ExcelShapeWriter.ApplyText` through **`TextRange2.Font.Fill`** (`Solid()` then `ForeColor.RGB`, then `Visible`) on both create and update; the `Solid()` call is required, because a text fill inherited from the theme silently ignores a `ForeColor` write. `Font2` has **no** `Color` member — the fill is the only text colour surface — and a five-token live probe confirmed the font fill reports the same packed value as the shape fill, so both share one `ToOfficeRgb` path. IConfigCatalogueWriter / ExcelConfigCatalogueWriter and IConfigCatalogueReader / ExcelConfigCatalogueReader: materialise and validate the `_GanttCreatorConfig` catalogue tables (R2.7); ITypeOptionsMaterialiser / ExcelTypeOptionsMaterialiser: workbook-scoped TypeOptions name and Type-column list validation (R2.9); **R2.10 config integrity/repair ports (`IConfigIntegrityChecker`, `IConfigRepairer`, visibility, plot-anchor, and row-identity adapters)**; IWorksheetProtectionGuard / ExcelWorksheetProtectionGuard: read-only protection-refusal port (R2.7a); **R4.2 ExcelApplicationStateScope** (capture-on-change save/restore of the five settings in ADR-0020: ScreenUpdating, EnableEvents, DisplayAlerts, the two status-bar members, and the selection — `internal virtual` seams per property; ADR-0020 removed calculation mode because `Application.Calculation` is unusable live, see KNOWN-LIMITATIONS L17); **R4.7 ShapeReconciler / ShapeReconcilePlan / ShapeReconcileRequest / ShapeReconcileOutcome** (reconciliation by stable scene ID: a pure `Plan(desired, owned)` producing updates → creates → deletes plus the back-to-front z-order list, and `Reconcile(writer, request)` executing it through `IShapeWritePort`; idempotence is proved as a **fixed point** rather than a property diff, because `ListOwned()` returns identifiers only and a read-back diff is unsound when a `null` member means "leave the host alone" — see the work item's D5; D3 short-circuits a blocked refresh before any host call, including the owned-set read); **R4.7A-R4.7D hierarchy and geometry** — Core holds the child-capability matrix (`EntityHierarchyCatalog`: `MaxChildrenPerParent = 7`, a **uniform** `MaxDepth = 2` whose depth rule does **not** branch on the child's type, so a Critical Interval that is itself a child cannot own one, while a **top-level** Critical Interval still can), the promote/delete/clone plans (`HierarchyMutations`, `CloneReseedPlanner`), `EntityProjection`/`ProjectionResolver` (each entity's source row separated from its render lane and projection mode), and the measured-row geometry — `LaneMetricsResolver` (the **most common** measured height, ties by first occurrence, never the max or min), `RowHeightNormaliser` (`Plan` returns a write set that **excludes rows already at the token**, and refuses a non-positive target or an unknown `MeasuredRowKind` rather than defaulting), `MeasuredRowHeight`, and `OutlineGroupPlanner` (groups derived from `ParentId` and **never read back**; `OutlineGroup` carries a hand-written value `Equals`/`GetHashCode` because a record holding a list compares by reference, and the two output lists never overlap), and `OutlineCollapsePlanner` (R5.4: the pure plan for the collapse-all / expand-all request -- the grouped child rows a request writes, from the outline the sheet carries; the parent row is never written, so it keeps its native collapse control). Office holds the two matching mutating adapters, both guard-first per ADR-0008 D4 and both registered in `ProtectionGuardFirstTests.MutatingAdapters`: `ExcelRowHeightNormaliser` / `IRowHeightNormalisationPort`, and `ExcelOutlineGroupWriter` / `IOutlineGroupPort`. **R4.7F adds the `Duration` calculation and its bulk write**: Core holds `DurationCalculator` (pure, interop-free — `TryInclusiveDays`, `TryCalculate`, and `Plan`, which switches on **`EntityDateMode`, not `EntityKind`**, because a Delineator is a structural drawing primitive that still reads `Start` as its single date, so a kind-keyed implementation would give it a blank while a milestone correctly gets the marker; a point entity shows `-`, a Splitter/Spacer is **blank**, and an invalid date produces a **typed refusal plus a clear** rather than `0`/`-1`/a stale carry-over). Office holds `IDurationWritePort` / `ExcelDurationWriter`, a guard-first mutating adapter registered in `ProtectionGuardFirstTests.MutatingAdapters` because the engine-owned `Duration` column is **user-facing worksheet data**. It performs **exactly one ranged `Value2` assignment** over the column — a per-cell loop would dominate Refresh on a large table — and an empty plan performs **no read and no write**, so a correct sheet is never marked dirty. **The outline writer sets the read/write `Range.OutlineLevel` rather than calling `Group`**: reflection over the installed `ExcelDna.Interop` 16.0.0 shows the only `Group` on `Range` is the **PivotTable** signature `(Object, Object, Object, Object)`, and `Range.Rows` is a plain `Range`, so the row-outlining overload is unreachable through this PIA. **It resolves the span through `Worksheet.Rows[...]`, never `Worksheet.Range[...]`**: a live Excel 16.0 probe shows the `Range`-sourced range refuses an `OutlineLevel` write with `COMException 0x800A03EC` while the identically-shaped `$5:$7` (3 rows × 16384 columns) from `Rows[...]` accepts it — measured on one row and many, inside and outside a `ListObject`, in both directions, and the same `Range`-sourced span with `.EntireRow` applied succeeds, which is what makes the failure specific to the accessor. **Because the two ranges are indistinguishable by shape, the regression guard pins which collection the call goes through, not what the range looks like**: a strict mock makes the wrong accessor throw. `tests/GanttCreator.Office.IntegrationTests/OutlineGroupIntegrationTests.cs` is the live gate. Note that `Office.IntegrationTests` assertions resolve cells by **column name** via `GanttTableSchema.Default.Columns` — R4.7A's `SiblingOrder` insertion once shifted a hard-coded index and made a style-key assertion pass against `null`. **R5.3 adds the parent/child mutator**: `IParentChildMutator` / `ExcelParentChildMutator` (the port file also carries `ParentChildMutationOutcome` and the two refusal enums), a guard-first mutating adapter registered in `ProtectionGuardFirstTests.MutatingAdapters` at its `Mutate` entry — the shared method both `Promote` and `Demote` delegate to — that resolves the selection through the inserter's active-cell shape, executes the Core `HierarchyMutations` plan, and writes only `ParentId`/`SiblingOrder` cells by column name: promote rotates the sibling-run window (full-width row writes) plus one resequenced `SiblingOrder` cell per run member above the window and clears the moved row's `ParentId`; demote writes the selection's `ParentId` and tail `SiblingOrder` plus the resequencing of the top-level run it leaves, skipping groups at the seven-child capacity upward. A plan whose move target precedes the selection (a crafted plan, not reachable from the planners) refuses as `TableInvalid` rather than rotating the wrong window. Tests: `ExcelParentChildMutatorTests.cs`. **R5.5 adds the label-position mutator and the standalone selection identifier**: `ILabelPositionMutator` / `ExcelLabelPositionMutator` (the port file also carries `LabelPositionMutationOutcome` and `LabelPositionMutationRefusalReason`), a guard-first mutating adapter registered in `ProtectionGuardFirstTests.MutatingAdapters` at its `SetLabelPosition` entry — it re-reads the selection at execution, refuses anything that is not exactly one body row, and writes exactly one `LabelPosition` cell by column name (a null position clears the cell); and `ISelectionIdentifier` / `ExcelSelectionIdentifier` (the port file also carries the `SelectionFacts` record), a read-only adapter in `NoDataMutationOfficeFiles` that resolves the active cell against `tblGanttData` and pushes Excel's native `Application.SheetSelectionChange` through a one-handler subscription. Tests: `ExcelLabelPositionMutatorTests.cs`, `ExcelSelectionIdentifierTests.cs`. The R5.6a–R5.6e additions: `IStyleKeyMutator` / `ExcelStyleKeyMutator` (the per-row `StyleKey` cell write for a Custom Activity or Custom Milestone row — the cell is hidden, and the writer resolves it by column name, so the ribbon's **Custom style** dropdown never asks the user to type a key), `IStyleKeyWritePort` / `ExcelStyleKeyWriter` (the metric write the same repair uses), the chart-chrome colour settings carried in `ExcelConfigCatalogueReader` / `ExcelConfigCatalogueWriter` (R5.6d), and the live title's owned textbox in `GanttRefreshOrchestrator` (ADR-0043). The live chart's border is drawn on the **union** of the chart and the measured visible data table (ADR-0048), so this layer still measures one grid and the Core layer decides the frame. |
| [Raster](../src/GanttCreator.Raster/) | ExportSize: the points-to-pixels entry from the chart size at 300 DPI (no width grammar); the R8.2 Skia primitive renderer (`SceneRasterRenderer`, `RasterTransform`, `RasterRenderResult`, `RasterBackground`, `RasterDeterminism`): a pure host-free walk of `GanttScene.Primitives` drawing rectangles, lines, and polygons with clipping at the scene's z-order and consuming the passed `PixelDimensions`; the R8.3 font authority `PinnedFontSet`/`PinnedFontSource` and the text branch (faces resolved fail-closed before any pixel, text drawn at the resolved bounds/alignment/inset, `RasterDeterminism.FontIdentity`); the R8.3 hatch/dash drawing (`HatchPatternPainter` — explicit clipped 45° lines at the `HatchPitchPt`/`HatchLinePt` tokens, `StrokeDashMap` — the closed `GanttStrokeDash` table stated in stroke-width multiples, applied to every stroke); the category-1/2/3 golden baselines (host-free category-1/3, category-2 under `Category=FontProbe`); the R8.5 PNG encoder (`PngExportEncoder`, `PngExportBytes`, `PngCrc32` — the sole CRC authority, `PngChunkReader` — the internal byte-level chunk walk) writing the `pHYs` 11811-pixels-per-metre density chunk after `IHDR` and before `IDAT`; the R8.6 `PngFileValidator` (re-reads signature/IHDR/`pHYs`/summed-IDAT/CRC from disk) and `AtomicPngFileWriter` (same-directory temp → flush → validate → atomic replace; `PngWriteOutcome`/`PngWriteRefusal` taxonomy; `PngWriteSeam` failure seam); `InternalsVisibleTo` for `GanttCreator.Raster.Tests` |

A second table records the project-to-project references (the dependency graph); the first table records current responsibilities and entry points.

| Project | References |
| --- | --- |
| [AddIn](../src/GanttCreator.AddIn/) | Core, Raster (R8.8: the PNG export points-to-pixels sizing and the render/encode chain), Office |
| [Core](../src/GanttCreator.Core/) | (none) |
| [Office](../src/GanttCreator.Office/) | Core |
| [Raster](../src/GanttCreator.Raster/) | Core |

**R7.1 entry points (2026-11-21).** `IPowerPointApplicationPort` is the primitive
application/presentation/slide fact port; `PowerPointTransferAdapter` is the typed PowerPoint
PIA implementation and `PowerPointProxyOwnership` the reverse-order, exactly-once release
tracker, all in `src/GanttCreator.Office/`. `PowerPointProcessSnapshot` derives `StartedByUs`
from the `POWERPNT` process set. The dependency is [ADR-0069](adr/0069-typed-powerpoint-pia-and-ownership.md).
Tests: `PowerPointProxyOwnershipTests`, `PowerPointProcessSnapshotTests` and
`PowerPointTransferAdapterTests` in `tests/GanttCreator.Office.ContractTests`, and
`PowerPointAdapterHygieneTests` in `tests/GanttCreator.Architecture.Tests`. The R6.7
`PowerPointFixture` is typed against the same PIA, quits only a host it started and records
its owned PID in the shared manifest; `scripts/probe-powerpoint-host.ps1` is the Step 0 probe.

**R7.2 entry points (2026-11-21).** `src/GanttCreator.Core/Export/` holds the pure target
decision table: `PowerPointTargetFacts` (the primitive host facts),
`PowerPointTargetDecision.Decide` (the closed precedence matrix over
`PowerPointTargetAction`/`PowerPointTargetRefusal`), and the pasteable-view constant set
`{1, 3, 9}`. `PowerPointTargetResolver` in `src/GanttCreator.Office/` is the fact gatherer:
it drives `IPowerPointApplicationPort.AttachOrStart`/`ReadTargetObservation`, maps the two
records to the Core facts (the observation's `PresentationCount` is authoritative over the
attach-time count), and calls the table. The new port member resolves the active deck through
`ActiveWindow.Presentation` with a `Presentations[1]` fallback and reads the protected-view
count plus the on-top `ActiveProtectedViewWindow`. Tests: `PowerPointTargetDecisionTests` in
`tests/GanttCreator.Core.Tests/Export/`, `PowerPointTargetResolverTests` and the adapter
target-read facts in `tests/GanttCreator.Office.ContractTests`, and the live case gate
`PowerPointTargetDecisionIntegrationTests` in `tests/GanttCreator.Office.IntegrationTests`
(the `OfficeIntegration` trait). `scripts/probe-protected-view-open.ps1` is the Step-0 probe
for the protected-view open route and outline-view settability.

**R7.3 entry points (2026-11-21).** `src/GanttCreator.Core/Export/` holds the pure paste
validation: `PowerPointPasteExpectation` (staged child count N, staged group envelope, the
repository tolerance), `PowerPointPasteFacts` (count, group count, group type, bounds) and
`PowerPointPasteValidator` (the D1 precedence matrix over `PowerPointPasteRefusal`, with the
documented `msoGroup` constant 6 and the measured bounds/aspect deltas on the result).
`src/GanttCreator.Office/` holds the primitive-typed `IPowerPointPastePort` and its
observation, `PowerPointPasteStage` (the D4 classification before validation plus the Core
validator call, with its internal `PowerPointPasteFailureClassifier` seam), and
`PowerPointTransferAdapter.PasteSpecialShape` (the typed `PasteSpecial(ppPasteShape)` call
that walks the range to locate the group). Tests: `PowerPointPasteValidatorTests` in
`tests/GanttCreator.Core.Tests/Export/`, `PowerPointPasteStageTests` and the adapter paste
facts in `tests/GanttCreator.Office.ContractTests`, and the production-scale live gate
`PowerPointPasteSpecialIntegrationTests` in `tests/GanttCreator.Office.IntegrationTests`
(the `OfficeIntegration` trait; its empty-clipboard arm measures the D4 filter from evidence).

**R7.8 entry points (2026-12-05; supersedes the R7.4 fit by ADR-0082).** The Send to
PowerPoint transfer pastes and validates and then leaves the pasted group at PowerPoint's paste
origin and natural size: `SendToPowerPointCommand.TransferStagedGroup` runs
`PowerPointTargetResolver` → `PowerPointPasteStage` → `PowerPointTransferFailureMapper` and
returns `StagingTransferResult.Success(count, envelope)`. `SlideFit`, `SlidePlacement`,
`IPowerPointPlacementPort`, `PowerPointPlacementStage`, the adapter's `ReadSlideSize`/
`ApplyPlacement`, the mapper's `MapPlacement`, the preflight `InsetPt`, and the four fit-only
test classes are deleted. Paste validation (R7.3), residue cleanup (R7.5) and the failure
taxonomy are unchanged; `PowerPointTransferAdapter.FindGroupById` stays because the residue
delete uses it. Tests:
`SendToPowerPointCommandTests.Run_reports_the_staged_envelope_and_writes_no_box` pins the
natural-size success, the rewritten `SendToPowerPointIntegrationTests` and
`PowerPointTransferSoakIntegrationTests` paste without placement, and the two architecture
allowlists no longer name the removed files.

**R7.5 entry points (2026-11-22).** `src/GanttCreator.Office/` holds the closed transfer-failure
taxonomy `PowerPointTransferFailureKind`/`PowerPointTransferFailure`, the single projection from
every stage result to that taxonomy `PowerPointTransferFailureMapper` (the full Core
`PowerPointTargetDecision` switch — nine refusal arms plus `CreatePresentation` and `Proceed` —
the `StagedCopyRefusal.ClipboardUnavailable` copy arm and the paste-stage refusals,
and `DISP_E_MEMBERNOTFOUND` as `UnsupportedBuild`), the evidence-filtered bounded retry
`PowerPointTransientRetryPolicy`/`PowerPointRetryLoop` (mutation boundary: pure reads, and a
paste retries only until `PasteSpecial` has been called), and the
D3 residue cleanup `PowerPointPasteResidueCleanup`. The two additive port members are
`IPowerPointApplicationPort.CreatePresentationWithBlankSlide()` (the `NoPresentation` arm's
producer) and `IPowerPointPastePort.DeletePastedGroup(int)`; `PowerPointTransferAdapter` wires
both plus the retry loop and keeps `PowerPointProxyOwnership`'s reverse-order exactly-once
release intact. Tests: `PowerPointTransferFailureMapperTests`,
`PowerPointTransientRetryPolicyTests`, `PowerPointRetryLoopTests` and
`PowerPointPasteResidueCleanupTests` in `tests/GanttCreator.Office.ContractTests`, the
`PowerPoint|ProtectionGuard` architecture scans in `tests/GanttCreator.Architecture.Tests`, and
the live safe-failure gate `PowerPointTransferFailureIntegrationTests` in
`tests/GanttCreator.Office.IntegrationTests` (the `OfficeIntegration` trait).

**R7.6 entry points (2026-11-22).** `src/GanttCreator.AddIn/EditableExportPreflight.cs` is the one
read → configuration → validate → measure → export request → selection → bounds authority, with the
post-resolution `InvalidBounds` guard (a zero extent is refused before any staging shape exists);
both export commands consume it and each translates the typed refusal into its own message, so no
Copy Editable string can be presented by another command. `SendToPowerPointCommand` runs the
pre-flight plus the R6.5 lifecycle with the transfer hook: `PowerPointTargetResolver` → announced
`CreatePresentationWithBlankSlide` → `PowerPointPasteStage` (the expectation assembled from
`StagedGroupOutcome.ChildOrder`/`Bounds`) → `PowerPointTransferFailureMapper`, with
`PowerPointPasteResidueCleanup` on every post-paste failure and `MapResidueCleanup` substituting a
truthful host failure when the delete is refused, so the "pasted shapes were removed" line is never
presented unconfirmed. The live entry owns one `PowerPointTransferAdapter` over one
`PowerPointProxyOwnership` and disposes it in a `using`. `RibbonState` gates `ExportGroup` on
`Mode == RibbonMode.Ready` and both `CopyEditable`/`SendToPowerPoint` buttons on that plus
`ActiveSheetIsGanttSheet` (D6); `RibbonControlIds.SendToPowerPoint` (`btnSendToPowerPoint`, glyph
`send-to-powerpoint`) and `GanttRibbon.OnSendToPowerPointClick` are the surface. Tests:
`EditableExportPreflightTests` and `SendToPowerPointCommandTests` in `tests/GanttCreator.AddIn.Tests`,
the transfer-seam ordering/refusal facts in `StagingLifecycleTests`, and the live gate
`SendToPowerPointIntegrationTests` (`OfficeIntegration`) whose Required arm proves a deck with
unsaved changes survives intact and whose zero-deck arm uses the fixture's `InitializeWithoutPresentation`
on a fixture-started host the fixture also tears down.

R5.11 automatic refresh entry points are `RibbonStateService.SubscribeToSheetChanges`,
`GanttRefreshScheduler`, `ExcelApplicationAdapter.SubscribeSheetChanged`, and
`ExcelSheetChangeAnalyzer`; configuration/command commits call
`RibbonStateService.ScheduleAutomaticRefresh`. The explicit scene-warning list
is surfaced by `GanttRibbon.OnWarningsClick` and `WarningsPanelForm`.

**R5.1a entry points (2026-11-17).** The two plot-date calendar buttons are
`RibbonControlIds.PlotStartCalendar`/`PlotFinishCalendar`, gated in `RibbonState.IsEnabled` and
handled by `GanttRibbon.OnPlotStartCalendarClick`/`OnPlotFinishCalendarClick`. The popup is
`PlotDatePickerForm` (with `PlotDatePickerRequest`), reached through the virtual
`RibbonStateService.ShowPlotDatePicker` seam; the routing methods are
`PickPlotStartDate`/`PickPlotFinishDate`, and they commit through the existing
`SetPlotStartDate`/`SetPlotFinishDate`. Ribbon repaint for one date row is
`RibbonStateService.InvalidatePlotDateRow`; a completed pass repaints an AUTO end through
`RibbonStateService.UpdateEffectivePlotDates`, fed by
`GanttRefreshOutcome.PlotStart`/`PlotFinish` (populated in `GanttRefreshOrchestrator` from the
`SceneBuildRequest` it built, never from the time scale). Persistence is
`TryPersistPlotRange` (four keys) and `TryPersistPlotLayout` (five keys) through
`TryWriteSettings`. Tests: `tests/GanttCreator.AddIn.Tests/PlotDatePickerTests.cs`,
`tests/GanttCreator.Office.ContractTests/GanttRefreshOutcomePlotRangeTests.cs`, plus the pins in
`tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs` and
`tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs` (the ribbon test class was split by topic
in slice 8: XML contracts, chart and plot, command routing).

R5.9's presentation delta is pinned in
`tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs`. R9.5 extends the pin in
`tests/GanttCreator.AddIn.Tests/RibbonAccessibilityInventoryTests.cs` (the full document-derived
control inventory: one keytip per actionable control, screentips, supertips, label sources,
ordinal-unique keytips, the offline-only help rule, and the backing of every entry) and
`tests/GanttCreator.AddIn.Tests/ErrorSurfaceAccessibilityTests.cs` (the error and confirmation
pages, the three `CommandErrorDialog` constants, the ADR-0042 wording and the MessageBox
fallbacks). The live keyboard/high-contrast/screen-reader record is
`docs/evidence/R9.5-accessibility-walkthrough.md`. R5.11's alignment
guarantee is pinned by `tests/GanttCreator.Core.Tests/GanttRowValidatorTests.cs`
(a blank row is skipped, produces no event, and later rows keep their numbers)
and `tests/GanttCreator.Core.Tests/Scene/LaneRowAnchorResolverTests.cs` (a
blank or leading-blank band stays empty while later lanes keep their measured
rows). The recalc/resize/filter trigger-matrix cells are pinned in
`tests/GanttCreator.Office.ContractTests/ExcelSheetChangeAnalyzerTests.cs`,
and the warnings snapshots' workbook-switch clearing in
`tests/GanttCreator.AddIn.Tests/RibbonStateSnapshotTests.cs`. Slice 8 split the state-service test
class by topic, so its facts now live in `RibbonStateSnapshotTests`, `RibbonStateGateTests`,
`RibbonStateActivationTests`, `RibbonStatePlotTests` and `RibbonStatePreferenceTests`, all in the
`diagnostics-service` collection. The R5.15
protection decision is ADR-0051 (`docs/adr/0051-retain-unprotected-worksheet.md`);
the deferred R5.9 presentation scope is row `R5.9a`.

R5.11 live-host coverage is in `tests/GanttCreator.Office.IntegrationTests/AutoRefreshTriggerIntegrationTests.cs`
(real SheetChange delivery and table-column classification) and
`RefreshIdempotenceIntegrationTests.cs` (zero-write unchanged delta and one-write
changed-payload reconciliation). Debounce/cancellation state-machine coverage
is in `tests/GanttCreator.AddIn.Tests/GanttRefreshSchedulerTests.cs`.

[Tests](../tests/) mirror these areas; Architecture.Tests checks boundaries; Office.IntegrationTests requires live Office. **The live lane anchoring is tested in two places, and both are required**: `tests/GanttCreator.Core.Tests/Scene/LaneRowAnchorResolverTests.cs` covers the pure resolver — all six refusal branches, the mixed-height body, the lane-free row leaving its own band empty, a projected child, shared `LaneId`s, input-order independence — while `tests/GanttCreator.Office.ContractTests/ExcelSceneBuildRequestFactoryTests.cs` carries the **wiring and geometry**, asserting that the LIVE request sets `AnchorLanesToRows` with its grid and that three rows at 18/30/18pt place their bars at 61/85/109 rather than the stacked 61/79/97. The split is deliberate and was established by mutation: on 2026-10-04, setting `AnchorLanesToRows = false` in the factory left all 2,477 then-existing tests green, and the resolver tests alone **did not catch it** because they call the resolver directly rather than through the factory. The golden snapshot cannot cover this either — `SceneBuilderTests.BuildScene` runs the `Raster` profile, which is the non-anchoring one. R2.8 added `src/GanttCreator.Core/GanttRowDefaults.cs`, `src/GanttCreator.Office/IGanttRowInserter.cs` + `ExcelGanttRowInserter.cs` + `GanttRowInsertOutcome.cs`, `src/GanttCreator.AddIn/AddRowCommand.cs`, and the three Ribbon callbacks/IDs/state entries; Core tests `tests/GanttCreator.Core.Tests/GanttRowDefaultsTests.cs`, Office contract tests `tests/GanttCreator.Office.ContractTests/GanttRowInserterTests.cs`, AddIn tests `tests/GanttCreator.AddIn.Tests/AddRowCommandTests.cs` + `AddRowRibbonTests.cs`, and live tests `tests/GanttCreator.Office.IntegrationTests/AddRowIntegrationTests.cs` (tagged `OfficeIntegration`). R2.2 added `tests/GanttCreator.Office.ContractTests/WorkbookInitialiserTests.cs` (Moq PIA, no live Office); the live-Excel path is tagged `tests/GanttCreator.Office.IntegrationTests/InitialiseSheetIntegrationTests.cs` (`OfficeIntegration`). R2.4 added `src/GanttCreator.Core/GanttRowDto.cs` + `ExcelCellConverter.cs`, `src/GanttCreator.Office/IGanttTableReader.cs` + `ExcelGanttTableReader.cs` + `GanttTableReadOutcome.cs`; contract tests `tests/GanttCreator.Office.ContractTests/GanttTableReaderTests.cs`, live tests `tests/GanttCreator.Office.IntegrationTests/GanttTableReaderIntegrationTests.cs`, Core tests `tests/GanttCreator.Core.Tests/ExcelCellConverterTests.cs` + `GanttRowDtoTests.cs`. R2.5 added `src/GanttCreator.Core/GanttRowValidator.cs` + `GanttEvent.cs` + `GanttValidationOutcome.cs` + `GanttValidationIssue.cs` + `GanttValidationSeverity.cs` + `GanttValidationCodes.cs`; Core tests `tests/GanttCreator.Core.Tests/GanttRowValidatorTests.cs`. R2.7 added `src/GanttCreator.Core/GanttCatalogues.cs` + `GanttCatalogueTokens.cs` (the code-owned catalogue and its hash; ADR-0007), `src/GanttCreator.Office/IConfigCatalogueWriter.cs` + `ExcelConfigCatalogueWriter.cs` + `IConfigCatalogueReader.cs` + `ExcelConfigCatalogueReader.cs`; Core tests `tests/GanttCreator.Core.Tests/GanttConfigCatalogueTests.cs`, contract tests `tests/GanttCreator.Office.ContractTests/ConfigCatalogueReaderTests.cs` + `ConfigCatalogueWriterTests.cs` with the shared fakes `ConfigSheetFake.cs` + `ConfigGraph.cs`, live tests `tests/GanttCreator.Office.IntegrationTests/ConfigCatalogueIntegrationTests.cs`. R2.7a added `src/GanttCreator.Core/DestructiveCommandPolicy.cs` (ADR-0008 no-undo-warned contract) with Core tests `tests/GanttCreator.Core.Tests/DestructiveCommandPolicyTests.cs`, and `src/GanttCreator.Office/IWorksheetProtectionGuard.cs` + `ProtectionGuardOutcome.cs` + `ExcelWorksheetProtectionGuard.cs` with contract tests `tests/GanttCreator.Office.ContractTests/WorksheetProtectionGuardTests.cs`; its live refusal gate is `tests/GanttCreator.Office.IntegrationTests/InitialiseSheetIntegrationTests.cs` (protected-sheet guard query and Initialise refusal, both asserted zero-mutation). R2.7a's risk-closure pass added the guard-first enforcement test `tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs`, which classifies every `src/GanttCreator.Office/*.cs` file, fails on an unregistered mutating adapter or on a mutation that precedes the first protection read, and requires `docs/KNOWN-LIMITATIONS.md` L16 to name every adapter that has not yet adopted the guard port.
R3.12 added `src/GanttCreator.Core/Scene/SceneBuilder.cs` (the single scene orchestrator) + `SceneValidator.cs`/`SceneValidationReport`, the canonical neutral fixture `tests/fixtures/reference-gantt.json` (one committed input copied to the test output), the golden scene baseline `tests/golden/scene/reference-scene.json`, and Core tests `Scene/SceneBuilderTests.cs`, `Scene/SceneValidatorTests.cs`, `Scene/ReferenceSceneFixtureTests.cs`, `Scene/GoldenSceneSnapshotTests.cs`, and `Scene/SceneBenchmarkTests.cs`. R2.10 added `src/GanttCreator.Core/ConfigIntegrity/`, Office integrity/repair ports and adapters, `src/GanttCreator.AddIn/RepairConfigCommand.cs`, the Repair Ribbon control/callback, Core tests `tests/GanttCreator.Core.Tests/ConfigIntegrityPlanTests.cs`, Office contract tests `ConfigIntegrityCheckerTests.cs` + `ConfigRepairerTests.cs` + `DeferredRepairAdapterTests.cs`, and AddIn tests `tests/GanttCreator.AddIn.Tests/RepairConfigCommandTests.cs` + Ribbon callback extensions. R3.14 added `tests/GanttCreator.Core.Tests/Scene/EquivalenceFields.cs` (the entity-guide equivalence field catalogue, each field carrying its guide section citation) + `Scene/EquivalenceThinSliceTests.cs` (the cross-renderer thin slice: one span bar, one external description label, one milestone diamond, plus the field-stripped positives); it is test data only, so the Core project gained no new type. R3.16 re-transcribed that catalogue to all **thirteen** rows of the entity guide's "Per-entity field contract" table, splitting it across `Scene/EquivalenceFields.cs` (the `EquivalenceField`/`EquivalenceMember`/`EquivalenceRow` records), `Scene/EquivalenceFieldChecks.cs` (the field probes, each carrying its citation), and `Scene/EquivalenceFieldTable.cs` (the rows themselves); a field now names the **member** it is read from, which is what lets the data-panel row state three z-layers, and the rows carry the owner-kind axis so chart-owned and shared-`Rows`-owned primitives are assertable. `Scene/EquivalenceThinSliceTests.cs` asserts every row plus its field-stripped positives, and `Scene/EntityGuideDriftGuardTests.cs` compares the guide's table against the catalogue, reading a copy of `docs/07-GANTT-ENTITY-GUIDE.md` that the test csproj places in the output (the same mechanism as the fixture and golden). The panel row is exercised against `SceneBuilderTests.BuildSceneWithPanel()`; the canonical reference scene and the golden deliberately stay panel-free. Still test data only — the Core project gained no new type. R3.17 normalised the header-label identifier convention in `src/GanttCreator.Core/Scene/FrameBandsBuilder.cs`: a year label is now `chart:year:{yyyy}:label`, naming its parent the way the period header and the row description label already did, which also makes the label sort after its own band. The scene model and the pure scene/layout engine it composes are landed through R3.12 (primitives, `SceneBuilder`, `SceneValidator`, and the canonical snapshot); chart rendering, PowerPoint transfer, and PNG encoding remain planned: consult [architecture](02-ARCHITECTURE.md) and [roadmap](03-ROADMAP.md). Remediation commit A (ADR-0021, ADR-0022) added `src/GanttCreator.Core/Scene/SplitterBuilder.cs` (the §10 band from panel-left to plot-right at `ZLayer.Section`, its `MajorBoundaryPt` borders at `ZLayer.Frame`, and the four permitted label positions), and changed `SceneBuilder` to split visible rows into `laneParticipants` (including `Splitter` and `Spacer`) and `plotGlobalEntities` (`Delineator`) rather than one "renderable" list, which made §10/§11 lane geometry reachable for the first time and made a delineator-only scene renderable instead of `EmptyEvents`. `LaneOrdering.LaneKey` now returns a row-scoped key for a `Splitter`/`Spacer` so a shared `LaneId` cannot merge them into an activity's lane, and `LaneLayoutRefusal.EmptyInput` was removed. Tests: `Scene/SplitterBuilderTests.cs`. Remediation commit B (ADR-0023) then made `PanelCellGrid` carry ordered per-row `RowHeightsPt` plus its own `HeaderHeightPt` (the single `RowHeightPt` is removed), removed `SceneBuildRequest.PanelBounds` so the panel is built first and `FrameBandsBuilder` consumes `PanelBuildResult.PanelBounds`, and added `src/GanttCreator.Core/Scene/PanelRowProjection.cs` so every validated source row - including a Splitter, Spacer, Delineator, Critical Interval, or a `Visible=false` row - gets a panel row in worksheet order. Tests: `Scene/PanelRowProjectionTests.cs`. Remediation commit C (ADR-0024) then replaced the aggregate row-height read in `ExcelPanelGridMeasurement` with a per-row walk over `GetBodyRowAt`/`GetBodyRowCount`, measured the header row separately from `ListObject.HeaderRowRange` on its own `HeaderRowRange` seam, and removed the adapter's protection guard (it is read-only, and Excel's worksheet protection blocks writes rather than reads; enforcement belongs at the Refresh/write boundary in R4.9). **A mixed-height body is now measured, not refused**, and one unreadable row refuses the whole measurement as `InvalidMeasurement` because the panel's row positions are cumulative. The live integration test asserts the exact per-row values rather than a success flag. Tests: `ExcelPanelGridMeasurementTests.cs` + `tests/GanttCreator.Office.IntegrationTests/PanelGridMeasurementIntegrationTests.cs`. Remediation commit D then made `ExcelShapeWriter.ApplyZOrder` prove ownership of every identifier in its existing preflight, so an unowned or absent shape refuses the whole list with zero `ZOrder` calls under the same `NotFound` reason `Update`/`Delete` report; the approved single reverse-order `msoSendToBack` pass is unchanged.
Roadmap revision 10 (29 September 2026) adds the pre-R4.9 sequence and its documentation, ahead of any of its product code. It added [`docs/PRE-R4.9-DECISION-REGISTER.md`](PRE-R4.9-DECISION-REGISTER.md) (the resolutions of the REV5/REV6 input documents, and the anti-drift record of which proposals were rejected), `docs/adr/0025`-`0029` (governance, fixed row heights, the critical interval's filled rectangle, horizontal-only label positions, and workbook schema version 4), two now-tracked input documents (`GanttCreator_R3_R4_Architecture_Roadmap_Review_REV5.md`, `GanttCreator_Revised_Implementation_Plan_REV6.md`), an amendment note on ADR-0015, entity-guide revision 8 (§9 lane geometry, §16 critical rectangle, §22 label positions), test-checklist sections L/M/N, and nine Tier-A work-item guides `R4.7A`-`R4.7H` and `R4.8A`. **No source file changed**, so no project row above is affected yet. It also fixed `scripts/check-status.ps1`, which could not match a letter-suffixed roadmap ID and now additionally requires one to have a work-item guide.

[`docs/adr/0030`](adr/0030-live-chart-vertical-anchoring.md) and work item `R4.7I` (1 October 2026) add **one** further ADR and guide, from a live defect report: the chart's bars did not line up with their activity rows. **No source file changed, so no project row above is affected yet.** The finding worth carrying is structural rather than numeric. The plot's top was `TitleBandHeightPt + YearBandHeightPt + PeriodBandHeightPt` (58pt) and its height was the **size preset's page height** (~531pt for A4 landscape) — both properties of the paper, neither of the sheet — and `GanttRefreshOrchestrator` renders with `ChartOriginDelta.Identity`, so those page coordinates landed literally 58pt below row 1 while the first body row's real top is the never-normalised header height below it. Net ≈ 43pt ≈ 2.4 rows. `PanelCellGrid` carried column widths, per-row heights and the header height but **no absolute sheet position**, so ADR-0026 D3's `lane Top == Excel row Top` was *unrepresentable* rather than merely unmet — which is why a constant offset correction was rejected. Horizontal placement was already correct and is out of scope. The ADR records the owner's option-C ruling **and one divergence**: two band rows are reserved but only **one** is inserted, because entity guide §4 already requires the panel header's height to align with the period header's bottom, making the header row the period band's row.

Roadmap revision 12 (21 October 2026) adds the R5.6a–R5.6e rows, and the three project rows above carry the entry points those rows introduced. The additions are the **named-style presets** (`ThemeEditRequest` and its null-means-not-carried rule, the `GanttStyleFamilies` presentation map, the `StrokeDash` token and its host mapping, the `CustomMilestone` type), the **chart-title** settings (`ChartTitleEditRequest`, the `ChartTitleForm` dialog, and the live title's owned textbox in the reserved heading row — ADR-0043), the **chart chrome** as persisted settings (ADR-0045), the **uniform soft-grey borders** (ADR-0046), the **live frame that encloses the visible data table** (ADR-0048), and the **custom-style dropdown** (`SetStyleKeyCommand` over `IStyleKeyMutator`, plus `StyleKeyWritePlanner`'s repair of a row whose style key no longer exists). The **project boundaries did not move**: Core gained no Office or UI dependency, the Office layer still owns every COM call, and the AddIn layer still owns the ribbon and the dialogs. The workbook schema advanced **17 → 21** across these rows (ADR-0029 D6 — no migration; the remedy is Initialise), and the map's `GanttSchemaVersion` reference was corrected from the stale `12`. The additional advance 20 → 21 is R5.7's `Delineator` becoming a `RequiresStyleKey` type (ADR-0049).

Roadmap revision 13 (10 November 2026) adds [R5.16](work-items/R5.16-ribbon-first-run-and-data-group.md) and [ADR-0056](adr/0056-ribbon-first-run-critical-interval-and-append-to-end.md), and **two project rows above are now out of date in one respect each**. AddIn: the ribbon's Data group is four large split buttons (`Fix`, `Add activity`, `Add milestone`, `Additional elements`) plus a large `Remove`, every group carries a group-level `getVisible` driven by `RibbonStateService.GetVisible` and the new `RibbonMode` (`FirstRun`/`NeedsRepair`/`Ready`), `grpGetStarted` holds the single large Initialise button, entity menu items are routed by `GanttRibbon.OnAddEntityClick`, and `AddChildCommand`, `IAddChildMutator`, `ExcelAddChildMutator`, `RibbonState.PermittedChildTypes`, and the Add child dropdown no longer exist. Office: `ExcelGanttRowInserter` now decides parent and position **before** the insert (`DecideParent` returning `ParentDecision`), attaches a `CriticalInterval` to the nearest eligible parent through `AddChildPlanner.Evaluate` and refuses with `CriticalIntervalRequiresParent` when none exists, and appends a row that cannot be a child instead of splitting a child run. Tests: `GanttRibbonTests`, `RibbonStateServiceTests`, `AddRowRibbonTests`, `AddChildPlannerTests`, `GanttRowInserterTests`, and `GanttTableReaderTests` carry the pins; the guard-first registry in `tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs` dropped the two removed entries. The **project boundaries did not move** and no schema version changed.

Roadmap revision 14 (11 November 2026) adds the [R5.17](work-items/R5.17-repair-rebuilds-a-missing-data-table.md) recovery family (R5.17a–d), its two follow-ups [R5.17e](work-items/R5.17e-single-chart-locator-seam.md) and [R5.17f](work-items/R5.17f-no-owner-damage-states.md), and the 2026-11-11 amendments to [ADR-0011](adr/0011-config-safe-repair-policy.md), [ADR-0056](adr/0056-ribbon-first-run-critical-interval-and-append-to-end.md), and [ADR-0057](adr/0057-repair-rebuilds-a-missing-data-table.md). Core gains `ConfigSheetLocator` (the identity state machine that decides create / rename / refuse), `GanttTableHeaderAlignment` and `GanttTableStructureRepair` (the pure positional repair plans), `GanttWorkbookContract.IsPlotAnchorName`, and `GanttCatalogues.ContractTableNames`. Office gains `ExcelWorkbookRecovery` (read-only `Inspect`, guarded `Recover`, one coalesced refresh scheduled by the command) and `ExcelConfigSheetInspector` (the COM enumeration feeding the Core locator); `GanttTableReadOutcome` now always reports the configuration and a standard-labelled Gantt sheet and separates `TableUnreadable` from `TableMissing`. AddIn's `RepairConfigCommand` runs the recovery pre-step before the configuration check and speaks every outcome, and `RibbonStateService.ResolveMode` requires the configuration for `Ready`. Tests: `ConfigSheetLocatorTests`, `ConfigSheetInspectorTests`, `GanttTableHeaderAlignmentTests`, `RepairConfigCommandTests`, and `GanttTableReaderTests`. The **project boundaries did not move** and no schema version changed; `verify-office` is still owed for the worksheet-mutating paths.

Roadmap revision 15 (12 November 2026) adds [R5.16a](work-items/R5.16a-ribbon-layout-and-icons.md), R5.9b and [R5.16b](work-items/R5.16b-ribbon-tab-context-and-active-sheet-gating.md), [ADR-0058](adr/0058-ribbon-tab-context-and-active-sheet-gating.md), and the review that produced them ([ribbon plan](../plans/ribbon-compact-layout-and-context-plan.md)). **The AddIn row above is now out of date in three respects:** the tab is nine subject-named groups (Get started, Data, Outline, Labels, Style, Chart, Size, Sheet, Diagnostics) with Ordering folded into Outline and Plot Area plus Time Scale folded into Chart; the Data group's labels are **Repair** and **Elements** (was Fix and Additional elements) with one verified `imageMso` per control; and Plot Size is one `ddnSize` dropdown over `SizePresets.All` plus `labelControl` readouts (`GetPlotWidthLabel`/`GetPlotHeightLabel`), replacing the four preset buttons and the permanently disabled dimension edit boxes. `RibbonState` also carries `RowActions`, `ActiveCellInBodyRow`, `HasGroups` and `ActiveSheetIsGanttSheet`, and `RibbonStateService` gains `ActivateGanttTab` (`IRibbonUI.ActivateTab`) and `OnSheetActivated`. **The Office row is out of date in two respects:** `IExcelApplicationAdapter`/`ExcelApplicationAdapter` now also own one `AppEvents_SheetActivate` connection (`SubscribeSheetActivated`, inert by default, attach-failure degrading), and `ExcelGanttTableReader` reports `GanttTableReadOutcome.ActiveSheetIsGanttSheet` by comparing the active sheet's name with the worksheet that owns `tblGanttData` (falling back to the Gantt label when the table is missing). Core gains `RowActionAvailability` (the one rule authority for Promote/Demote/Up/Down, reusing `EntityHierarchyCatalog` and `AddChildPlanner`) and `SelectionFacts.ActiveCellBodyIndex`. Tests: `RowActionAvailabilityTests`, `GanttTableReaderTests`, `ExcelApplicationAdapterTests`, `RibbonStateServiceTests`, `GanttRibbonTests`, and the live `GanttTableReaderIntegrationTests.The_reader_and_the_adapter_follow_the_active_sheet`. **Verification commands changed:** `verify-quick.ps1` is now twelve steps and step 4 is [`check-ribbon-icons.ps1`](../scripts/check-ribbon-icons.ps1) (every `imageMso` id checked against the Office 2010 Icons Gallery and the `[MS-CUSTOMUI]` idMso table, self-tested first); `verify-office.ps1` carries an owner-approved COM-proxy leak ceiling of 38. The **project boundaries did not move** and no schema version changed. Owed: the visual and interaction walk at the Excel window.

R6.1 (18 November 2026) adds the export-selection and bounds model to Core, ahead of the composition rows that consume it: `src/GanttCreator.Core/Scene/ExportSelection.cs` (`ChartOnly`/`TablePlusChart`), `ExportBounds` (the scene chart bounds plus the derived zero-origin `Bounds` and the carried `PlacementDelta` entity guide §1 requires), `ExportBoundsRefusal` (with the empty-table message in `ExportBoundsRefusalMessages`), and `ExportBoundsResolver.TryResolve`, which pins the composition profile to `EditableExport`, supplies `Panel` only for `TablePlusChart` **and only when the measured grid has a positive width** (ADR-0065 D4's zero-column degradation — `FrameBandsBuilder.ValidGeometry` refuses a zero-width panel, so the degradation is expressed by not supplying the panel), and reads `GanttScene.ChartBounds` rather than recomputing the union. **No shapes are created and the project boundaries did not move**: Core gained no Office dependency and no schema version changed. Tests: `tests/GanttCreator.Core.Tests/Scene/ExportBoundsResolverTests.cs` — both modes' bounds pins, title-band arithmetic, the empty/invalid/panel-theme/selection refusal positives, zero-column and collapsed-row degradation, and determinism. R6.3's group-bounds check and Phase 8's crop bounds consume this model rather than recomputing it (work item D3).

R6.2 (18 November 2026) adds the editable-panel staging composition to Office, consumed by R6.3–R6.8 rather than by a command yet: `EditablePanelStagingComposer.Compose` filters the export scene's panel primitives via Core's new `PanelPrimitiveRoles.IsPanelPrimitive` (the role-prefix authority beside `PanelBuilder`, pinned by `PanelPrimitiveRolesTests`'s emits-coverage fact), builds a panel-only sub-scene, translates it through the unchanged `SceneShapeRenderer` with the staging delta, and creates shapes through an `ExcelShapeWriter` constructed with `ShapeOwnershipScheme.Staging`. **Staging identity**: `ShapeStagingTag.NamePrefix` (`GanttCreatorStaging:` + primitive id) and the `GanttCreator.Staging.v1:{16 hex}` tag derived from the staged name, so each scheme's recompute-from-name ownership proof is blind to the other's shapes; `ShapeOwnershipScheme` routes only the writer's name/tag sites and the live default is unchanged (every pre-existing writer pin). The composer refuses `StagingAlreadyPopulated` before the first create and deletes staged-so-far shapes on a mid-composition refusal. **Core gained one additive member**: `ExportBoundsOutcome.Scene` carries the scene the bounds were read from (one build, one authority). Tests: `tests/GanttCreator.Core.Tests/Scene/PanelPrimitiveRolesTests.cs`, the two new scene pins in `ExportBoundsResolverTests`, `tests/GanttCreator.Office.ContractTests/ShapeStagingOwnershipTests.cs` (both-direction invisibility), `EditablePanelStagingComposerTests.cs` (count/bounds/text/style/z-order, zero-column, pre-flight, cleanup, refusal positives), and the live `tests/GanttCreator.Office.IntegrationTests/EditablePanelStagingIntegrationTests.cs`.

R6.3 (18 November 2026) adds the full-scene staging composition and the export request assembly to Office, ahead of the command row that consumes them: `ExcelSceneBuildRequestFactory.CreateExport` builds the export request from the measured grid, settings and styles with the live-only members pinned off (anchoring off, `EditableExport` profile, no empty-table fallback) and converts the live measurements to export coordinates (zero-origin grid, uniform padding, a plot top that leaves room for the bands above it — a measured live correction: the live top produced a chart top of −28pt that Excel clamped to 0); `ExportPanelTheme.Resolve` reads the panel style set from `GanttTableAppearance` (which gained two additive token members, `BodyFill` and `BodyTextColour`); `EditablePanelStagingComposer.ComposeFullScene` stages the unfiltered scene through the same one-vector translation, re-stamping every request out of the ADR-0052 host-owned class, and shares R6.2's pre-flight and reverse-order cleanup. Core gains `StagedEnvelopeCheck` (the bounds-equality contract R6.4's group-bounds pin consumes rather than restating) and `ExportBoundsRefusal.AnchoredRequest`. **No shapes are created outside staging, the project boundaries did not move** (Core gained no Office dependency) **and no schema version changed.** Tests: `FullSceneStagingComposerTests`, `StagedEnvelopeCheckTests`, the export facts in `ExcelSceneBuildRequestFactoryTests`, the shared `StagingSchemeWriters` fake, and the live `FullSceneStagingIntegrationTests` (Excel 16.0.20527.20196 x64: 1/1 in 16 s, sentinels and view state unchanged, host envelope equal within the documented host tolerance).
R6.4 (18 November 2026) adds the grouping stage to Office, ahead of the lifecycle and clipboard rows: `StagedShapeGrouper.Group` consumes R6.3's composition outcome and verifies the host's group — membership exactly the staged set, child order equal to the scene's creation order, and the envelope equal to the R6.3 staged bounds through `StagedEnvelopeCheck`, which gained an optional tolerance so a host read-back passes `HostOwnedGeometry.GeometryMatchTolerancePt` rather than stating a second notion of equality (the default stays `GeometryMath.Epsilon`, so every R6.3 call site is unchanged) — and ungroups the group on any mismatch. `IShapeGroupingPort`/`ExcelShapeGrouper` are the new narrow port and adapter: select by exact staged name (never a sheet scan), preflight every name before `Shapes.Range`, `ShapeRange.Group`, stamp `ShapeStagingTag.GroupName` (`GanttCreatorStaging:export-group`; the colon-free identifier cannot collide with a scene primitive id) plus the recomputed staging tag, `xlMove` and `Locked`, and read back `GroupItems` and the envelope; the ADR-0008 D4 guard-first query and the architecture test's mutating registration are in place. **The group is a temporary staging shape (D1 amendment)** — staging-tagged, invisible to the live reconciler, deletable by the staging writer (deleting a group deletes its children), and counted by the composer's `StagingAlreadyPopulated` pre-flight. **The D2 child-order probe is measured:** Excel 16.0 x64 reported `GroupItems` in the scene's creation order for all 80 staged shapes. **No Core scene, schema, or catalogue value moved** and the project boundaries did not move. Tests: `StagedShapeGrouperTests`, `ExcelShapeGrouperTests`, the group-identity fact in `ShapeStagingOwnershipTests`, the tolerance arms in `StagedEnvelopeCheckTests`/`GeometryMathTests`, and the live `StagedGroupingIntegrationTests` (Excel 16.0 x64: 1/1 in 9 s).

R6.5 (18 November 2026) adds the staging lifecycle to Office, ahead of the clipboard and command rows: `src/GanttCreator.Office/StagingLifecycle.cs` — `StagingLifecycle.Run(StagingLifecycleRequest)` opens the R4.2 `IApplicationStateScope` (screen updating, events, alerts, status text, selection capture), composes the full scene through `ComposeFullScene`, registers the composer's staged ids as the birth registry (R6.2's D3 hook, in creation order), groups through `StagedShapeGrouper.Group`, invokes the R6.6 copy seam (`Func<StagedGroupOutcome, StagingCopyResult>`, a minimal opaque carrier R6.5 defines), and in `finally` deletes the verified group first — reverse creation order — then every registered child newest-first, treating `ShapeWriteRefusal.NotFound` as the goal state; the scope disposes after every delete, so the selection and five-setting restores run even when the body threw. **Residue is reported, never hidden:** a failed delete is recorded once and forces `StagingLifecycleRefusal.CleanupResidue` naming the survivors, and a post-cleanup ownership-proven staging `ListOwned()` read catches residue the registry cannot know about; `EditablePanelStagingComposer.Stage` now also runs its birth-list cleanup when a create **throws** (rethrowing unchanged), closing the gap a throwing create exposed. **The D2 deletion-order probe is measured:** the live success body staged 80 shapes on Excel 16.0, the group delete succeeded, all 80 child deletes answered `NotFound` (the host removes children with the group), 81 deletes and zero residue. **No Core, schema, catalogue, or project-boundary change.** Tests: `tests/GanttCreator.Office.ContractTests/StagingLifecycleTests.cs` (14 facts: create refusal, throwing create, composer-cleanup residue, group refusal/verification mismatch, throwing/refusing copy, failed cleanup delete, scope member failure, coalesced refresh during the copy, unowned sentinels, empty composition, null guards) and the live `tests/GanttCreator.Office.IntegrationTests/StagingLifecycleIntegrationTests.cs` (Excel 16.0 x64: 2/2 in 31 s — success plus forced mid-composition and grouping failures, each with zero staged residue, intact live chart, sentinels and view state).
R6.6 (18 November 2026) adds the verified clipboard copy to Office, ahead of the command row: `StagingShapeAdapter` (the shared target resolution and staging ownership proof extracted from `ExcelShapeGrouper`, whose R6.4 tests stay green **with no edits** — the purity proof; a base class rather than a composed helper, because composition would bypass the test subclasses' seam overrides), `IShapeCopyPort`/`ExcelShapeCopier` (guard-first, ownership by recomputed tag, `Shape.Copy` on the proven proxy), `IClipboardFormatReader`/`WindowsClipboardFormatReader` (the `user32` `EnumClipboardFormats` route the R6.7 spike measured with; typed `clipboard-unavailable:0x…` failure; internal virtual seams), and `StagedShapeCopier`/`StagedCopyRefusal` (success only when both `Excel 2007 Internal Shape` and `Art::GVML ClipFormat` are present; `ClipboardUnavailable` and `ExpectedFormatAbsent` typed refusals). `StagingCopyResult` gains `Refusal`/`PortRefusal` additively, and `ProtectionGuardFirstTests` classifies the six new files read-only (the copier consults the guard at its boundary) and recognises the shared `CheckEntryGuard` seam. **No Core, schema, catalogue, or project-boundary change**; the Office project gains `AllowUnsafeBlocks` for `LibraryImport`'s generated marshalling. Tests: `StagedShapeCopierTests`, `WindowsClipboardFormatReaderTests`, `ExcelShapeCopierTests`, four zero-residue matrix rows in `StagingLifecycleTests`, and the live `ClipboardCopyIntegrationTests` (Excel 16.0 build 20527 x64: 1/1 in 17 s, observed-set divergences 0, post-cleanup paste materialised and ungrouped to the staged child count).

R6.8 (19 November 2026) wires the command and the Export group: `src/GanttCreator.AddIn/CopyEditableCommand.cs` owns the editable-export pipeline order — read, validate, configuration, measurement, export request, the `ExportIncludeDataPanel` selection, bounds, then `StagingLifecycle.Run` — through delegate seams (`ExportRequestBuild`/`ExportBoundsResolve`/`StagingLifecycleRun`), maps every typed refusal to one actionable line, and presents the D1 count sentence (plus the owner's 2026-11-19 dropped-row clause) on the status bar, or the dialog when `IExcelApplicationAdapter.IsStatusBarVisible` reports the status bar hidden. `EditableExportRequest` (beside `ExcelSceneBuildRequestFactory`) is the named export-assembly doorway this command and R7.6 call. `Ribbon.xml` gains `grpExport` with `btnCopyEditable` (`RibbonControlIds.CopyEditable`/`ExportGroup`), gated in `RibbonState.IsEnabled` and visible through `RibbonState.IsVisible`; the glyph is `copy-editable` in `gen-ribbon-glyphs.ps1`. Tests: `tests/GanttCreator.AddIn.Tests/CopyEditableCommandTests.cs` (33 facts), the gate/visibility facts in `RibbonStateServiceTests`, the updated gated-controls pin in `GanttRibbonTests`, and the live `tests/GanttCreator.Office.IntegrationTests/CopyEditableIntegrationTests.cs` (one-click, busy-clipboard, and wiring-spike facts; Excel 16.0 build 20527: 80 staged, paste 1 group of 80, residue 0). The integration test project now references the add-in assembly (test-only, via internals visibility) — the only project-graph change.

**R8.2a entry points (2026-11-23).** The pinned-font decision is
[ADR-0070](adr/0070-font-pinning.md). The probe is
[`tests/GanttCreator.Raster.Tests/FontProbeTests.cs`](../tests/GanttCreator.Raster.Tests/FontProbeTests.cs),
carrying `[Trait("Category", "FontProbe")]`; the routine entry points
[`scripts/test-non-office.ps1`](../scripts/test-non-office.ps1) and
[`scripts/verify.ps1`](../scripts/verify.ps1) exclude that category, pinned by
[`scripts/ci-parity.Tests.ps1`](../scripts/ci-parity.Tests.ps1), because a
GitHub-hosted runner has no Office cloud fonts. The reference-machine evidence
command is `dotnet test tests/GanttCreator.Raster.Tests/GanttCreator.Raster.Tests.csproj -c Release --filter "Category=FontProbe"`.
The probe proved that SkiaSharp's system font manager cannot see Office cloud
fonts and that `SKTypeface.FromFile` resolves the four pinned Aptos faces;
`AptosTextMetrics`, `FontAdvanceTable` and `gen-font-advances.py` are unchanged
and remain the measurement authority.

**R8.3 entry points (2026-11-23, landed).** `src/GanttCreator.Raster/PinnedFontSet.cs`
holds the four-face pin (the ADR-0070 D2 identities) and `PinnedFontSource.cs`
the single resolver: the explicit `SKTypeface.FromFile` route, the fail-closed
identity check with the typed `PinnedFontRefusal` set, and a process-wide
cache of verified faces. The R8.2a probe now consumes both, so the probe and
the renderer cannot disagree (ADR-0070 D5). Tests: `PinnedFontSourceTests`
(host-free: pin integrity, family/weight mapping, one positive per refusal
arm, the missing-root/corrupt-face/disposed-source paths) and the refactored
`FontProbeTests` (reference machine, `Category=FontProbe`: the five original
facts plus the resolver cache identity and the emitted-glyph coverage of the
four faces, and `SceneRasterTextTests`/`SceneRasterTextRefusalTests` pin the
text branch).

Hatch and dash are `HatchPatternPainter` and `StrokeDashMap`. The painter draws
the 45° families itself — clipped to the rect or the polygon path, pitch and
line width read once per render from the chart metrics (`HatchPitchPt`,
`HatchLinePt`), the x-intercept step being the perpendicular pitch times √2 —
because the Step-0 probe measured `SKPathEffect.Create2DLine` as
matrix-convention dependent. `StrokeDashMap` is the closed `GanttStrokeDash`
table in stroke-width multiples with an `ArgumentOutOfRangeException` arm, so an
unmapped member refuses rather than drawing the nearest pattern. Every stroke
path (`DrawLine`, `DrawRect`, `DrawPolygon`) wears its dash and cap. Tests:
`SceneRasterPatternTests` (host-free — measured pitch and orientation, the
`None`/no-stroke-colour arms, per-member dash runs, the unmapped-style refusal,
and hatch+dash byte determinism).

The goldens are `tests/golden/raster/`: category-1 (`GoldenRasterBaselineTests`),
category-3 (`GoldenRasterBaselineTests`, hatch/dash, host-free so the routine
gate compares it) and category-2 (`GoldenRasterTextBaselineTests`, the text
scene, `Category=FontProbe` because it needs the Office cloud fonts, with a
committed `.identity` naming the four faces the bytes came from). Regeneration
is the explicit `GANTTCREATOR_RASTER_GOLDEN_OUT` route the R8.2 class documents;
re-running it left the category-1 baseline byte-identical
(`1947966d…22c321` before and after), so the writer itself is pinned by that
fact.

**R8.4 entry points (2026-11-23).** `tests/GanttCreator.Raster.Tests/GoldenRasterRepresentativeTests.cs`
holds the five owner-ratified representative baselines: the committed
`tests/golden/scene/reference-scene.json` loaded through public
`SceneSnapshot.Deserialize` and rendered at 29.7 cm / 45.16 cm / 36.12 cm
(preset arms derived from `SizePresets.WidthPt` at full precision) and
800 px / 2400 px (the ratified pixel arms). Each arm compares against its
`tests/golden/raster/representative-<key>.meta` sidecar: exact pixels from
`ExportSize.ToPixelsFromPoints` (3508×1906, 5333×2898, 4267×2318, 800×435, 2400×1304),
the SHA-256 digest of the exact BGRA buffer (the owner's 2026-11-23 storage
ruling; the human-review `representative-<key>.png` is the only committed
image), DPI 300, `cpu-raster`, antialias, SkiaSharp 4.157.0.0, the four-face
`FontIdentity`, OS, culture, and `mode=exact`. Scene-derived exact-byte
presence probes cover an alternate band, an activity bar and a milestone
marker, and tamper/no-write facts prove a corrupted digest or metadata field
is reported by name while the comparison never regenerates. The suite carries
`Category=FontProbe` (the scene carries text) and writes only through the
explicit `GANTTCREATOR_RASTER_GOLDEN_OUT` route; the Raster test project copies
the shared scene beside `golden/raster/`. The reference request's `LabelStyle`
and `ReferenceSceneBuilder.FrameTheme` now carry the catalogue typography and a
text colour (the 2026-11-23 fixture-typography ruling — the scene must name its
own fonts — with the golden scene regenerated style-only). Core prerequisite
facts: `GoldenSceneSnapshotTests.The_committed_scene_deserializes_to_the_fixture_built_scene`
(the F2 structural arm; the byte round trip has existed since R3.12) and
`SceneProfileEquivalenceTests` (the F3 Raster≡EditableExport pin with a
`LiveExcel` sensitivity control). KNOWN-LIMITATIONS **L4 closed**.

**R8.5/R8.6 entry points (2026-11-23).** `src/GanttCreator.Raster/PngExportEncoder.cs`
is the encoder plus density patch: the pinned SkiaSharp encoder writes no `pHYs`
(probed: `IHDR → sBIT → IDAT → IEND`), so exactly one `pHYs` chunk (11811 px/m,
metre unit) is inserted after `IHDR`, and any density chunk a future encoder
emits is replaced rather than duplicated. `PngCrc32` is the sole CRC authority,
`PngChunkReader` the internal chunk walk shared by the patch and the validator,
and `PngExportBytes` carries the bytes plus their declared `PixelDimensions`
(no per-instance DPI copy). `PngFileValidator` re-reads a written file from
disk and checks signature, exact `IHDR` dimensions, `pHYs` density/unit,
non-empty summed `IDAT`, and every chunk CRC. `AtomicPngFileWriter` writes a
random-named same-directory temp, flushes, validates from disk, then atomically
replaces the target (`File.Replace` for an existing target, `File.Move`
otherwise — both probed on NTFS); every refusal is one of
`PngWriteRefusal.{UnwritablePath, LockedTarget, WriteFailed, ValidationFailed}`
carrying one actionable message and one technical record, with the temp removed
in `finally`. `PngWriteSeam` is the public failure-injection seam (the
`PinnedFontSource` pattern). Tests: `PngCrc32Tests`, `PngMetadataTests`,
`PngFileValidatorTests`, `AtomicPngFileWriterTests`, with the independent
byte-level parser in `PngTestSupport` (host-free, no FontProbe category).

**R8.8 entry points (2026-11-24).** `src/GanttCreator.AddIn/ExportPngCommand.cs`
runs the Export PNG click: stage 0 runs the existing silent refresh only when
`RibbonStateService.ChartRenderCurrent` is false, the shared
`EditableExportPreflight` supplies the fresh composition bounds, `ExportSize`
turns those bounds into pixels at the chart's own size (no width input), and the
target — `PngExportTarget.Clipboard` by default, `File` when toggled — delivers
through `WindowsPngClipboardPort` (WinForms `Clipboard.SetImage` plus a verified
format read-back through the R6.6 `IClipboardFormatReader`) or the save dialog
plus `AtomicPngFileWriter`. `PngFontGate` resolves every family and weight the
export scene names through `PinnedFontSource` before delivery: an unresolvable
family is rebuilt to `GanttCatalogues.LabelFontFamily` through the validated
`SceneStyle` constructor and reported in the success line and the
`gantt.export font-fallback` record, while a missing pinned set returns the
original scene so the renderer's typed refusal stands (ADR-0070 D3 amendment).
`GanttPngExport` owns the two schema-28 settings keys (`PngExportTarget`,
`LastPngExportFolder`), `PngExportPreferences` the session snapshot seeded by the
activation read, and `RibbonStateService` the folder precedence (remembered
folder, else `IExcelApplicationAdapter.ActiveWorkbookFolder`). The Export PNG
ribbon control is the `spbExportPng` split button with radio-style clipboard/file
toggles. Tests: `PngFontGateTests`, `ExportPngCommandTests`,
`ExportPngWrittenFileTests`, and `GanttPngExportTests`, with the independent
`PngFileInspection` reader proving the written file's dimensions and density.

**R9.1 entry points (2026-12-10).** `src/GanttCreator.Core/Operations/OperationBudget.cs`
is the per-operation deadline/cancel contract (`Checkpoint`, `ShouldAbort`, monotonic
`TimeProvider` elapsed), and `OperationAbortedException` carries the checkpoint result.
`src/GanttCreator.Raster/RasterRenderSession.cs` is the resumable render: pinned faces
resolved once, `RenderNext(maxPrimitives, budget)` in scene order, and one owned
`RasterRenderResult` transferred on the final chunk; `SceneRasterRenderer.Render`
delegates to it. `PngExportEncoder.Encode(result, budget)` checks
`png.encode.before`/`png.encode.after`; `AtomicPngFileWriter.Write(..., budget)` checks
`png.write.before`, `png.write.temp-written`, `png.write.validated` and
`png.write.before-replace` and returns `PngWriteRefusal.Cancelled`/`DeadlineExceeded`.
`src/GanttCreator.AddIn/ExportPngCommand.cs` exposes `Run` (injected seams, inline) and
`RunChunked` (the session in 64-primitive chunks posted through
`ExcelAsyncUtil.QueueAsMacro`), with `ExportProgressForm` as the modeless Cancel view.
Tests: `OperationBudgetTests`, `RasterRenderSessionTests`, `PngEncodeCancellationTests`,
the extended `AtomicPngFileWriterTests`, and `ExportPngChunkedTests`.

**R9.7 entry points (2026-12-10).** The crash-recovery matrix has two halves.
`tests/GanttCreator.Office.ContractTests/CrashRecoveryMatrixCompletenessTests.cs` owns the
committed 29-row stage x failure matrix and the three N/A cells as code-owned data, resolves
every cited test by reflection against the built sibling test assemblies (a missing assembly
is a named failure, never a silent pass), and pins the four cases: every row has a test or a
documented N/A, every stage appears, every failure class appears, and a planted missing row
fails the same checker. `tests/GanttCreator.Office.IntegrationTests/ExportCrashRecoveryMatrixTests.cs`
owns the eleven live-host rows and the cross-row
`Every_row_asserts_one_message_one_record_and_zero_residue` theory; it captures a
`WorksheetSnapshotReader` snapshot and the five-setting application state around each case.
Row 11 is a skipped fact marked `Not constructible without a new seam` because
`PowerPointTransferAdapter.AttachOrStart` constructs its own application and has no injectable
attach factory; no production seam was added. The recording artefact is
[docs/evidence/R9.7-crash-recovery-matrix.md](evidence/R9.7-crash-recovery-matrix.md), where
every live result is `Not recorded - human host` until `verify-office.ps1` runs on the
reference host and the clean Windows 11 row is `untested`.

**R9.8 entry points (2026-12-10).** The standing offline guard is test-only, in
`tests/GanttCreator.Architecture.Tests`: `ShippedAssemblyLocator.cs` locates the four shipped
assemblies under `src/<Project>/bin/<active configuration>/` (excluding `ref/` and `publish/`,
with a named `DirectoryNotFoundException` for a missing build);
`NetworkApiScanner.cs` applies the closed reference, call-family IL
(`call`/`callvirt`/`newobj`/`ldftn`, decoded with the runtime opcode table and resolved with
`Module.ResolveMethod`) and P/Invoke rules, executing no product code and loading no native
library; `NetworkApiGuardTests.cs` carries the clean scans, the four-assembly pin, the
Office/AddIn zero-skip proof, the warning-fails guard and the HttpClient, wininet, user32,
planted-`System.Net.Sockets` and missing-path controls. `GanttCreator.Architecture.Tests`
targets **`net10.0-windows`** with `<UseWindowsForms>true</UseWindowsForms>` and
`<EnableWindowsTargeting>true</EnableWindowsTargeting>` (the measured R9.8 decision, also
listed in `WindowsTargetingTests.ExpectedWindowsProjects`); its lock file's framework key is
`net10.0-windows7.0`. The package inspection table and the disconnected-machine procedure
are [`docs/evidence/R9.8-offline-acceptance.md`](evidence/R9.8-offline-acceptance.md), where
every human observation is `Not recorded - human host`.

**R10.1 entry points (2026-12-11).** `tests/GanttCreator.Architecture.Tests/SupportedOfficeMatrixTests.cs`
is the schema validator for [`docs/SUPPORTED-OFFICE-MATRIX.md`](SUPPORTED-OFFICE-MATRIX.md):
the five named facts (ten columns in order, closed result set, supported-row
evidence path and `yyyy-MM-dd` date, unsupported-row reason, `clean-win11`
`supported`), the five positive controls on constructed bad rows, and the
consumer check that R9.7 and R10.5 name the matrix path and the `supported`
selection rule. It parses the committed Markdown table only; no production
code reads the matrix. The record-step evidence record is
[`docs/evidence/R10.1-supported-office-matrix-record.md`](evidence/R10.1-supported-office-matrix-record.md);
the `runner-primary` human-host step completed 2026-12-14 from
owner-supplied live values, and the `clean-win11` Office build was
updated to `16.0.20625.20232` on 2026-12-18 from owner-supplied About
Excel values (the `clean-win11` Channel stays `Not recorded`; no Licence
ID is recorded).

**R10.2 entry points (2026-12-11).** `scripts/build-release.ps1` and
`scripts/publish-addin.ps1` accept `-Version` (the three version properties
via `scripts/release-version.ps1`, which also owns the trailing-separator
normalisation) and `-DryRun`; `build-release.ps1 -OutputPath` passes
`ExcelDnaPublishPath` because Excel-DNA packs at build time.
`scripts/compare-release-builds.ps1` is the two-clean-build determinism
harness (clean-tree and `0.0.0` refusals, exact-path allowlist at
`docs/evidence/R10.2-variance-allowlist.json`, manifest via
`scripts/write-checksum-manifest.ps1`); it shuts the build servers down
before arm A and invokes the build/publish scripts as subprocesses (measured
node-reuse path-map variance). Tests: `scripts/build-release.Tests.ps1`,
`scripts/publish-addin.Tests.ps1`, `scripts/write-checksum-manifest.Tests.ps1`,
`scripts/compare-release-builds.Tests.ps1` (27 facts, discovered by
`test-scripts.ps1`). The measured record and the 2026-12-18 owner-confirmed
installed layout (AppData payload just the `.xll` and `.dll`, consistent
with the unchanged two-file R10.7 inventory) are
[`docs/evidence/R10.2-release-packaging-record.md`](evidence/R10.2-release-packaging-record.md);
no Excel prompt or loaded-path observation beyond that confirmation is
claimed.

**R10.3 entry points (2026-12-11).** `scripts/sign-release.ps1` is the
secret-free Authenticode signing hook: environment-injected certificate
(`-CertificatePath`/`GANTTCREATOR_SIGNING_PFX_PATH`, password via
`-CertificatePassword`/`GANTTCREATOR_SIGNING_PFX_PASSWORD`, never written
to disk or evidence), `-AllowUnsigned` unsigned record (exit 0; exit 1
without), unloadable certificate exit 2, release mode (no
`-AllowUntrustedChain`) requiring a timestamp server (exit 1),
sign/verify failure exit 3, and `signing.json` evidence (default
`scripts/_artifacts/release-manifest/signing.json`) consumed by R10.5/R10.8;
the final R10.2 `checksums.sha256` is written after signing. The tool is
the built-in `Set-AuthenticodeSignature`/`Get-AuthenticodeSignature` pair
(`signtool.exe` is not installed and not used); the `.xll` route is
`direct` on the reference host (Step-0 probe, 2026-12-11) with the
`.dll`-staging fallback retained. Tests:
`scripts/sign-release.Tests.ps1` (7 facts, discovered by
`test-scripts.ps1`). The probe record, the 2026-12-18 owner-confirmed
self-signed signed candidate (self-signed hook evidence only; no Excel
prompt observation invented) and the public Trust Center gate blocked on
the deferred certificate (D-G5/L22, not waived by the 2026-12-18 ruling)
are [`docs/evidence/R10.3-signed-load.md`](evidence/R10.3-signed-load.md).

**R10.4 entry points (2026-12-11).** `scripts/install-addin.ps1` is the
per-user route (a) installer: `-Install`/`-Update <bundlePath>` verify
`checksums.sha256` and `version.json` `fileVersion` against the XLL before
any change (exit 2), place the XLL in
`%LOCALAPPDATA%\GanttCreator\<version>\`, repoint the `current` junction,
and write `install.json` atomically; `-Rollback` swaps back to
`previousVersion` (exit 3 when none is recorded); `-Uninstall` removes
`current`, the version folders and `install.json` (logs kept unless
`-RemoveLogs`) and never touches a workbook; `-Register`/`-Unregister`
refuse until the named Microsoft primary source is recorded. Tests:
`scripts/install-addin.Tests.ps1` (11 facts: the nine named smoke facts
plus the `-Register` refusal and `-WhatIf` positives, discovered by
`test-scripts.ps1`). The clean-PC rehearsal record (2026-12-13, plus the
2026-12-18 owner confirmations of the installed payload and clean-machine
install sequence) is
[`docs/evidence/R10.4-install-rehearsal.md`](evidence/R10.4-install-rehearsal.md).

**R10.5 entry points (2026-12-11).** `scripts/collect-release-evidence.ps1`
is the release evidence collector: it parses
`docs/SUPPORTED-OFFICE-MATRIX.md` (`supported`/`untested` rows recorded,
`unsupported` not), requires one `G-OFFICE` and one `G-FONT` result per
supported row plus exactly one result per host-free gate (green only at
`exitCode` 0) from a `-GateResults` JSON document, verifies the R10.2
`checksums.sha256` entries and the presence of the R10.7 SBOM/notices and
R10.3 `signing.json` (every refusal exits 2 before any catalog exists),
writes `evidence.json` (schemaVersion 1) into `-ManifestRoot`, creates a
version-2 `evidence.cat` with `New-FileCatalog`, signs it through
`sign-release.ps1` (certificate via `-CertificatePath`/environment; the
PFX password is inherited from the environment, never a parameter), and
verifies with `Test-FileCatalog`; `-AllowUnsignedCatalog` is the explicit
test path. Tests: `scripts/collect-release-evidence.Tests.ps1` (14 facts:
the eight named facts plus positives for the remaining validators,
discovered by `test-scripts.ps1`). The complete-run record is
[`docs/evidence/R10.5-full-suite-run.md`](evidence/R10.5-full-suite-run.md):
R10.5 is owner-deferred and accepted in principle on 2026-12-18 (L31),
with actual gate statuses unchanged (no complete run, signed catalog or
`G-SIGN`/`G-OFFICE`/`G-FONT` pass claimed).

**R10.6 entry points (2026-12-12).** `scripts/check-r10.6-exploratory-checklist.ps1`
validates the committed exploratory checklist
[`docs/evidence/R10.6-exploratory-checklist.md`](evidence/R10.6-exploratory-checklist.md):
the fifteen cases E1–E15 in order with their fixed titles and non-empty
action/expected cells, plus the human-role (`release-owner` = Gekko,
OD1), exploratory-run-complete and clean-PC exit demonstration owed markers (every refusal exits 2
naming the case or marker). Tests:
`scripts/check-r10.6-exploratory-checklist.Tests.ps1` (9 facts: the
committed-checklist pass plus positives for the missing-file,
missing-case, out-of-order, wrong-title, blank-action, blank-expected
and missing-marker validators, discovered by `test-scripts.ps1`). The
checklist file itself carries the run-record/finding-record contracts.
The dated run record is
[`docs/evidence/R10.6-exploratory-run-2026-12-14.md`](evidence/R10.6-exploratory-run-2026-12-14.md)
(performed 2026-12-14; E1–E15 owner-confirmed complete and tested on
clean-win11, findings none). The remaining Phase 10 exit demonstration
replayed by a second human / R10.6-R10.8 candidate requirements were
waived/accepted closed by the release owner on 2026-12-18 ("not required,
proven it works. move on"); the historical clean-PC exit demonstration
owed marker remains dated pre-waiver history, no unobserved replay is
claimed executed, and no tag is created.

**R10.7 entry points (2026-12-12).** `scripts/generate-sbom.ps1` is the
SBOM generator slice: CycloneDX 1.5 JSON from the committed
`packages.lock.json` files under `src/` and `tests/` (non-`Project`
`resolved` versions deduplicated by `id@version`), a deterministic
`serialNumber` (first 16 bytes of the SHA-256 over the ordinal-sorted
`id@version` lines), in-script structural validation with lock-file
equality (every refusal exits 2), and `-ValidatePath` for validating
an existing SBOM; the default output is the gitignored release-manifest
artifact R10.5's collector consumes by path. Tests:
`scripts/generate-sbom.Tests.ps1` (10 facts: dedupe/`Project`
exclusion, byte-identical reruns, and positives for the
missing-lock-file, injected-extra-entry, missing-purl, set-mismatch,
wrong-specVersion, duplicate-bom-ref, unsorted, unresolved-version and
empty-set validators, plus the committed lock files; discovered by
`test-scripts.ps1`). The remaining R10.7 slices landed the same day:
`scripts/generate-third-party-notices.ps1` generates
[`docs/THIRD-PARTY-NOTICES.md`](THIRD-PARTY-NOTICES.md) from the SBOM
and the restored nuspecs (the PowerPoint PIA, with no licence element,
is a recorded open question; 7 facts in
`scripts/generate-third-party-notices.Tests.ps1`);
`scripts/check-release-inventory.ps1` cross-checks the publish
directory, SBOM and
[`docs/evidence/R10.7-approved-inventory.json`](evidence/R10.7-approved-inventory.json)
(11 facts in `scripts/check-release-inventory.Tests.ps1`, including the
committed inventory matching the committed-lock SBOM set); CI passes
`-FailOnVulnerability` to the vulnerability scan, asserted by
`scripts/ci-parity.Tests.ps1`; and
`scripts/check-workflow-action-pins.ps1` requires every workflow action
to be pinned to a full commit SHA (9 facts in
`scripts/check-workflow-action-pins.Tests.ps1`, including the committed
workflows). The inventory-confirmation record is
[`docs/evidence/R10.7-inventory-check.md`](evidence/R10.7-inventory-check.md),
where the human-host confirmation is owner-recorded 2026-12-18 (installed
AppData payload just the `.xll` and `.dll`; install sequence works on a
clean machine; approved inventory unchanged); the PowerPoint PIA licence
terms remain unrecorded/open with no terms invented.

**R8.9a entry points (2026-11-26).** `src/GanttCreator.Core/ConfigIntegrity/AdditiveSchemaUpgrade.cs` is the pure gate for a one-step, settings-only schema bump: a stored version exactly one behind whose key list is an exact prefix of `GanttCatalogues.Settings` plans the appended rows, and every other shape is refused (ADR-0073). `IConfigCatalogueReader.ObserveSchema`/`ExcelConfigCatalogueReader.ObserveSchema` read the stored version and settings keys without validating the catalogue, and `ExcelConfigIntegrityChecker` turns a successful plan into `SchemaVersionOlderAdditive` (AutoRepair); structural damage stays `SchemaVersionOlder`/`CatalogueHashMismatch`. `IConfigCatalogueWriter.UpgradeAdditiveSchema`/`ExcelConfigCatalogueWriter.UpgradeAdditiveSchema` append the defaults and rewrite only `tblGanttSettings` and `tblGanttConfig` under one guard, preserving `tblGanttMetrics`, `tblGanttStyles`, present values and the workbook ID; `ExcelConfigRepairer` routes the additive finding there instead of the full catalogue write. `SchemaVersionMismatchMessage` names Repair, not Initialise. Tests: `AdditiveSchemaUpgradeTests`, the additive fact in `ConfigIntegrityCheckerTests`, the narrow-writer routing fact in `ConfigRepairerTests`, the preservation and idempotence fact in `ConfigCatalogueWriterTests`, and the updated `GanttSchemaVersionTests`, `GanttConfigCatalogueTests` and `SchemaVersionMismatchMessageTests`.

Read the [implementation-guide manifest](work-items/IMPLEMENTATION-PLAN.md), the current [work item](work-items/), and [STATUS](STATUS.md); use scoped live symbol queries, narrowing truncated results. A symbol outline is only a locator, treat it as navigation aid, not as compiler or reference evidence — verify any finding against current source.
From the repository root: `pwsh ./scripts/check-md-links.ps1` checks links, not semantic accuracy.
After staging intended changes: `pwsh ./scripts/verify-quick.ps1`; after committing with a clean tree: `pwsh ./scripts/verify.ps1`. `verify.ps1` runs the changed-code mutation gate as its step 14 via [`mutation-gate.ps1`](../scripts/mutation-gate.ps1); on a long-lived branch the gate halts when `--since origin/main` spans more than 30 Core files, and the sanctioned remedy is `pwsh ./scripts/verify.ps1 -MutationSince <nearer merge-base>` (recorded in R3.13), never a threshold change. The NuGet vulnerability scan is CI-only since W15 ([`scan-vulnerable-packages.ps1`](../scripts/scan-vulnerable-packages.ps1)); it needs network access, which the local gate must not require.
Live Office checks are separate: `pwsh ./scripts/verify-office.ps1` when required, and the R7.7 transfer soak runs on the reference machine only via `pwsh ./scripts/verify-transfer-soak.ps1` (its own measured deadline; excluded from every routine gate); see [verification policy](05-GIT-QUALITY.md).

R5.19 (16 November 2026) adds one commit gate and one generator inside `verify-quick.ps1`: [`check-ribbon-glyphs.ps1`](../scripts/check-ribbon-glyphs.ps1) verifies that every control declares `getImage`, that the ribbon and the generated [`RibbonGlyphCatalog.g.cs`](../src/GanttCreator.AddIn/RibbonGlyphCatalog.g.cs) agree, and that each glyph exists in both palettes at its declared size with an approved stroke colour; [`gen-ribbon-glyphs.ps1`](../scripts/gen-ribbon-glyphs.ps1) is the generator that must be rerun, not edited, when a glyph changes. `check-ribbon-icons.ps1` stays wired but now reports that no `imageMso` id remains on this tab.

**R2.11 entry points (2026-12-03).** `src/GanttCreator.Core/Paste/` owns the host-free paste pipeline: `ActivityPasteParser` (candidate/header/profile/footer/WBS orchestration), `PasteTextScanner`, `PasteTableShape`, `PasteDateParser`, `PasteRowClassifier` and `PasteHtmlTableConverter`, with the option/result records in `PasteRecords`/`PasteEnums`. `src/GanttCreator.Office/` owns the clipboard payload read (`IClipboardPayloadReader`, `WindowsClipboardFormatReader.ReadPayload`, `ClipboardHtmlPayload`), the bulk write (`IGanttRowBatchAppender`, `ExcelGanttRowInserter.InsertMany`, `GanttRowBatchOutcome`) and the undo delete (`IRowBatchDeleter`, `ExcelRowBatchDeleter.RemoveRows`). `src/GanttCreator.AddIn/` owns `PasteActivitiesCommand` (silent/preview), `PastePreviewForm`, `PasteUndoSession` and `UndoPasteCommand`, reached from the Data group's `spbPasteActivities` split button and `btnUndoPaste`. Tests: `PasteActivityListTests` and `PasteHtmlTableConverterTests` (Core), `ClipboardPayloadReaderTests`, `GanttRowBatchMatrixTests` and `RowBatchDeleterBlockTests` (Office contract), `PasteActivitiesCommandTests`, `PasteUndoSessionTests` and `UndoPasteCommandTests` (AddIn), plus the `ProtectionGuardFirstTests` classification. Live evidence and the ADR are `docs/evidence/paste-multirow-insert.md` and `docs/adr/0080-paste-bulk-row-insert.md`; the probe is `scripts/probe-paste-multirow-insert.ps1`.
Update this map in the same change as mapped responsibilities, entry points, test locations or commands; inspect working-tree edits before relying on it.
[Implementation plan](work-items/REPO-MAP-navigation.md). No persistent symbol cache or automatic freshness checker is installed.

## R5.23 additions (2026-11-27)

- `EntityTypeTransition` (Core) is the single Type-change rule set; `EntityTypeCatalog.IsStyleKeyUsable` is its shared style predicate.
- `TypeChangeHealCommand` (AddIn) is the change-path entry point, invoked by `GanttRefreshScheduler` before its one render or projection action.
- `ISheetChangeAnalyzer.IsTypeColumnChange` identifies a Type-column burst.
- Tests: `EntityTypeTransitionTests` (Core 17x17 matrix), `RibbonStateRepublishTests`, the scheduler and style-planner facts.

## R5.26 additions (2026-12-06)

The rows above are superseded in the respects below; no project boundary moved and no schema version changed.

- **Core** gains `GanttProtectionSwitch` (`src/GanttCreator.Core/GanttProtectionSwitch.cs`), the one
  `ProtectGanttSheet` parse authority: absent or unreadable means on, only an explicit trimmed,
  case-insensitive `FALSE` opts out. `GanttRefreshOrchestrator` consumes it instead of a private
  constant and predicate.
- **Office** gains the injected open-time seam `IWorksheetProtectionReconciler` /
  `WorksheetProtectionReconciler` (`src/GanttCreator.Office/`): one per-chart
  `Read → Unprotect → Protect(repairCells: true)` cycle, success-gated, with no shape port and no
  render. `WorksheetProtectionArming.Arm` is now success-gated too (a refused release never marks the
  chart armed), and `WorksheetProtectionWindow` invalidates arming when the close protect is refused.
- **Office** gains `IExcelApplicationAdapter.SubscribeWorkbookActivated` and
  `ExcelApplicationAdapter.WorkbookActivatedSubscription`: an activation-only subscription fed by
  `WorkbookActivate` and `WorkbookOpen`, inert when no application is available. Deactivate and
  new-workbook stay on the snapshot-only subscription.
- **AddIn**: `RibbonStateService` gains `SetProtectionReconciler`, `ReconcileProtection`,
  `OnWorkbookActivated`, a chart-entry reconcile in `OnSheetActivated`, the cold-start reconcile in
  `Activate`, and `Refresh(bool reloadSettings = true)`; `RibbonEventWiring` gains the sixth
  activation-only handler; `AddInHost` constructs and injects the live reconciler.
  `ProtectionPreferences.Shared.Reset()` now runs on a workbook-state change before the reconcile.
- **Removed**: `RefreshSheetCommand.RepairOutlineSymbols` and its source pin; the outline symbols are
  restored by the reconcile's `Protect(repairCells: true)`.
- **Tests**: `GanttProtectionSwitchTests` (Core); `WorksheetProtectionArmingTests` and
  `WorksheetProtectionReconcilerTests` plus the extended window and orchestrator protection facts,
  and `ExcelApplicationAdapterTests`' activation facts (Office.ContractTests); the activation,
  preference, wiring and no-schedule facts (AddIn.Tests); the `ProtectionGuardFirstTests` exception
  classification (Architecture.Tests); and `OpenTimeProtectionReconcileIntegrationTests`
  (`tests/GanttCreator.Office.IntegrationTests`, the `OfficeIntegration` trait) for the live
  save/reopen, password, opt-out and second-chart cases.

## R5.27 additions (2026-12-08)

The ribbon surface is re-grouped from eleven groups to eight. No project boundary moved and no
schema version changed. Increment 2 briefly split the two date rows; increment 3 reverts that and
reshapes Format and Chart (see below).

- **RibbonX** (`src/GanttCreator.AddIn/RibbonResources/Ribbon.xml`): `grpColumns`, `grpStyleTheme`
  and `grpPlotSize` are deleted; their controls now live in `grpData`, `grpLabels` (labelled
  "Format") and `grpPlotArea`. `spbCopySend`/`mnuCopySend` and `sepPasteUndo` were added by the
  first increment. Format is now two vertical columns: `boxFormatColumn` holds the chart title and
  the description/date label rows, and `boxFormatTheme` holds the Theme settings split
  (`spbThemeSettings`/`mnuThemeSettings`). That menu IS the custom-style list: a contiguous bank of
  `sty1`..`sty20` rows (`getLabel="GetCustomStyleRowLabel"`, `getVisible="GetCustomStyleRowVisible"`,
  `getEnabled="GetCustomStyleRowEnabled"`, `onAction="OnCustomStyleRowPick"`), and nothing else
  after R5.28 increment 5 (rulings D2/D3): row 1 always reads `None` on the chart arm, rows 2-20
  follow `CustomStyleOptions`, and the duplicate `btnCustomStylesEdit` row and `sepThemeStyles`
  separator are gone; `ddnCustomStyle`, `lblCustomStyle` and `boxCustomStyle` are gone, and
  increment 2's `boxFormatRows` wrapper is dissolved. Each date row is the pre-increment-2 shape —
  `labelControl`,
  `editBox`, icon-only calendar `button` and the Auto `checkBox` as four siblings inside
  `boxPlotStart`/`boxPlotFinish`; increment 3 reverted increment 2's
  `spbPlotStart`/`spbPlotFinish` splits and their menus. Size and Margin are split buttons
  (`spbSize`/`mnuSize`, `spbMargin`/`mnuMargin`) whose primaries are `btnSizeSetup`/`btnMarginSetup`;
  the primaries name the current value through `GetSizeCaptionLabel`/`GetMarginCaptionLabel` and
  open the Page setup form. Their menus are flat lists of plain `button` preset rows —
  `A4Portrait`, `A4Landscape`, `Presentation16x9`, `Presentation4x3`, `SizeCustom` and `Narrow`,
  `Normal`, `Wide`, `Custom` — with no `gallery`; every row calls `OnPresetRowPick`, which delegates
  to the existing `OnSizeChange`/`OnMarginChange`, and the two Custom rows open the form. The two
  dimensions are the read-only labels `lblPlotWidth`/`lblPlotHeight` stacked in `boxPlotReadouts`;
  the retired `edtSizeWidthCm`/`edtMarginCm`, `lblSizeWidth`, `lblSizeWidthUnit`, `lblMarginUnit`,
  `lblSize` and `lblMargin` have no replacement control.
- **AddIn**: `RibbonControlIds` gains `CopySendSplit`/`CopySendMenu`, `ThemeSettingsSplit`/
  `ThemeSettingsMenu`, `CustomStyleRowPrefix`/`CustomStyleRowCount`/
  `CustomStyleRowIds()`, `SizeSplit`/`SizeMenu`/`SizeSetup`, `SizePresetRowIds`,
  `MarginSplit`/`MarginMenu`/`MarginSetup`, `MarginPresetRowIds`, `MarginCustomItem` and
  `PlotWidthLabel`. It loses `CustomStyle`, `SizeGallery` and `MarginGallery`, the three retired
  group constants, the four date-split constants (`PlotStartDateSplit`, `PlotStartDateMenu`,
  `PlotFinishDateSplit`, `PlotFinishDateMenu`), the two edit-box constants (`SizeWidthCm`,
  `MarginCm`) and, in R5.28 increment 5, `CustomStylesEdit`, so a stale reference is a compile
  error. `RibbonState.IsVisible` names the five remaining `Mode != FirstRun` groups;
  `RibbonState.IsEnabled` adds `spbCopySend` to the existing `Ready + active Gantt sheet` arm so
  its arrow cannot stay live beside a disabled primary, keeps the two Auto boxes on the shared
  chart arm (the pre-increment-2 arm restored by the revert), and adds `spbThemeSettings`,
  `spbSize`/`btnSizeSetup`, `spbMargin` to the same shared arm. R5.28 increment 4 (D1) moves the
  margin primary and container to `GetMarginEnabled`, so `btnMarginSetup` leaves the shared arm.
  R5.28 increment 5 deletes `btnCustomStylesEdit` from the theme arm. `IsCustomStyleMenuAvailable`
  is the single availability predicate; the row getters ask it, and `HasUserCustomStyles`/
  `IsCustomStyleListVisible` are the two snapshot reads that distinguish "the registry is empty"
  from "the menu is unavailable". `PageSetupRequest`/`PageSetupSection` are the form's data shape;
  `PageSetupForm` is the one grouped modal dialog; `RibbonStateService.ShowPageSetupDialog`/
  `ApplyPageSetup` are the one dialog seam and the one writer.
- **Callbacks**: `OnPresetRowPick` (1-argument, shared by every size and margin row) delegates to
  the existing `OnSizeChange`/`OnMarginChange`, which route `SizeCustom`/`Custom` to the form.
  `OnPageSetupClick` (1-argument, shared by the two page-setup primaries) opens the form on the
  section named by `control.Id`. `GetCustomStyleRowLabel`/`GetCustomStyleRowVisible`/
  `GetCustomStyleRowEnabled`/`OnCustomStyleRowPick` project, gate and apply the style bank.
  `GetSizeCaptionLabel`,
  `GetMarginCaptionLabel` and `GetPlotWidthLabel` are the value projections; `GetSizeImage`
  serves the Size primary's 32 px picture from the stored preset through `SizeGlyphSlug`
  (`page-portrait`, `page-landscape`, `slide-16x9`, `slide-4x3`, and `scaling` for Custom), with
  an internal resolver overload for tests. `GetSizeWidthCm`/`GetSizeWidthCmEnabled`/`GetMarginCm`/
  `GetMarginCmEnabled` and the two `onChange` handlers retired with their edit boxes.
- **Tests**: `RibbonLayoutContractTests` (`tests/GanttCreator.AddIn.Tests`) has thirteen facts. It
  pins the 99 command-bearing ids (there is no `gallery` element type), the 46 `onAction` and
  2 `onChange` name sets, the 112-entry id-to-`getEnabled` map for commands and all thirteen split
  containers, the eight group ids, split shape, menu legality, box nesting, the two Format columns,
  the date rows as four siblings with no split in `boxChartDates`, and the contiguous twenty-row
  style bank with `GetCustomStyleRowEnabled` on every row; three of the pins carry a mutation
  positive control (deleted id, both-sided rename, dropped gate). `PageSetupCommandTests` covers the
  request validation, the single-write apply path, the refusal restore and the section routing;
  `PageSetupFormTests` covers prefill, field enablement, the read-only height, the grouped page,
  the both-groups OK, font scaling, the `Error:` prefix and the one-write OK / no-write Cancel
  contract.
  `GanttRibbonXmlTests`, `GanttRibbonChartTests`, `RibbonDropdownContractTests`,
  `RibbonCallbackSignatureTests`, `RibbonGlyphAssetsTests`, `RibbonStateSnapshotTests`,
  `AddRowRibbonTests` and `RibbonStateGateTests` carry the updated structural, callback, glyph and
  gate pins, including the row-pick routing positive controls.
