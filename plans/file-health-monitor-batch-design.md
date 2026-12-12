# File-health MONITOR batch — re-ranking and candidate designs

Design only. No code changed. Source of truth for the prior ranking: [`plans/file-health-refactor-survey.md`](plans/file-health-refactor-survey.md:348) (survey plus validation: REFACTOR 10 done, MONITOR 33, HEALTHY 87). Patterns carried over from [`plans/file-health-refactor-design.md`](plans/file-health-refactor-design.md:1): verbatim moves only, entry points/facades unchanged, architecture registries updated same-commit, targeted tests before/after with matching counts. Procedure: [`improve-codebase-architecture`](https://example.invalid/skill) (score = signals × pain ÷ effort; numbers nominate, reading decides), routed via [`gantt-creator-contract`](.roo/skills/gantt-creator-contract/SKILL.md:1), [`00-ponytail`](docs/00-PONYTAIL.md:1), [`02-architecture`](docs/02-ARCHITECTURE.md:1). [`AGENTS.md`](AGENTS.md:1) wins.

## Method and honesty

- **No shell in this mode.** Churn/co-change are **Not run** fresh; the validation pass numbers in [`plans/file-health-refactor-survey.md`](plans/file-health-refactor-survey.md:425) are reused and labelled **stale** (they predate the REFACTOR batch commits, which touched REFACTOR files only — see below). No new churn claim is made.
- LOC: exact total from the `read_file` header (`Showing lines 1-3 of N total lines`) for every MONITOR file read this session. This is the survey's counting basis (validation splitlines = this minus 1 per file).
- Types/file: regex `(class|record|struct|interface|enum)\s+[A-Z]\w*` via `search_files` per file. Nested types counted separately; delegates excluded; partial declarations counted once per file part.
- Every MONITOR suspect below was read at least at its type declarations; the five DESIGN-READY candidates were read at their seams (tails, method outlines, referencers).

## Headline re-measurement result

**No MONITOR file changed materially since the survey.** Every one of the 33 rows re-measures to the identical `read_file` LOC total recorded in [`plans/file-health-refactor-survey.md`](plans/file-health-refactor-survey.md:169), and type counts match except two ±1 corrections already recorded by validation (no verdict change): [`IWorksheetProtectionPort.cs`](src/GanttCreator.Office/IWorksheetProtectionPort.cs:79) is 7 types by regex (survey said 6), and [`WindowsClipboardFormatReader.cs`](src/GanttCreator.Office/WindowsClipboardFormatReader.cs:40) is 2 by regex (survey said 3). This is expected, not suspicious: the completed batch touched only the 10 REFACTOR files (see the post-implementation table in [`plans/file-health-refactor-design.md`](plans/file-health-refactor-design.md:451)), so the MONITOR set is byte-stable in size. What changed is the evidence around them: the two churn-backed god files in MONITOR ([`ExcelSceneBuildRequestFactory.cs`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:40), [`ExcelConfigCatalogueReader.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:43)) now have a proven in-repo precedent — the partial-split pattern used for [`ExcelConfigCatalogueWriter.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48) — which lowers their effort and risk versus survey time.

[`ExcelShapeWriter`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) group re-measured part by part: 474 + 461 + 432 + 430 + 407 + 358 + 321 + 294 + 282 + 233 = 3,692 LOC, identical to survey. **Deferral at 1.3 confirmed** (see table).

### HEALTHY-now-suspect flags (flag only, scope not expanded)

- [`SceneBuilderPhases.cs`](src/GanttCreator.Core/Scene/SceneBuilderPhases.cs:1) — 1,341 LOC, 1 type, created by the C1 extraction in the prior batch. It is now the largest Core file. Reading: one cohesive phase type behind [`SceneBuilder.TryBuild()`](src/GanttCreator.Core/Scene/SceneBuilder.cs:30); no action this batch. Flag for the next survey: if it grows past ~1,500 LOC or its churn rises, it becomes a MONITOR/REFACTOR candidate on size alone.
- No other HEALTHY file was re-measured this pass (out of scope); extraction products [`GanttRowFieldValidator.cs`](src/GanttCreator.Core/GanttRowValidator.cs:32) (779 LOC at prior verification) and [`PasteRoleResolution.cs`](src/GanttCreator.Core/Paste/PasteRoleResolution.cs:1) were not re-read and carry no new claim.

## Re-measurement table — all 33 MONITOR rows

Churn = validation-pass commits/hotspot (stale, pre-refactor-batch). `—` = not in validation top-15; exact count **Not run** (no shell). Score = signals × pain ÷ effort (effort 1 = ≤2 PRs, 2 = ≤5 PRs, 3 = >5 PRs).

| # | File | LOC now (survey) | Types now (survey) | Churn (stale) | Score | Verdict |
|---|---|---|---|---|---:|---|
| 1 | [`LabelPlanner.cs`](src/GanttCreator.Core/Scene/LabelPlanner.cs:218) | 1,019 (=) | 7 (=) | — | 2.0 size-only, pain 1 | DEFER — cohesive planner family; records-only move leaves ~800 LOC builder; revisit if >1,200 LOC or churn rises |
| 2 | [`FrameBandsBuilder.cs`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:74) | 986 (=) | 5 (=) | 30 commits, hotspot 29,550 | 3×2÷1 = 6.0 | **DESIGN-READY (M2)** |
| 3 | [`DelineatorBuilder.cs`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:134) | 965 (=) | 10 (=) | — | 2×2÷1 = 4.0 | **DESIGN-READY (M3)** |
| 4 | [`GanttSheetLayout.cs`](src/GanttCreator.Core/GanttSheetLayout.cs:37) | 645 (=) | 5 (=) | — | 2×1÷1 = 2.0 | **DESIGN-READY (M1)** |
| 5 | [`DestructiveCommandPolicy.cs`](src/GanttCreator.Core/DestructiveCommandPolicy.cs:35) | 270 (new) | 4 (=) | — | <2 | DEFER — small; nested enums are the policy's own vocabulary |
| 6 | [`GanttStyleFamilies.cs`](src/GanttCreator.Core/GanttStyleFamilies.cs:47) | 214 (new) | 4 (=) | — | <2 | DEFER — 214 LOC total; three static classes cost nothing at this size |
| 7 | [`GanttStyleResolution.cs`](src/GanttCreator.Core/GanttStyleResolution.cs:78) | 333 (new) | 5 (=) | — | <2 | DEFER — resolver + change operations are one cohesive concern |
| 8 | [`GanttTableHeaderAlignment.cs`](src/GanttCreator.Core/GanttTableHeaderAlignment.cs:48) | 301 (new) | 8 (=) | — | 1.0 | DEFER — two planners but 301 LOC; split only inside a touching change |
| 9 | [`ExcelSceneBuildRequestFactory.cs`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:40) | 1,228 (=) | 2 (=) | 41 commits, hotspot 50,307 (rank 9) | 3×2÷2 = 3.0 | **DESIGN-READY (M4)** |
| 10 | [`ExcelPanelGridMeasurement.cs`](src/GanttCreator.Office/ExcelPanelGridMeasurement.cs:55) | 917 (=) | 1 (=) | — | 0.5 | DEFER — single cohesive read-only measurement adapter |
| 11 | [`ExcelRowWarningHighlighter.cs`](src/GanttCreator.Office/ExcelRowWarningHighlighter.cs:75) | 872 (=) | 2 (=) | — | <2 | DEFER — single adapter + nested setup; cohesive |
| 12 | [`PowerPointTransferAdapter.cs`](src/GanttCreator.Office/PowerPointTransferAdapter.cs:38) | 771 (=) | 1 (=) | — | <2 | DEFER — deliberate thin COM adapter at the Office boundary (do-not-touch pattern) |
| 13 | [`ExcelApplicationAdapter.cs`](src/GanttCreator.Office/ExcelApplicationAdapter.cs:26) | 755 (=) | 6 (=) | — | 1.0 | DEFER — five nested subscription types belong to the adapter; extract only if it grows |
| 14 | [`ExcelGanttTableReader.cs`](src/GanttCreator.Office/ExcelGanttTableReader.cs:48) | 703 (=) | 1 (=) | — | <2 | DEFER — single cohesive bulk reader |
| 15 | [`StagingLifecycle.cs`](src/GanttCreator.Office/StagingLifecycle.cs:291) | 658 (=) | 7 (=) | — | 1.0 | DEFER — lifecycle + transfer-result family is one concern |
| 16 | [`ChartScopedPorts.cs`](src/GanttCreator.Office/ChartScopedPorts.cs:23) | 116 (new) | 3 (=) | — | 1.0 | DEFER — three unrelated wrappers, but 116 LOC; split inside a touching change, not standalone |
| 17 | [`ExcelSelectionIdentifier.cs`](src/GanttCreator.Office/ExcelSelectionIdentifier.cs:29) | 423 (new) | 3 (=) | — | <2 | DEFER — adapter + its two subscription types are cohesive |
| 18 | [`IOutlineGroupPort.cs`](src/GanttCreator.Office/IOutlineGroupPort.cs:72) | 137 (new) | 5 (=) | — | 1.0 | DEFER — two ports in one file breaks the one-port convention, but at 137 LOC the split is touching-change work |
| 19 | [`IWorksheetProtectionPort.cs`](src/GanttCreator.Office/IWorksheetProtectionPort.cs:79) | 211 (new) | 7 (survey 6) | — | <2 | DEFER — port + sentinel/observation statics are one protection concern |
| 20 | [`WindowsClipboardFormatReader.cs`](src/GanttCreator.Office/WindowsClipboardFormatReader.cs:40) | 506 (new) | 2 (survey 3) | — | <2 | DEFER — reader + nested [`NativeMethods`](src/GanttCreator.Office/WindowsClipboardFormatReader.cs:458) P/Invoke partial is cohesive |
| 21 | [`ExcelParentChildMutator.cs`](src/GanttCreator.Office/ExcelParentChildMutator.cs:56) | 1,447 (validation 1,446 splitlines) | 2 (new) | 15 commits | 0.5 (validated) | DEFER — one guard-first pipeline serves five actions; splitting by action breaks the discipline |
| 22 | [`ExcelConfigCatalogueReader.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:43) | 1,309 (validation 1,308 splitlines) | 1 (new) | 27 commits, hotspot 35,316 | 3×2÷2 = 3.0 | **DESIGN-READY (M5)** |
| 23 | [`GanttRibbon.cs`](src/GanttCreator.AddIn/GanttRibbon.cs:21) | 982 (=) | 1 (=) | 80 commits, hotspot 78,480 | <2 | DEFER — framework-required Excel-DNA discoverable type; never move the type |
| 24 | [`RibbonSnapshotFactory.cs`](src/GanttCreator.AddIn/RibbonSnapshotFactory.cs:56) | 721 (=) | 8 (=) | — | 2.0 borderline, pain 1 | DEFER — the five context structs are private nested and only ~53 LOC (lines 668–720); extraction widens them to internal for negligible gain |
| 25 | [`CopyEditableCommand.cs`](src/GanttCreator.AddIn/CopyEditableCommand.cs:206) | 787 (new) | 4 (=) | — | <2 | DEFER — refusal/outcome/request/command family; siblings already split; watch growth |
| 26 | [`RefreshSheetCommand.cs`](src/GanttCreator.AddIn/RefreshSheetCommand.cs:28) | 703 (new) | 3 (=) | 51 commits, hotspot 35,802 | <2 | DEFER — [`RefreshMode`](src/GanttCreator.AddIn/RefreshSheetCommand.cs:218)/[`RefreshPolicy`](src/GanttCreator.AddIn/RefreshSheetCommand.cs:232) are a deliberate one-owner design (~40 LOC); extraction renames qualified types across ~27 referencers for no size win |
| 27 | [`SendToPowerPointCommand.cs`](src/GanttCreator.AddIn/SendToPowerPointCommand.cs:181) | 828 (new) | 4 (=) | — | <2 | DEFER — same command-family shape as [`CopyEditableCommand.cs`](src/GanttCreator.AddIn/CopyEditableCommand.cs:206); shared preflight already extracted |
| 28 | [`PinnedFontSource.cs`](src/GanttCreator.Raster/PinnedFontSource.cs:203) | 407 (new) | 5 (=) | — | <2 | DEFER — refusal/observation/resolution/exception/source family is cohesive at 407 LOC |
| 29 | [`GanttRibbon.Callbacks.cs`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:7) | 2,237 (=) | 1 (=) | 6 commits | 1.0 (validated) | DEFER — quiet file; type must stay Excel-DNA discoverable; split by ribbon group only on a touching change |
| 30 | [`ExportPngCommand.cs`](src/GanttCreator.AddIn/ExportPngCommand.cs:360) | 1,322 (=) | 8 (+delegates) (=) | 11 commits | 1.0 (validated) | DEFER — continuation types are one strategy family for the export callback |
| 31 | [`ThemeSettingsForm.cs`](src/GanttCreator.AddIn/ThemeSettingsForm.cs:59) | 1,668 (=) | 3 (=) | 31 commits (main file) | 1.3 group (validated) | DEFER — WinForms partial layout is framework-driven |
| 32 | [`ThemeSettingsForm.Handlers.cs`](src/GanttCreator.AddIn/ThemeSettingsForm.Handlers.cs:5) | 1,727 (=) | 4 (=) | 1 commit | 1.3 group (validated) | DEFER — quiet handlers partial; same group verdict as row 31 |
| 33 | [`ExcelShapeWriter`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) group (10 parts) | 3,692 total (=) | 5 in main (=) | 57 commits group; parts 1–3 each | 1.3 (validated) | DEFER — re-measured identical; part seams are cohesive (appearance/geometry/text/host/identity/creation/ownership/placement/update); extract batch state only inside a touching change |

**Result: 5 DESIGN-READY, 28 DEFER.** Five candidates clear score ≥2 on current evidence, so the "design nothing" outcome does not apply.

## Summary table (DESIGN-READY, in implementation sequence)

| Seq | Candidate | Direction | Score | Source before → after |
|---|---|---|---|---|
| 1 | M1 [`GanttSheetLayout.cs`](src/GanttCreator.Core/GanttSheetLayout.cs:37) | Move the four appended resolution types to their own file | 2.0 | 645 LOC / 5 types → ~543 / 1 |
| 2 | M2 [`FrameBandsBuilder.cs`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:74) | Move [`PlotSpanGeometry`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:829), then the text-measurer trio | 6.0 | 986 / 5 → ~758 / 1 |
| 3 | M3 [`DelineatorBuilder.cs`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:134) | Move [`DelineatorLayout`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:755) + group types | 4.0 | 965 / 10 → ~683 / 5 |
| 4 | M4 [`ExcelSceneBuildRequestFactory.cs`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:40) | Partial split (request building / settings resolution) + [`EditableExportRequest`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:1204) to own file | 3.0 | 1,228 / 2 → main <600 / 1 |
| 5 | M5 [`ExcelConfigCatalogueReader.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:43) | Partial split (types/styles/metrics validation; settings/config validation) | 3.0 | 1,309 / 1 → main <650 / 1 across 3 files |

Sequence rationale: M1–M3 are pure Core moves of public types in the same namespace (zero caller edits, no live gate, smallest first). M4–M5 are Office partial splits following the proven [`ExcelConfigCatalogueWriter.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48) precedent; they go last because they carry architecture-registry and live-gate obligations.

---

## M1 — [`GanttSheetLayout.cs`](src/GanttCreator.Core/GanttSheetLayout.cs:37) (score 2.0)

### Target boundary (declarations)

- New [`src/GanttCreator.Core/GanttSheetLayoutResolutions.cs`](src/GanttCreator.Core/GanttSheetLayout.cs:546): moves [`BottomPaddingRefusalReason`](src/GanttCreator.Core/GanttSheetLayout.cs:546), [`BottomPaddingResolution`](src/GanttCreator.Core/GanttSheetLayout.cs:577), [`AnchorRowRefusalReason`](src/GanttCreator.Core/GanttSheetLayout.cs:600), [`AnchorRowResolution`](src/GanttCreator.Core/GanttSheetLayout.cs:630) verbatim (lines 545–645, after the main class closes at line 543). Same namespace `GanttCreator.Core`, same public signatures.
- Preserved: [`GanttSheetLayout.ResolveBottomPaddingRow()`](src/GanttCreator.Core/GanttSheetLayout.cs:354) and [`GanttSheetLayout.ResolveAnchorRow()`](src/GanttCreator.Core/GanttSheetLayout.cs:423) stay in [`GanttSheetLayout.cs`](src/GanttCreator.Core/GanttSheetLayout.cs:37) with unchanged signatures and bodies.
- Stays: everything else in [`GanttSheetLayout.cs`](src/GanttCreator.Core/GanttSheetLayout.cs:37) untouched.

### Staged steps

| Step | Change | Proof |
|---|---|---|
| 1 | Pin: [`GanttSheetLayoutTests`](tests/GanttCreator.Core.Tests/GanttSheetLayoutTests.cs:7) green before the move | Pre-move count recorded |
| 2 | Create [`GanttSheetLayoutResolutions.cs`](src/GanttCreator.Core/GanttSheetLayout.cs:546) with the four types verbatim; delete lines 545–645 from [`GanttSheetLayout.cs`](src/GanttCreator.Core/GanttSheetLayout.cs:37) | Same suite, same count |
| 3 | Guard/re-measure: [`scripts/verify-quick.ps1`](scripts/verify-quick.ps1:1); record before/after in [`docs/STATUS.md`](docs/STATUS.md:1) | Core + architecture suites |

### Blast radius

Referencers of the moved types: [`ExcelPanelGridMeasurement.cs`](src/GanttCreator.Office/ExcelPanelGridMeasurement.cs:441) and [`ExcelRowHeightNormaliser.cs`](src/GanttCreator.Office/ExcelRowHeightNormaliser.cs:282) — same names, same namespace, **zero caller edits**. Projects: Core only. Schema/public-API impact: none.

### Risks

None structural. The only failure mode is a non-verbatim move; mitigation is the pin in step 1 plus a normalised line comparison (prior-batch method).

### Re-measure target

[`GanttSheetLayout.cs`](src/GanttCreator.Core/GanttSheetLayout.cs:37): 645 LOC / 5 types → ~543 LOC / 1 type. New file ~102 LOC / 4 types.

### Non-goals

No change to resolution logic, refusal reasons, or the ADR-0035/ADR-0038 semantics the moved types document.

---

## M2 — [`FrameBandsBuilder.cs`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:74) (score 6.0)

### Target boundary (declarations)

- Step A: new [`src/GanttCreator.Core/Scene/PlotSpanGeometry.cs`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:829): moves [`PlotSpanGeometry`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:829) verbatim (lines 826–986). Same namespace `GanttCreator.Core.Scene`, same public static signatures ([`LiftTopIntoHeader()`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:851), [`ExtendBottomIntoAnchorRow()`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:900), [`HasAnchorRow()`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:936), [`ClosingLineBottomPt()`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:966)).
- Step B: new [`src/GanttCreator.Core/Scene/TextWidthMeasurer.cs`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:15): moves [`ITextWidthMeasurer`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:15), [`WidthOnlyMetrics`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:33), [`TextWidthMeasurer`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:54) verbatim (lines 5–71). Same namespace.
- Preserved: [`FrameBandsBuilder`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:74) entry points and bodies unchanged; it becomes the sole type in [`FrameBandsBuilder.cs`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:74).

### Staged steps

| Step | Change | Proof |
|---|---|---|
| 1 | Pin: [`FrameBandsBuilderTests`](tests/GanttCreator.Core.Tests/Scene/FrameBandsBuilderTests.cs:6) green | Pre-move count recorded |
| 2 | Step A move of [`PlotSpanGeometry`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:829) | Same suite |
| 3 | Step B move of the measurer trio; check architecture registries that name [`FrameBandsBuilder.cs`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:74) for a moved member and update same-commit if flagged (registry edit only, no assertion change) | Same suite + architecture suite |
| 4 | Guard/re-measure: [`scripts/verify-quick.ps1`](scripts/verify-quick.ps1:1) | Core + architecture suites |

### Blast radius

[`PlotSpanGeometry`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:829) referencers: [`FrameBandsBuilder.cs`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:239) itself, [`SceneBuilderPhases.cs`](src/GanttCreator.Core/Scene/SceneBuilderPhases.cs:540), and a doc reference in [`HostOwnedGeometry.cs`](src/GanttCreator.Core/Scene/HostOwnedGeometry.cs:80) — same namespace, **zero caller edits**. Projects: Core only. No new public type (all moved types are already public).

### Risks

- The long ADR-0037/ADR-0038 rationale comments must move with their methods verbatim — they are the contract record for the asymmetric top/bottom anchoring. Mitigation: whole-block move, no comment editing.
- [`BottomExtensionPt()`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:983) is private to [`PlotSpanGeometry`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:829); it moves inside the same class, so no visibility change.

### Re-measure target

[`FrameBandsBuilder.cs`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:74): 986 LOC / 5 types → ~758 LOC / 1 type. New files: [`PlotSpanGeometry.cs`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:829) ~161 LOC / 1 type; [`TextWidthMeasurer.cs`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:15) ~67 LOC / 3 types.

### Non-goals

No change to frame/band geometry, anchor-row arithmetic, or the one-text-metrics-service rule the measurer adapters document. No split of [`FrameBandsBuilder`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:74) itself in this batch.

---

## M3 — [`DelineatorBuilder.cs`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:134) (score 4.0)

### Target boundary (declarations)

- New [`src/GanttCreator.Core/Scene/DelineatorLayout.cs`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:755): moves [`DelineatorGroupRequest`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:690), [`DelineatorGroupResult`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:699), [`DelineatorGroupRefusal`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:706), [`DelineatorGroupCreationOutcome`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:742), [`DelineatorLayout`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:755) verbatim (lines 684–965). Same namespace `GanttCreator.Core.Scene`.
- Preserved: [`DelineatorBuilder.TryBuild()`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:870) (called by the layout pass) and [`DelineatorLayout.TryBuildGroup()`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:761) signatures unchanged. [`DelineatorBuilder.cs`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:134) keeps the single-delineator builder and its request/result/refusal family (5 types).

### Staged steps

| Step | Change | Proof |
|---|---|---|
| 1 | Pin: [`DelineatorBuilderTests`](tests/GanttCreator.Core.Tests/Scene/DelineatorBuilderTests.cs:12) green | Pre-move count recorded |
| 2 | Move lines 684–965 to [`DelineatorLayout.cs`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:755); delete from [`DelineatorBuilder.cs`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:134) | Same suite, same count |
| 3 | Guard/re-measure: [`scripts/verify-quick.ps1`](scripts/verify-quick.ps1:1) | Core + architecture suites |

### Blast radius

One production caller: [`SceneBuilderPhases.cs`](src/GanttCreator.Core/Scene/SceneBuilderPhases.cs:600) calls [`DelineatorLayout.TryBuildGroup()`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:761) — same namespace, **zero caller edits**. Projects: Core only. Schema/public-API impact: none.

### Risks

- Group-layout refusal ordering (null request → time scale → stack gap → bounds → label seam → line style → date) is behaviour. Mitigation: verbatim block move; [`DelineatorBuilderTests`](tests/GanttCreator.Core.Tests/Scene/DelineatorBuilderTests.cs:12) pin it.
- The duplicated comment block inside [`TryBuildGroup()`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:761) (lines 876–885 repeat the refused-member rationale) moves as-is; tidying it is out of scope for a move-only commit.

### Re-measure target

[`DelineatorBuilder.cs`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:134): 965 LOC / 10 types → ~683 LOC / 5 types. New [`DelineatorLayout.cs`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:755): ~282 LOC / 5 types.

### Non-goals

No change to single/group delineator geometry, stacking, owner rebinding, or refusal kinds. No merge of the two builders.

---

## M4 — [`ExcelSceneBuildRequestFactory.cs`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:40) (score 3.0)

### Target boundary (declarations)

Partial-class split of the same public type implementing [`ISceneBuildRequestFactory`](src/GanttCreator.Office/ISceneBuildRequestFactory.cs:113) — the pattern proven for [`ExcelConfigCatalogueWriter.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48) in the prior batch. No new public type except the relocated [`EditableExportRequest`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:1204), which is already public.

- [`ExcelSceneBuildRequestFactory.cs`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:40) keeps: constructor, [`MeasuredColumnsFor()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:113), [`Create()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:206), [`CreateExport()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:254), [`CreateCore()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:277), the `internal virtual` [`Today()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:824) seam, and the settings-key constants the helpers read.
- New [`src/GanttCreator.Office/EditableExportRequest.cs`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:1204): moves [`EditableExportRequest`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:1204) verbatim (lines 1190–1228). Same namespace `GanttCreator.Office`.
- New partial [`src/GanttCreator.Office/ExcelSceneBuildRequestFactory.RequestBuilding.cs`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:569): [`BuildRequest()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:569), [`ResolveDefaultTextColour()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:716), [`FrameTheme()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:748), [`ChromeColour()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:791).
- New partial [`src/GanttCreator.Office/ExcelSceneBuildRequestFactory.SettingsResolution.cs`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:831): [`TryResolveDateRange()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:831), [`MapRangeRefusal()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:913), [`DescribeRangeRefusal()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:922), [`FailingPlotRangeMode()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:971), [`TryResolvePreset()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:986), [`TryResolveCustomPreset()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:1036), [`TryReadCm()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:1065), [`TryParseScale()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:1081), [`TryParseDateFormat()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:1111), [`DescribeGeometryRefusal()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:1133), [`ReadString()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:1143), [`ReadDouble()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:1146), [`ReadBool()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:1158), [`ReadMargin()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:1169), [`ReadMarginCm()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:1180).
- Preserved: [`ISceneBuildRequestFactory`](src/GanttCreator.Office/ISceneBuildRequestFactory.cs:113) unchanged; [`Create()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:206)/[`CreateExport()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:254) signatures and refusal mapping unchanged.

### Staged steps

| Step | Change | Proof |
|---|---|---|
| 1 | Pin: [`ExcelSceneBuildRequestFactoryTests`](tests/GanttCreator.Office.ContractTests/ExcelSceneBuildRequestFactoryTests.cs:15) + [`ExcelSceneBuildRequestFactoryTests.Requests`](tests/GanttCreator.Office.ContractTests/ExcelSceneBuildRequestFactoryTests.Requests.cs:6) green | Pre-move count recorded |
| 2 | Move [`EditableExportRequest`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:1204) to [`EditableExportRequest.cs`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:1204) | Same suites |
| 3 | Move request-building block to [`ExcelSceneBuildRequestFactory.RequestBuilding.cs`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:569) (partial, same type) | Same suites |
| 4 | Move settings-resolution block to [`ExcelSceneBuildRequestFactory.SettingsResolution.cs`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:831); update architecture registries same-commit if the source scan flags the new partial files (read-only classification entries, prior-batch pattern); [`RefreshOrchestratorAuthorityTests`](tests/GanttCreator.Architecture.Tests/RefreshOrchestratorAuthorityTests.cs:36) restricts factory *callers* — partials are the same type, so no caller change is expected | Contract + architecture suites; live gate [`scripts/verify-office.ps1`](scripts/verify-office.ps1:1) owed/recorded (see Risks) |

### Blast radius

Factory referencers are unchanged (same type name, same namespace). Projects: Office + Office.ContractTests + Architecture.Tests (registry lines only if flagged). Schema/public-API impact: none.

### Risks

- The `internal virtual` [`Today()`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:824) seam is substituted by tests; it stays on the main partial and helpers call it through `this` — partial split preserves this by construction.
- Settings-key constants read by the moved helpers stay on the main partial; same-type partials share them with no visibility change.
- Live-Office proof: the factory itself is host-free logic over measured inputs and is pinned by contract tests, but per prior-batch precedent the live gate remains **owed** for Office candidates; code mode records `Not run` with the reason if it cannot run, and does not claim it.

### Re-measure target

[`ExcelSceneBuildRequestFactory.cs`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:40): 1,228 LOC / 2 types → main <600 LOC / 1 type across 3 partial files. New [`EditableExportRequest.cs`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:1204): ~39 LOC / 1 type.

### Non-goals

No change to request construction, refusal mapping, preset/date-range resolution, or the export entry point. No extraction to a new collaborator type in this batch.

---

## M5 — [`ExcelConfigCatalogueReader.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:43) (score 3.0)

### Target boundary (declarations)

Partial-class split of the same public type implementing [`IConfigCatalogueReader`](src/GanttCreator.Office/IConfigCatalogueReader.cs:176), mirroring the completed writer split. The reader is read-only: every `Validate*` helper is pure over already-read rows, so the split carries no mutation-order risk.

- [`ExcelConfigCatalogueReader.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:43) keeps: [`Read()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:60), [`ObserveSchema()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:178), [`FindConfigSheet()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:270), [`FindTable()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:292), [`ReadTable()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:322), [`RefuseWithEvidence()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:1092), the shared cell helpers ([`EveryRowHasAtLeast()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:1110) … [`ToText()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:1250)), and the five `internal virtual` seams ([`GetListObjects()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:1265), [`GetSheetAt()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:1274), [`GetTableAt()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:1283), [`GetColumnAt()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:1292), [`GetBodyValues()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:1307)).
- New partial [`src/GanttCreator.Office/ExcelConfigCatalogueReader.TypesStyles.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:372): [`ValidateTypes()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:372), [`ValidateStyles()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:410), [`ValidateUserStyleCapabilities()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:622), [`TryReadUserStyleMetrics()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:681), [`IsOptionalUppercaseColour()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:707), [`IsKnownColourCapability()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:710), [`ValidateMetrics()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:725).
- New partial [`src/GanttCreator.Office/ExcelConfigCatalogueReader.SettingsConfig.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:780): [`ValidateSettings()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:780), [`ValidateSettingValue()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:848), [`ValidateChartSettings()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:932), [`ValidateConfig()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:1009), [`ValidateStoredHash()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:1058).
- Preserved: [`IConfigCatalogueReader`](src/GanttCreator.Office/IConfigCatalogueReader.cs:176) unchanged; [`Read()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:60) table order (Types, Styles, Metrics, Settings, ChartSettings, Config) and refusal reasons unchanged; seams stay on the main partial.

### Staged steps

| Step | Change | Proof |
|---|---|---|
| 1 | Pin: [`ConfigCatalogueReaderTests`](tests/GanttCreator.Office.ContractTests/ConfigCatalogueReaderTests.cs:15) green; code mode checks for an uncovered validator arm and adds a named pin only for a genuinely uncovered refusal path (intent example: a user-style capability refusal) — no new validator is introduced by this move | Pre-move count recorded |
| 2 | Move types/styles/metrics validators to [`ExcelConfigCatalogueReader.TypesStyles.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:372) | Same suite, same count |
| 3 | Move settings/config validators to [`ExcelConfigCatalogueReader.SettingsConfig.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:780); add read-only classification entries for the new partials in [`ProtectionGuardFirstTests`](tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:510) same-commit if the every-file-classified gate requires them (the partials contain no mutation token — pure validation over rows) | Contract + architecture suites; live gate owed/recorded as in M4 |

### Blast radius

13 referencing files (validation count) — same type name, same namespace, **zero caller edits**. Projects: Office + Office.ContractTests + Architecture.Tests (registry lines only). Schema/public-API impact: none; catalogue contents read are byte-identical.

### Risks

- Validation order is the contract: [`Read()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:60) must keep calling validators in table order. Mitigation: partial split only; [`Read()`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:60) body untouched.
- The five `internal virtual` seams are substituted by contract-test fakes; they stay on the main partial.
- COM discipline unchanged: no new proxy handling, no chained calls, no ownership change — the moved helpers take already-read `List<object?[]>` rows.

### Re-measure target

[`ExcelConfigCatalogueReader.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:43): 1,309 LOC / 1 type → main <650 LOC / 1 type across 3 partial files. New partials ~360 LOC and ~310 LOC.

### Non-goals

No change to any validation rule, refusal reason, table order, or hash check. [`ExcelConfigCatalogueWriter.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48) is not touched. No new collaborator type.

---

## Batch sequence and commit grouping

1. **M1** [`GanttSheetLayout.cs`](src/GanttCreator.Core/GanttSheetLayout.cs:37) — one `refactor:` commit, Core only.
2. **M2** [`FrameBandsBuilder.cs`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:74) — Step A and Step B as separate commits only if each is independently green (they are); otherwise one commit.
3. **M3** [`DelineatorBuilder.cs`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:134) — one `refactor:` commit, Core only.
4. **M4** [`ExcelSceneBuildRequestFactory.cs`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:40) — steps 2–4 as separate commits where independently green; registry edits same-commit as the move that necessitates them.
5. **M5** [`ExcelConfigCatalogueReader.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:43) — steps 2–3 likewise.

Each commit: targeted tests before/after with matching counts → [`scripts/verify-quick.ps1`](scripts/verify-quick.ps1:1) → [`docs/STATUS.md`](docs/STATUS.md:1) update → checklist self-certification per [`docs/08-TEST-CHECKLIST.md`](docs/08-TEST-CHECKLIST.md:1). No candidate depends on another; M4/M5 may swap if the live gate is available earlier. Re-measure after the batch with the validation method (splitlines LOC + type regex over `src/**/*.cs`) and record before/after per candidate.

## Deferred summary (28 rows)

Headline reasons, by group: cohesive single-responsibility adapters/families where splitting scatters a deliberate design ([`ExcelPanelGridMeasurement.cs`](src/GanttCreator.Office/ExcelPanelGridMeasurement.cs:55), [`ExcelGanttTableReader.cs`](src/GanttCreator.Office/ExcelGanttTableReader.cs:48), [`ExcelParentChildMutator.cs`](src/GanttCreator.Office/ExcelParentChildMutator.cs:56), [`LabelPlanner.cs`](src/GanttCreator.Core/Scene/LabelPlanner.cs:218)); framework-required types that must not move ([`GanttRibbon.cs`](src/GanttCreator.AddIn/GanttRibbon.cs:21), [`GanttRibbon.Callbacks.cs`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:7), [`ThemeSettingsForm.cs`](src/GanttCreator.AddIn/ThemeSettingsForm.cs:59) group); validated sub-threshold scores confirmed unchanged ([`ExcelShapeWriter`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) group 1.3, [`ExportPngCommand.cs`](src/GanttCreator.AddIn/ExportPngCommand.cs:360) 1.0); and small files whose split benefit is below one standalone commit ([`ChartScopedPorts.cs`](src/GanttCreator.Office/ChartScopedPorts.cs:23), [`IOutlineGroupPort.cs`](src/GanttCreator.Office/IOutlineGroupPort.cs:72), [`GanttTableHeaderAlignment.cs`](src/GanttCreator.Core/GanttTableHeaderAlignment.cs:48)) — these three are the cheapest future touching-change splits if their files grow.

## Outcome / Changed / Proof / Office / Risk / Deferred / Next

- **Outcome:** All 33 MONITOR rows re-measured on current code (LOC identical to survey; types identical except two known ±1s); 5 DESIGN-READY candidates designed (M1–M5 above); 28 rows deferred with reasons; [`ExcelShapeWriter`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) deferral at 1.3 confirmed on identical re-measurement; one HEALTHY-now-suspect flag ([`SceneBuilderPhases.cs`](src/GanttCreator.Core/Scene/SceneBuilderPhases.cs:1), 1,341 LOC).
- **Changed:** only [`plans/file-health-monitor-batch-design.md`](plans/file-health-monitor-batch-design.md:1) created. No code, tests, or docs edited.
- **Proof:** LOC from `read_file` headers and types from per-file regex searches observed this session; churn/referencer numbers from the validation pass in [`plans/file-health-refactor-survey.md`](plans/file-health-refactor-survey.md:348), labelled stale. Fresh churn, co-change, and test runs: **Not run** (no shell in this mode).
- **Office:** Not run — live gate [`scripts/verify-office.ps1`](scripts/verify-office.ps1:1) remains owed for M4/M5 per prior-batch precedent; contract suites pin both moves.
- **Risk:** Ranking rests on stale churn for files outside the validation top-15; M1–M3 do not depend on churn (structural second-class-in-file evidence read directly), M4/M5 churn is from validation and labelled as such.
- **Deferred:** 28 MONITOR rows per the table; [`SceneBuilderPhases.cs`](src/GanttCreator.Core/Scene/SceneBuilderPhases.cs:1) flag for the next survey.
- **Next:** Code mode implements M1 → M5 in the sequence above, one candidate per commit, starting with M1.

## Post-implementation verification

VERDICT: Ship. All five candidates verified. No blocking defect found.
SCOPE: Commits `06d9dc1c` (M1), `b81f691e` (M2), `61e3f695` (M3), `fa159f97` (M4), `cca577a0` (M5), `599a0f5d` (docs), against the parent `6a8b8b66`. Excluded: full [`scripts/verify.ps1`](scripts/verify.ps1:1) re-run and the live Office gate. Both are stated below.
COUNTS: 0 blockers, 0 high, 0 medium, 0 low. Two claim-wording observations, neither a defect.

TOP RISK: None open. The only residual risk is the unrun live gate for M4 and M5. It is recorded as owed in [`docs/STATUS.md`](docs/STATUS.md:1).

### How verbatim was proven

For each refactor commit I compared every deleted line with every added line, trimmed, as a multiset. A changed logic token would appear as one deleted-only line and one added-only line. Results:

- M1 [`06d9dc1c`](src/GanttCreator.Core/GanttSheetLayout.cs:37): no deleted-only lines. One added-only line: the namespace declaration in the new file.
- M2 [`b81f691e`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:74): no deleted-only lines. Two added-only lines: one namespace declaration per new file.
- M3 [`61e3f695`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:134): no deleted-only lines. One added-only line: the namespace declaration in the new file.
- M4 [`fa159f97`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:40): one deleted-only line, the class declaration without `partial`. Added-only lines are the `partial` declarations, namespace and `using` lines for the new files, wrapper braces, registry entries, and header comments. No logic line differs.
- M5 [`cca577a0`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:43): same shape as M4. One deleted-only class declaration line. All other added-only lines are seam lines.

Order check: for M1 and M3 the deleted sequence and the added sequence match in order, line for line. For M2 the two moved blocks sit in two files, so the concatenated order differs by block only. I read both blocks in the diff. Each block is contiguous and identical. For M4 and M5, method order inside a partial type has no semantic effect in C#. The multiset proof plus the passing suites below carry those two. I did not sequence-align the M4 and M5 partials. That is a stated limit, not a hidden one.

### Per-candidate verdicts

| Candidate | Verdict | Evidence |
|---|---|---|
| M1 [`GanttSheetLayout.cs`](src/GanttCreator.Core/GanttSheetLayout.cs:37) | VERIFIED | Verbatim per multiset and order checks. Commit touches only the source file and [`GanttSheetLayoutResolutions.cs`](src/GanttCreator.Core/GanttSheetLayoutResolutions.cs:1). Zero caller edits. |
| M2 [`FrameBandsBuilder.cs`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:74) | VERIFIED | Verbatim per multiset check. Commit touches only the source file, [`PlotSpanGeometry.cs`](src/GanttCreator.Core/Scene/PlotSpanGeometry.cs:1), and [`TextWidthMeasurer.cs`](src/GanttCreator.Core/Scene/TextWidthMeasurer.cs:1). Zero caller edits. |
| M3 [`DelineatorBuilder.cs`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:134) | VERIFIED | Verbatim per multiset and order checks. Commit touches only the source file and [`DelineatorLayout.cs`](src/GanttCreator.Core/Scene/DelineatorLayout.cs:1). Zero caller edits. |
| M4 [`ExcelSceneBuildRequestFactory.cs`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:40) | VERIFIED | Verbatim per multiset check. [`EditableExportRequest`](src/GanttCreator.Office/EditableExportRequest.cs:1) keeps its namespace and type. The factory stays one public type across three partial files. |
| M5 [`ExcelConfigCatalogueReader.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:43) | VERIFIED | Verbatim per multiset check. The reader stays one public type across three partial files. The capability refusal pin already exists at [`Read_refuses_when_a_user_style_capability_is_invalid()`](tests/GanttCreator.Office.ContractTests/ConfigCatalogueReaderTests.cs:1212). No new pin was needed. |

### LOC and type re-measurement

Counting basis: splitlines (the `Get-Content` line count), plus one for the trailing newline. That equals the `read_file` total used in this design and in [`docs/STATUS.md`](docs/STATUS.md:1). Every claimed number matches on that basis.

| File | Before | After (claimed = re-measured) | Target | Met |
|---|---|---|---|---|
| [`GanttSheetLayout.cs`](src/GanttCreator.Core/GanttSheetLayout.cs:37) | 645/5 | 544/1 | ~543/1 | Yes |
| [`GanttSheetLayoutResolutions.cs`](src/GanttCreator.Core/GanttSheetLayoutResolutions.cs:1) | — | 103/4 | ~102/4 | Yes |
| [`FrameBandsBuilder.cs`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:74) | 986/5 | 757/1 | ~758/1 | Yes |
| [`PlotSpanGeometry.cs`](src/GanttCreator.Core/Scene/PlotSpanGeometry.cs:1) | — | 163/1 | ~161/1 | Yes |
| [`TextWidthMeasurer.cs`](src/GanttCreator.Core/Scene/TextWidthMeasurer.cs:1) | — | 70/3 | ~67/3 | Yes |
| [`DelineatorBuilder.cs`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:134) | 965/10 | 683/5 | ~683/5 | Yes |
| [`DelineatorLayout.cs`](src/GanttCreator.Core/Scene/DelineatorLayout.cs:1) | — | 284/5 | ~282/5 | Yes |
| [`ExcelSceneBuildRequestFactory.cs`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:40) | 1,228/2 | 583/1 | <600/1 | Yes |
| [`ExcelSceneBuildRequestFactory.RequestBuilding.cs`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.RequestBuilding.cs:1) | — | 250/1 | — | — |
| [`ExcelSceneBuildRequestFactory.SettingsResolution.cs`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.SettingsResolution.cs:1) | — | 366/1 | — | — |
| [`EditableExportRequest.cs`](src/GanttCreator.Office/EditableExportRequest.cs:1) | — | 50/1 | ~39/1 estimate | Estimate only. The body is ~39 lines. Headers and `using` lines make up the rest. |
| [`ExcelConfigCatalogueReader.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:43) | 1,309/1 | 597/1 | <650/1 | Yes |
| [`ExcelConfigCatalogueReader.TypesStyles.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.TypesStyles.cs:1) | — | 413/1 | ~360 estimate | Estimate only. Headers and `using` lines explain the gap. |
| [`ExcelConfigCatalogueReader.SettingsConfig.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.SettingsConfig.cs:1) | — | 314/1 | ~310 estimate | Yes |

Type counts were confirmed by declaration search, not by raw regex alone. Raw regex also matches words inside comments. [`DelineatorLayout.cs`](src/GanttCreator.Core/Scene/DelineatorLayout.cs:9) holds five real declarations. [`ExcelConfigCatalogueReader.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:43) holds one.

### Registry edits (M4 and M5)

Both registry edits are additions only. No line was deleted. No assertion changed. No threshold moved.

- [`ProtectionGuardFirstTests`](tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:477) in M4: three classification entries for the two new partials and [`EditableExportRequest.cs`](src/GanttCreator.Office/EditableExportRequest.cs:1), placed beside the existing factory entry.
- [`RefreshOrchestratorAuthorityTests`](tests/GanttCreator.Architecture.Tests/RefreshOrchestratorAuthorityTests.cs:70) in M4: the same three paths, placed beside the existing factory entry.
- [`ProtectionGuardFirstTests`](tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:243) in M5: two classification entries for the reader partials, placed beside the existing reader entry.

Batch-wide deletion audit (`git diff --numstat 6a8b8b66..599a0f5d`): deletions occur only in the five source files, and only as moved-out lines. Test files show insertions only: 11 lines in [`ProtectionGuardFirstTests`](tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:243) across M4 and M5, and 7 lines in [`RefreshOrchestratorAuthorityTests`](tests/GanttCreator.Architecture.Tests/RefreshOrchestratorAuthorityTests.cs:70). No test was deleted, skipped, or weakened. No new suppression was added. The added-line scan found no `Thread.Sleep`, no `Task.Run`, and no `pragma warning` in `src/`.

### Scope discipline

The batch touches 18 files in total. Every file is one of: a design target source file, a new extraction file, a registry test file, [`docs/STATUS.md`](docs/STATUS.md:1), or this design file. The 28 deferred MONITOR rows are untouched. The [`ExcelShapeWriter`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) group is untouched. [`SceneBuilderPhases.cs`](src/GanttCreator.Core/Scene/SceneBuilderPhases.cs:1) is untouched. The docs commit `599a0f5d` contains only [`docs/STATUS.md`](docs/STATUS.md:1) (one added line) and this design file.

Boundaries hold. The M1 to M3 extractions sit in `GanttCreator.Core` and `GanttCreator.Core.Scene`. They add no Office reference. The multiset proof shows their only added lines are namespace declarations. M4 and M5 files sit in `GanttCreator.Office` under the existing namespace.

### Tests re-run by this verifier

Targeted runs only. Full [`scripts/verify.ps1`](scripts/verify.ps1:1) was not re-run, because no targeted result contradicted a claim. The implementer gate claims (`verify-quick.ps1` per candidate, `verify.ps1` PASS on a clean tree) were not independently re-run. They are recorded here as claims, not as observed output.

| Run | Observed | Claimed |
|---|---|---|
| Core: [`GanttSheetLayoutTests`](tests/GanttCreator.Core.Tests/GanttSheetLayoutTests.cs:7), [`FrameBandsBuilderTests`](tests/GanttCreator.Core.Tests/Scene/FrameBandsBuilderTests.cs:6), [`DelineatorBuilderTests`](tests/GanttCreator.Core.Tests/Scene/DelineatorBuilderTests.cs:12) | 158 passed, 0 failed | 58 + 47 + 53 = 158 |
| Office contract: [`ExcelSceneBuildRequestFactoryTests`](tests/GanttCreator.Office.ContractTests/ExcelSceneBuildRequestFactoryTests.cs:15), [`ConfigCatalogueReaderTests`](tests/GanttCreator.Office.ContractTests/ConfigCatalogueReaderTests.cs:15) | 169 passed, 0 failed | 77 + 92 = 169 |
| Architecture (full project) | 185 passed, 0 failed | 185 |

### Live-gate debt

Honest. [`docs/STATUS.md`](docs/STATUS.md:1) states: **Not run:** `verify-office.ps1` — the live gate remains owed for M4 and M5 to the next scheduled sharded run; no live result is claimed. No commit in the batch claims a live result. The debt stands until a human host runs [`scripts/verify-office.ps1`](scripts/verify-office.ps1:1).

### Tree state and the `.move-tmp` question

`git status --short` is empty. The tree is clean. The `.move-tmp` directory does not exist on disk. `git ls-files` shows no tracked file under it. `git check-ignore` shows no ignore rule for it in [`.gitignore`](.gitignore:1). The editor tab for `.move-tmp/prepend.py` is stale. The temporary script was removed before commit. Had it remained, it would have shown as an untracked file and dirtied the tree. It did not.

### Observations (not defects)

1. The handoff claim listed per-file `using` trims as a seam edit. No `using` line was deleted in any commit. The main files kept their `using` lines. The new files received copies. Behaviour is unchanged. The claim wording was imprecise.
2. M4 and M5 added short header comments in the new partial files and in the registry entries. These go slightly beyond the claimed seam list of `partial` keyword, `using` lines, and registry lines. They carry no logic. They state why the files are read-only classifications. No action needed.

QUESTIONS
- None. The contract was clear on every point checked.

NEXT: Human host runs the live gate for M4 and M5 when the next sharded run is scheduled. No code change is owed before that run.
