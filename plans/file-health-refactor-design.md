# File-health refactor — target boundaries and staged implementation design

Design only. No production code, tests, or ADR text are changed by this document. Source of truth for ranking and evidence: [`plans/file-health-refactor-survey.md`](plans/file-health-refactor-survey.md:348) (survey plus `## Validation (second pass)`). Procedure: [`improve-codebase-architecture`](https://example.invalid/skill) staged pattern (pin behaviour → facade → move callers → move implementation/delete old → guard/re-measure), routed via [`gantt-creator-contract`](.roo/skills/gantt-creator-contract/SKILL.md:1), [`00-ponytail`](docs/00-PONYTAIL.md:1) smallest-diff ladder, and [`02-architecture`](docs/02-architecture.md:1). [`AGENTS.md`](AGENTS.md:1) wins on any conflict.

## Binding constraints for every candidate

- No behaviour change bundled with a structural move. One candidate per commit preferred (see commit grouping).
- Core stays Office-free: no candidate moves a type across the Core/Office/AddIn project boundary. Any step that would is disqualified, not redesigned silently.
- Scene-first: renderers still consume the scene; no candidate recalculates dates, labels, colours, widths, or z-order in a renderer.
- Public/port signatures are unchanged unless a candidate section explicitly flags a decision. None below requires one.
- COM discipline unchanged: STA/main thread only, no `Task.Run` around COM, every proxy held in a local, released through the existing ownership helper, `internal virtual` seams preserved on the adapter that owns them.
- Every new `if (bad) { error }` validator ships a positive test in the same commit ([`AGENTS.md`](AGENTS.md:1)). These refactors add no new validators; pinning tests named below are behaviour pins, not new validation.
- LOC below uses the validation pass splitlines counts ([`plans/file-health-refactor-survey.md`](plans/file-health-refactor-survey.md:398)). "After" figures are re-measure targets, not claims.

## Reconciliation of validated ranks 3 + 10 (one candidate)

Validated rank 3 is [`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:41) (1,699 LOC, 113 commits, hotspot rank 1, 33 referencing files). Validated rank 10 is [`RibbonStateService.State.cs`](src/GanttCreator.AddIn/RibbonStateService.State.cs:9) (2,521 LOC, 6 commits). They are two parts of one `partial` type, so they are designed here as **one candidate at merged position 3**, sequenced main-file-first per validation, with the rank-10 slice ([`AddEntityFamily`](src/GanttCreator.AddIn/RibbonStateService.State.cs:1490) move) as its first, cheapest step. No double work: the State-file remainder (plot measurement, settings persistence) is inside the same candidate, staged after the main-file slices, and the quiet remainder of the State file waits until its churn rises.

Excluded by validation and not designed: [`ExcelShapeWriter.cs`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) partial group (MONITOR, score 1.3). The HEALTHY/do-not-touch list stands, including [`GanttCatalogues.cs`](src/GanttCreator.Core/GanttCatalogues.cs:22).

## Summary table

| # (validated rank) | Candidate source file(s) | Target files (new) | Types/file before → after (source file) | Steps | Risk |
|---|---|---|---|---|---|
| 1 | [`SceneBuilder.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346) | [`SceneBuildRequest.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:93), [`SceneBuilderRefusal.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:11), [`SceneBuilderPhases.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346) | 7 → 1 (+ nested context); 1,963 → <1,200 LOC | 4 | Medium |
| 2 | [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46) | [`GanttRefreshTimings.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1288), [`GanttRefreshPreMutationWrites.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:695) | 3 → 1; 1,950 → <1,600 LOC | 3 | Medium |
| 3 (merged 3+10) | [`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:41), [`RibbonStateService.State.cs`](src/GanttCreator.AddIn/RibbonStateService.State.cs:9) | [`RibbonPlotMeasurement.cs`](src/GanttCreator.AddIn/RibbonStateService.State.cs:44), [`RibbonSettingsPersistence.cs`](src/GanttCreator.AddIn/RibbonStateService.State.cs:248); [`AddEntityFamily`](src/GanttCreator.AddIn/RibbonStateService.State.cs:1490) into [`EntityAddMenuModel.cs`](src/GanttCreator.AddIn/EntityAddMenuModel.cs:15) | main 2 → 2, State 4 → 2 (group 4,220 → <3,400 LOC) | 5 | Medium-high |
| 4 | [`ExcelWorkbookInitialiser.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:70) | [`ExcelWorkbookInitialiser.TargetSelection.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:107), [`ExcelWorkbookInitialiser.TableCreation.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:107), [`ExcelWorkbookInitialiser.Rollback.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:107) (partial parts, same type) | 1 → 1 (partial, 3 files); 1,871 → <900 LOC in main file | 4 | High |
| 5 | [`ExcelGanttRowInserter.cs`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:14) | [`ExcelGanttRowInserter.ParentDecision.cs`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:1347), [`ExcelGanttRowInserter.BatchAppend.cs`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:419) (partial parts, same type) | 2 → 1 (+ nested); 1,893 → <1,100 LOC in main file | 4 | High |
| 6 | [`ExcelConfigCatalogueWriter.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48) | [`ExcelConfigCatalogueWriter.Snapshots.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:68), [`ExcelConfigCatalogueWriter.Tables.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:869) (partial parts, same type) | 3 → 1 (+ nested); 2,036 → <1,100 LOC in main file | 4 | High |
| 7 | [`GanttRowValidator.cs`](src/GanttCreator.Core/GanttRowValidator.cs:32) | [`GanttRowFieldValidator.cs`](src/GanttCreator.Core/GanttRowValidator.cs:210), [`GanttRowCrossRowValidator.cs`](src/GanttCreator.Core/GanttRowValidator.cs:109) | 2 → 1 (+ nested); 1,344 → <700 LOC | 3 | Medium |
| 8 | [`ActivityPasteParser.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:9) | [`PasteDelimiterSelection.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:222), [`PasteHeaderDetection.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:309), [`PasteRoleResolution.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:488) | ≥3 → 1; 1,100 → <600 LOC | 3 | Low |
| 9 | [`ExcelWorkbookRecovery.cs`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:24) | [`ExcelWorkbookRecovery.Inspect.cs`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:84), [`ExcelWorkbookRecovery.Apply.cs`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:371) (partial parts, same type) | 1 → 1 (partial, 2 files); 1,864 → <900 LOC in main file | 3 | High |

Office COM adapters (ranks 4, 5, 6, 9) use partial-class splits of the same type as the first structural step, not new collaborator types. Reason: their `internal virtual` seams, rollback locals, and architecture-test file registries are keyed to the adapter type and file; a partial split preserves all three while still bringing each file under target. Extracting new collaborator types behind the port is a later, separately-approved step only if a touching change needs it.

---

## Candidate 1 — [`SceneBuilder.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346) (validated rank 1, score 4.5)

### Target boundary (declarations)

- New [`src/GanttCreator.Core/Scene/SceneBuildRequest.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:93): moves [`SceneBuildRequest`](src/GanttCreator.Core/Scene/SceneBuilder.cs:93), [`SceneBuildResult`](src/GanttCreator.Core/Scene/SceneBuilder.cs:314), [`SceneBuildOutcome`](src/GanttCreator.Core/Scene/SceneBuilder.cs:319). Same namespace `GanttCreator.Core.Scene`, same public signatures, no caller edits.
- New [`src/GanttCreator.Core/Scene/SceneBuilderRefusal.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:11): moves [`SceneBuilderRefusal`](src/GanttCreator.Core/Scene/SceneBuilder.cs:11) and [`SceneWarningCodes`](src/GanttCreator.Core/Scene/SceneBuilder.cs:4).
- New [`src/GanttCreator.Core/Scene/SceneBuilderPhases.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346): `internal static class SceneBuilderPhases` holding the extracted phase bodies from [`SceneBuilder.TryBuild()`](src/GanttCreator.Core/Scene/SceneBuilder.cs:358) — validate-request (already [`ValidateRequest`](src/GanttCreator.Core/Scene/SceneBuilder.cs:658)), style/lane resolution, span/overlay/frame composition (already factored as [`BuildSpans`](src/GanttCreator.Core/Scene/SceneBuilder.cs:631), [`BuildOverlaysAndMilestones`](src/GanttCreator.Core/Scene/SceneBuilder.cs:632), [`BuildFramePanelAndScene`](src/GanttCreator.Core/Scene/SceneBuilder.cs:633)). Phase methods take and return one `internal sealed class SceneBuildContext` (private nested today as [`ResolvedEventStyle`](src/GanttCreator.Core/Scene/SceneBuilder.cs:692) plus the locals threaded through [`TryBuild()`](src/GanttCreator.Core/Scene/SceneBuilder.cs:358): visible/lane/plot-global lists, style maps, lane inputs, row anchors, placements, primitives, warnings). The context type is internal to Core; it is not a new public API.
- Preserved entry point: [`SceneBuilder.TryBuild()`](src/GanttCreator.Core/Scene/SceneBuilder.cs:358) signature and refusal ordering unchanged. [`SceneBuilder`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346) remains the sole public type in [`SceneBuilder.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346).
- Stays: all other Core scene builders ([`PanelBuilder`](src/GanttCreator.Core/Scene/PanelBuilder.cs:142), [`LaneLayoutBuilder`](src/GanttCreator.Core/Scene/LaneLayoutBuilder.cs:57), etc.) untouched.

### Staged steps

| Step | Change | Proof |
|---|---|---|
| 1 | Pin: no new test needed if existing suite is green; confirm targeted baseline (validation recorded 94/94 for SceneBuilder + paste filters in [`GanttCreator.Core.Tests.csproj`](tests/GanttCreator.Core.Tests/GanttCreator.Core.Tests.csproj)) | [`SceneBuilderTests`](tests/GanttCreator.Core.Tests/Scene/SceneBuilderTests.cs:11), [`SceneBuilderTests.Labels`](tests/GanttCreator.Core.Tests/Scene/SceneBuilderTests.Labels.cs:4), [`SceneBuilderTests.MutationGaps`](tests/GanttCreator.Core.Tests/Scene/SceneBuilderTests.MutationGaps.cs:10) |
| 2 | Move request/result/outcome records to [`SceneBuildRequest.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:93); move refusal/codes to [`SceneBuilderRefusal.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:11). Pure moves, same namespace | Same tests; golden scene tests |
| 3 | Extract phases behind [`SceneBuilder.TryBuild()`](src/GanttCreator.Core/Scene/SceneBuilder.cs:358) into [`SceneBuilderPhases.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346) via the internal context; [`TryBuild()`](src/GanttCreator.Core/Scene/SceneBuilder.cs:358) becomes validate → resolve → compose orchestration only | Same tests plus golden images; no new pin unless a phase boundary lacks coverage — code mode adds a named pin in [`SceneBuilderTests`](tests/GanttCreator.Core.Tests/Scene/SceneBuilderTests.cs:11) only for an uncovered refusal-order case |
| 4 | Guard/re-measure: update [`PlotGeometryAuthorityTests.cs`](tests/GanttCreator.Architecture.Tests/PlotGeometryAuthorityTests.cs:35) path list if it names [`SceneBuilder.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346) for a moved member; re-measure LOC/types | Architecture tests |

### Blast radius

11 referencing `src` files (validation count). Projects touched: Core only. Schema/public-API impact: none (same names, same namespace, same signatures).

### Risks and mitigations

- Refusal ordering is behaviour: [`ValidateRequest`](src/GanttCreator.Core/Scene/SceneBuilder.cs:658) panel-first order and the empty-chart warning path must not reorder. Mitigation: move-only steps 2–3, golden tests pin output.
- Context threading could tempt a signature change on [`TryBuild()`](src/GanttCreator.Core/Scene/SceneBuilder.cs:358). Mitigation: context is internal; if a phase cannot be extracted without changing a public signature or refusal order, stop that sub-step (see DEFER note).

### Re-measure target

[`SceneBuilder.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346): 7 types / 1,963 LOC → 1 type (+1 internal context type in its own file) / <1,200 LOC.

### Non-goals

No change to scene geometry, style resolution rules, lane anchoring, or any other Core builder. No new public type.

---

## Candidate 2 — [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46) (validated rank 2, score 4.5)

### Target boundary (declarations)

- New [`src/GanttCreator.Office/GanttRefreshTimings.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1288): moves [`RefreshTimings`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1288) and [`PhaseTimings`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1318). Both are currently `private` nested; they become `internal` (same assembly) — visibility widening inside Office only, no public API change. If code mode finds a test fake referencing them by nested name, that fake is updated in the same commit.
- New [`src/GanttCreator.Office/GanttRefreshPreMutationWrites.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:695): `internal sealed class GanttRefreshPreMutationWrites` constructed from the existing ports ([`IDurationWritePort`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:66), [`IStyleKeyWritePort`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:138), [`IOutlineGroupPort`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:68)) plus the trace sink, exposing one method that performs Step 6 outline, Step 7 duration write, and Step 7b StyleKey write in the current order, returning the current typed outcomes and the mirrored events ([`ApplyStyleKeyToEvents`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1553) moves with it). Refusal mapping ([`Refuse`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1822), [`RefuseAfterWrites`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1878)) stays in the orchestrator.
- Preserved: [`IGanttRefreshOrchestrator`](src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:292) unchanged; [`GanttRefreshOrchestrator.Refresh()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:271) and the fixed pipeline step order in [`RunRefresh()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:336) unchanged; [`GanttRefreshDependencies`](src/GanttCreator.Office/GanttRefreshDependencies.cs:13) unchanged.
- Stays in [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46): application-state scope handling in [`Refresh()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:271), read/validate/report steps, measurement, scene build, reconcile, trace summary.

### Staged steps

| Step | Change | Proof |
|---|---|---|
| 1 | Pin: existing pipeline tests must pass before any move | [`GanttRefreshOrchestratorTests`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:24), [`GanttRefreshOrchestratorTests.Pipeline`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.Pipeline.cs:5) |
| 2 | Extract timings types to [`GanttRefreshTimings.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1288) | Same tests |
| 3 | Extract pre-mutation writes phase (outline → duration → StyleKey) behind the unchanged [`RunRefresh()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:336) order; orchestrator keeps refusal mapping | Same tests; add a pin only if a Step 7/7b refusal-after-writes case is uncovered — intent: `StyleKeyWriteRefused` reports duration cells already written |

### Blast radius

5 referencing files (validation count); 1 production construction site ([`RefreshSheetCommand.cs`](src/GanttCreator.AddIn/RefreshSheetCommand.cs:584)). Projects: Office only (plus its contract tests). Schema/public-API impact: none.

### Risks and mitigations

- Step order is a product rule. Mitigation: the helper is called at exactly the current Step 6–7b position; no reordering, no merging with Step 8 row heights.
- [`RefreshOrchestratorAuthorityTests.cs`](tests/GanttCreator.Architecture.Tests/RefreshOrchestratorAuthorityTests.cs:36) names [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46) as the single file permitted to drive a whole refresh and to call the scene-request factory. Mitigation: the new helper must not call the factory or drive a refresh; update the authority test's allowed-caller list in the same commit if its source scan flags the new file, and keep the factory call in the orchestrator.

### Re-measure target

[`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46): 3 types / 1,950 LOC → 1 type / <1,600 LOC.

### Non-goals

No change to pipeline order, refusal kinds, timings content, or any port. No new public type.

---

## Candidate 3 (merged ranks 3 + 10) — [`RibbonStateService`](src/GanttCreator.AddIn/RibbonStateService.cs:41) partial group

### Target boundary (declarations)

Facade preserved: [`RibbonStateService.Instance`](src/GanttCreator.AddIn/RibbonStateService.cs:567) and every internal member signature used by the ~33 referencing files stay on [`RibbonStateService`](src/GanttCreator.AddIn/RibbonStateService.cs:41). Extracted collaborators are `internal` AddIn types; callers do not change.

- Step A (rank-10 slice, first): move [`AddEntityFamily`](src/GanttCreator.AddIn/RibbonStateService.State.cs:1490) from [`RibbonStateService.State.cs`](src/GanttCreator.AddIn/RibbonStateService.State.cs:9) into [`EntityAddMenuModel.cs`](src/GanttCreator.AddIn/EntityAddMenuModel.cs:15) as a top-level `internal enum EntityAddMenuModel.AddEntityFamily` — or, if code mode finds the nested name is referenced as [`RibbonStateService.AddEntityFamily`](src/GanttCreator.AddIn/RibbonStateService.State.cs:1490) across files, keep a nested alias-free move: the enum moves and all references update in the same commit (internal type, no public API). [`EntityAddMenuModel`](src/GanttCreator.AddIn/EntityAddMenuModel.cs:15) already owns [`FamilyOf()`](src/GanttCreator.AddIn/EntityAddMenuModel.cs:72), [`DefaultTypeFor()`](src/GanttCreator.AddIn/EntityAddMenuModel.cs:100), [`PrimaryTypeFor()`](src/GanttCreator.AddIn/EntityAddMenuModel.cs:47), [`PrimaryControlIdFor()`](src/GanttCreator.AddIn/EntityAddMenuModel.cs:111), [`FamilyOfPrimary()`](src/GanttCreator.AddIn/EntityAddMenuModel.cs:122); the delegating shims on [`RibbonStateService`](src/GanttCreator.AddIn/RibbonStateService.cs:41) ([`FamilyOf()`](src/GanttCreator.AddIn/RibbonStateService.State.cs:1508) etc.) are deleted once callers use [`EntityAddMenuModel`](src/GanttCreator.AddIn/EntityAddMenuModel.cs:15) directly.
- Step B (main-file slice): extract the plot-date/time-scale/duration/margin/size setter cluster from [`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:41) ([`SetPlotStartDate()`](src/GanttCreator.AddIn/RibbonStateService.cs:934), [`SetPlotFinishDate()`](src/GanttCreator.AddIn/RibbonStateService.cs:1130), [`SetTimeScale()`](src/GanttCreator.AddIn/RibbonStateService.cs:1201), [`SetDurationMode()`](src/GanttCreator.AddIn/RibbonStateService.cs:1245), [`SetMargin()`](src/GanttCreator.AddIn/RibbonStateService.cs:1433), [`SetPreset()`](src/GanttCreator.AddIn/RibbonStateService.cs:1495) and neighbours) into a new `internal sealed class RibbonPlotSettings` in [`src/GanttCreator.AddIn/RibbonPlotSettings.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:934), constructed with the current [`RibbonState`](src/GanttCreator.AddIn/RibbonStateService.cs:16) snapshot accessors it needs. [`RibbonStateService`](src/GanttCreator.AddIn/RibbonStateService.cs:41) keeps same-signature delegating methods. This is the churn-bearing file (113 commits), so it goes before the State-file slices.
- Step C (State-file slice): extract plot measurement — [`PlotMeasurement`](src/GanttCreator.AddIn/RibbonStateService.State.cs:44), [`MeasurePlot()`](src/GanttCreator.AddIn/RibbonStateService.State.cs:72), [`WithMeasurement()`](src/GanttCreator.AddIn/RibbonStateService.State.cs:167), [`RecordMeasureRefusal()`](src/GanttCreator.AddIn/RibbonStateService.State.cs:149) — to new [`src/GanttCreator.AddIn/RibbonPlotMeasurement.cs`](src/GanttCreator.AddIn/RibbonStateService.State.cs:44) as `internal sealed class RibbonPlotMeasurement` taking the measurement port, the chart-target probe, and the technical-record sink as constructor dependencies. [`PlotDateRow`](src/GanttCreator.AddIn/RibbonStateService.State.cs:191) and [`InvalidatePlotDateRow()`](src/GanttCreator.AddIn/RibbonStateService.State.cs:211) stay (they are ribbon invalidation, not measurement).
- Step D (State-file slice, last and conditional): extract settings persistence — [`TryPersistPlotRange()`](src/GanttCreator.AddIn/RibbonStateService.State.cs:248), [`TryPersistPlotLayout()`](src/GanttCreator.AddIn/RibbonStateService.State.cs:291), [`TryWriteSettings()`](src/GanttCreator.AddIn/RibbonStateService.State.cs:318), [`WriteSettingsForActiveChart()`](src/GanttCreator.AddIn/RibbonStateService.State.cs:369) — to new [`src/GanttCreator.AddIn/RibbonSettingsPersistence.cs`](src/GanttCreator.AddIn/RibbonStateService.State.cs:248) as `internal sealed class RibbonSettingsPersistence` taking the catalogue writer accessor, command boundary, warning presenter, and refresh scheduler as dependencies. The `CA1031` guards move with their methods, verbatim.
- Stays: [`AcceptedChartFacts`](src/GanttCreator.AddIn/RibbonStateService.cs:96) and workbook-generation state in [`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:41) (ADR-0088 territory — do not touch in this refactor); snapshot ownership, event wiring, invalidation.

### Staged steps

| Step | Change | Proof |
|---|---|---|
| 1 | Pin: existing ribbon-state suites green before moving | [`RibbonStateSnapshotTests`](tests/GanttCreator.AddIn.Tests/RibbonStateSnapshotTests.cs:23), [`RibbonStatePlotTests`](tests/GanttCreator.AddIn.Tests/RibbonStatePlotTests.cs:20), [`RibbonStatePreferenceTests`](tests/GanttCreator.AddIn.Tests/RibbonStatePreferenceTests.cs:22), [`RibbonStateRepublishTests`](tests/GanttCreator.AddIn.Tests/RibbonStateRepublishTests.cs:20), [`RibbonStateGateTests`](tests/GanttCreator.AddIn.Tests/RibbonStateGateTests.cs:20), [`RibbonStateActivationTests`](tests/GanttCreator.AddIn.Tests/RibbonStateActivationTests.cs:23) |
| 2 | Step A: move [`AddEntityFamily`](src/GanttCreator.AddIn/RibbonStateService.State.cs:1490) to [`EntityAddMenuModel.cs`](src/GanttCreator.AddIn/EntityAddMenuModel.cs:15); update internal references; delete shims | Same suites |
| 3 | Step B: extract main-file plot-settings setters behind delegating facade methods | Same suites; add a pin only for an uncovered setter refusal path — intent: refused plot-date commit restores previous text |
| 4 | Step C: extract plot measurement behind facade | Same suites |
| 5 | Step D (conditional): extract settings persistence behind facade, `CA1031` guards verbatim | Same suites; if extraction needs a behaviour change (presenter/scheduler semantics), stop and DEFER this sub-step with evidence |

### Blast radius

33 referencing files (validation count) — but zero caller edits except Step A internal enum references. Projects: AddIn only. Schema/public-API impact: none ([`RibbonStateService`](src/GanttCreator.AddIn/RibbonStateService.cs:41) is `internal`).

### Risks and mitigations

- Partial-class visibility: extracted types must not widen to `public`. Mitigation: `internal` only; [`InternalsVisibleTo`](AGENTS.md:1) test access unchanged.
- Mutable injected ports (`SetCatalogueWriter()` etc. on [`RibbonStateService`](src/GanttCreator.AddIn/RibbonStateService.cs:41)): collaborators must read the current port at call time, not capture at construction. Mitigation: pass accessor delegates (`Func<IConfigCatalogueWriter?>`), never a captured instance.
- Ribbon callback path: every extracted method keeps its existing `CA1031` guard and fail-safe direction. Mitigation: move bodies verbatim; no new catch blocks.
- Test fakes: the `diagnostics-service` collection suites construct the singleton; facade delegation keeps their seams.

### Re-measure target

Group: 4,220 LOC → <3,400 LOC; [`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:41) 1,699 → <1,200 LOC; [`RibbonStateService.State.cs`](src/GanttCreator.AddIn/RibbonStateService.State.cs:9) 2,521 → <1,800 LOC. Types/file: main 2 → 2, State 4 → 2.

### Non-goals

No change to snapshot semantics, accepted-facts/generation behaviour (ADR-0088), event wiring, or any ribbon control id. The quiet remainder of [`RibbonStateService.State.cs`](src/GanttCreator.AddIn/RibbonStateService.State.cs:9) is not further split in this candidate.

---

## Candidate 4 — [`ExcelWorkbookInitialiser.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:70) (validated rank 4, score 3.0)

### Target boundary (declarations)

Partial-class split of the same public type; no new public type, no port change.

- [`ExcelWorkbookInitialiser.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:70) keeps: constructor, [`IWorkbookInitialiser.Initialise()`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:107) orchestration, the three `internal virtual` seams ([`GetSheetAt()`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:62), [`GetTableAt()`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:63), [`GetHeaderRange()`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:63)), [`ITableWalkSeams`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:75) implementation, trace timing.
- New partial [`src/GanttCreator.Office/ExcelWorkbookInitialiser.TargetSelection.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:107): read-only checks and target selection (protection preflight, config-sheet/table existence, adopt-vs-create, label resolution) — the first ~190 lines of [`Initialise()`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:107).
- New partial [`src/GanttCreator.Office/ExcelWorkbookInitialiser.TableCreation.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:107): header row, table creation with appearance settings, 17-column presentation pass, plot anchor.
- New partial [`src/GanttCreator.Office/ExcelWorkbookInitialiser.Rollback.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:107): config-sheet creation/rollback and the best-effort rollback helpers, including the rollback locals currently threaded through [`Initialise()`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:107) (`wroteHeader`, `createdTable`, `createdConfigSheet`, `wrotePlotAnchor`).
- Preserved: [`IWorkbookInitialiser`](src/GanttCreator.Office/IWorkbookInitialiser.cs:23) unchanged; mutation order and rollback semantics byte-identical; catalogue write still delegated to [`IConfigCatalogueWriter`](src/GanttCreator.Office/IConfigCatalogueWriter.cs:116).

### Staged steps

| Step | Change | Proof |
|---|---|---|
| 1 | Pin: contract suite green; live-Office gate recorded as required before merge | [`WorkbookInitialiserTests`](tests/GanttCreator.Office.ContractTests/WorkbookInitialiserTests.cs:11), [`VisibleColumnWidthTests`](tests/GanttCreator.Office.ContractTests/VisibleColumnWidthTests.cs:18), [`LeadingGutterWidthTests`](tests/GanttCreator.Office.ContractTests/LeadingGutterWidthTests.cs:28) |
| 2 | Move target-selection block to [`ExcelWorkbookInitialiser.TargetSelection.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:107) (partial, same type) | Same contract tests |
| 3 | Move table-creation/presentation/anchor block to [`ExcelWorkbookInitialiser.TableCreation.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:107) | Same contract tests |
| 4 | Move rollback helpers to [`ExcelWorkbookInitialiser.Rollback.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:107); update [`ProtectionGuardFirstTests.cs`](tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:63) and [`NoSheetActivationTests.cs`](tests/GanttCreator.Architecture.Tests/NoSheetActivationTests.cs:77) file registries in the same commit if the scanned method moves file | Architecture tests + contract tests; live gate [`InitialiseSheetIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/InitialiseSheetIntegrationTests.cs:67) |

### Blast radius

10 referencing files (validation count). Projects: Office only. Schema/public-API impact: none. Architecture-test registries keyed by file path must be updated in the same commit (registry edit, not behaviour).

### Risks and mitigations

- Rollback locals are shared mutable state across the mutation sequence. Mitigation: partial split keeps them as locals/fields of the same type; do not introduce a context object in this candidate.
- `internal virtual` seams are substituted by [`TestableInitialiser`](tests/GanttCreator.Office.ContractTests/WorkbookInitialiserTests.cs:666). Mitigation: seams stay on the main partial; helpers call them through `this`.
- COM proxies: helpers receive already-held locals; no new chained expressions, no ownership change.

### Re-measure target

[`ExcelWorkbookInitialiser.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:70): 1 type / 1,871 LOC → 1 type across 3 partial files, main file <900 LOC.

### Non-goals

No change to mutation order, refusal mapping, rollback behaviour, or the adopt/create decision. No extraction to a new collaborator type in this candidate.

---

## Candidate 5 — [`ExcelGanttRowInserter.cs`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:14) (validated rank 5, score 3.0)

### Target boundary (declarations)

Partial-class split of the same public type implementing [`IGanttRowInserter`](src/GanttCreator.Office/IGanttRowInserter.cs:6) and [`IGanttRowBatchAppender`](src/GanttCreator.Office/IGanttRowBatchAppender.cs:10).

- [`ExcelGanttRowInserter.cs`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:14) keeps: constructor/ports, [`Insert()`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:80) orchestration (protection guard first, table find, parent decision call, worksheet-row insert, regroup call), [`ITableWalkSeams`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:20).
- New partial [`src/GanttCreator.Office/ExcelGanttRowInserter.ParentDecision.cs`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:1347): [`ParentDecision`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:1347), [`DecideParent()`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:1390), [`GetInsertionPosition()`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:1094), [`RegroupOutline()`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:1678).
- New partial [`src/GanttCreator.Office/ExcelGanttRowInserter.BatchAppend.cs`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:419): [`InsertMany()`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:419) and its batch helpers ([`BuildMatrix()`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:36) family as found by code mode), keeping the `internal static` test seams ([`CompareBatch()`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:25), [`LandedIds()`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:117), [`MayReuseInitialBlankRow()`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:54)) on the same type.
- Preserved: both port signatures; the `internal virtual` worksheet-row seams ([`InsertWorksheetRow()`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:1224), [`InsertWorksheetRowBelowTable()`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:1179), [`InsertWorksheetRows()`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:915)) stay on the main partial.

### Staged steps

| Step | Change | Proof |
|---|---|---|
| 1 | Pin: contract + batch suites green | [`GanttRowInserterTests`](tests/GanttCreator.Office.ContractTests/GanttRowInserterTests.cs:181), [`GanttRowBatchMatrixTests`](tests/GanttCreator.Office.ContractTests/GanttRowBatchMatrixTests.cs:35), [`GanttRowBatchReadBackTests`](tests/GanttCreator.Office.ContractTests/GanttRowBatchReadBackTests.cs:24) |
| 2 | Move parent-decision/regroup block to [`ExcelGanttRowInserter.ParentDecision.cs`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:1347) | Same suites |
| 3 | Move batch-append block to [`ExcelGanttRowInserter.BatchAppend.cs`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:419) | Same suites |
| 4 | Update [`ProtectionGuardFirstTests.cs`](tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:71) registry if [`Insert()`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:80) moves file (it should not); live gate | [`AddRowIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/AddRowIntegrationTests.cs:43) |

### Blast radius

6 referencing files (validation count). Projects: Office only. Schema/public-API impact: none.

### Risks and mitigations

- The refused-positional-insert guard (never write into an existing row) must not move relative to the read. Mitigation: partial split only; [`Insert()`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:80) body order unchanged.
- Source-assertion test in [`GanttRowInserterTests`](tests/GanttCreator.Office.ContractTests/GanttRowInserterTests.cs:1590) reads [`ExcelGanttRowInserter.cs`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:14) by path. Mitigation: code mode updates that path lookup in the same commit if the asserted member moves file; the assertion intent (real worksheet-row insert, not `ListRows.Add`) is preserved.

### Re-measure target

[`ExcelGanttRowInserter.cs`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:14): 2 types / 1,893 LOC → 1 type (+ nested [`ParentDecision`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:1347)) across 3 partial files, main file <1,100 LOC.

### Non-goals

No change to insert positioning, parent rules, batch read-back, or regroup behaviour. No new collaborator type.

---

## Candidate 6 — [`ExcelConfigCatalogueWriter.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48) (validated rank 6, score 3.0)

### Target boundary (declarations)

Partial-class split of the same public type implementing [`IConfigCatalogueWriter`](src/GanttCreator.Office/IConfigCatalogueWriter.cs:116).

- [`ExcelConfigCatalogueWriter.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48) keeps: constructor, the five port entry points ([`Write()`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:107), [`WriteTheme()`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:202), [`WriteSettings()`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:399), [`WriteChartSettings()`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:505), [`UpgradeAdditiveSchema()`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:765)), `DisplayAlerts` save/restore, host-rejected evidence ([`WriteHostRejectedEvidence()`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:385)).
- New partial [`src/GanttCreator.Office/ExcelConfigCatalogueWriter.Snapshots.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:68): [`CataloguePreservation`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:68), [`TableSnapshot`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:86), [`CapturePriorState()`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:918), [`CaptureTables()`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:945), [`CaptureThemedPriorState()`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:971), [`ReadPreservation()`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:1444), rollback.
- New partial [`src/GanttCreator.Office/ExcelConfigCatalogueWriter.Tables.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:869): [`WriteContractTables()`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:869), [`WriteOrReplaceTable()`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:1560), per-table body builders.
- Preserved: [`IConfigCatalogueWriter`](src/GanttCreator.Office/IConfigCatalogueWriter.cs:116) unchanged; write order (Types, Styles, Metrics, Settings, Config) and preservation rules (ADR-0007 D4) unchanged; the inline `CA1031` suppression with its written reason stays exactly where it is.

### Staged steps

| Step | Change | Proof |
|---|---|---|
| 1 | Pin: contract suites green | [`ConfigCatalogueWriterTests`](tests/GanttCreator.Office.ContractTests/ConfigCatalogueWriterTests.cs:8), [`ConfigCatalogueReaderTests`](tests/GanttCreator.Office.ContractTests/ConfigCatalogueReaderTests.cs:668) (writer paths), [`ConfigGraph`](tests/GanttCreator.Office.ContractTests/ConfigGraph.cs:17) |
| 2 | Move snapshot/preservation/rollback block to [`ExcelConfigCatalogueWriter.Snapshots.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:68) | Same suites |
| 3 | Move per-table write block to [`ExcelConfigCatalogueWriter.Tables.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:869) | Same suites |
| 4 | Update [`ProtectionGuardFirstTests.cs`](tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:69) registry if [`Write()`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:107) moves file (it should not); live gate | [`ConfigCatalogueIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/ConfigCatalogueIntegrationTests.cs:66) |

### Blast radius

8 referencing files (validation count). Projects: Office only. Schema/public-API impact: none — the five catalogue tables, their names, and contents are byte-identical.

### Risks and mitigations

- Transactional rollback: snapshots must be captured before first mutation, in the same order. Mitigation: partial split only; [`Write()`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:107) sequence unchanged.
- [`TestableWriter`](tests/GanttCreator.Office.ContractTests/ConfigGraph.cs:18) substitutes `internal virtual` seams. Mitigation: seams stay on the main partial.
- The `CA1031` inline suppression is the approved form ([`AGENTS.md`](AGENTS.md:1)); moving the method must carry the pragma and its reason verbatim — no new suppression, no project-wide `NoWarn`.

### Re-measure target

[`ExcelConfigCatalogueWriter.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48): 3 types / 2,036 LOC → 1 type (+ 2 nested records in the Snapshots partial) across 3 partial files, main file <1,100 LOC.

### Non-goals

No change to catalogue contents, table order, preservation, theme/settings/chart-settings writes, or additive-schema upgrade. [`ExcelConfigCatalogueReader.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:1) is MONITOR and is not touched.

---

## Candidate 7 — [`GanttRowValidator.cs`](src/GanttCreator.Core/GanttRowValidator.cs:32) (validated rank 7, score 3.0)

### Target boundary (declarations)

- [`GanttRowValidator.cs`](src/GanttCreator.Core/GanttRowValidator.cs:32) keeps: both public [`Validate()`](src/GanttCreator.Core/GanttRowValidator.cs:40) overloads, the field-pass loop, duplicate-id indexing, deterministic ordering, outcome construction.
- New [`src/GanttCreator.Core/GanttRowFieldValidator.cs`](src/GanttCreator.Core/GanttRowValidator.cs:210): `internal static class GanttRowFieldValidator` holding [`ValidateFields()`](src/GanttCreator.Core/GanttRowValidator.cs:210) and its per-field helpers ([`ValidateStyleKey()`](src/GanttCreator.Core/GanttRowValidator.cs:475), [`ValidateLabelPosition()`](src/GanttCreator.Core/GanttRowValidator.cs:532), [`ValidateDateLabelPosition()`](src/GanttCreator.Core/GanttRowValidator.cs:602), [`ValidateColours()`](src/GanttCreator.Core/GanttRowValidator.cs:668), [`ValidateSortOrder()`](src/GanttCreator.Core/GanttRowValidator.cs:682), [`ValidateDates()`](src/GanttCreator.Core/GanttRowValidator.cs:715), [`ValidateParentId()`](src/GanttCreator.Core/GanttRowValidator.cs:820), [`ValidateColour()`](src/GanttCreator.Core/GanttRowValidator.cs:855), [`ClassifyCellState()`](src/GanttCreator.Core/GanttRowValidator.cs:162)).
- New [`src/GanttCreator.Core/GanttRowCrossRowValidator.cs`](src/GanttCreator.Core/GanttRowValidator.cs:109): `internal static class GanttRowCrossRowValidator` holding [`CheckCriticalParents()`](src/GanttCreator.Core/GanttRowValidator.cs:109), [`CheckChildCapacityAndDepth()`](src/GanttCreator.Core/GanttRowValidator.cs:110), [`PropagateBlockedParents()`](src/GanttCreator.Core/GanttRowValidator.cs:119), [`IsUsableChildCapableRow()`](src/GanttCreator.Core/GanttRowValidator.cs:1335).
- [`ValidatedRow`](src/GanttCreator.Core/GanttRowValidator.cs:148) moves from `private` nested to `internal` (Core assembly) so both helpers can thread it; it is not public API.
- Preserved: [`GanttRowValidator.Validate()`](src/GanttCreator.Core/GanttRowValidator.cs:40) signatures, issue codes, severities, and deterministic sort order unchanged.

### Staged steps

| Step | Change | Proof |
|---|---|---|
| 1 | Pin: validator suites green | [`GanttRowValidatorTests`](tests/GanttCreator.Core.Tests/GanttRowValidatorTests.cs:5), [`GanttRowValidatorTests.Fields`](tests/GanttCreator.Core.Tests/GanttRowValidatorTests.Fields.cs:4), [`GanttRowValidatorMessageTests`](tests/GanttCreator.Core.Tests/GanttRowValidatorMessageTests.cs:22) |
| 2 | Extract field pass to [`GanttRowFieldValidator.cs`](src/GanttCreator.Core/GanttRowValidator.cs:210) | Same suites |
| 3 | Extract cross-row pass to [`GanttRowCrossRowValidator.cs`](src/GanttCreator.Core/GanttRowValidator.cs:109) | Same suites; add a pin only for an uncovered propagation case — intent: child of a parent blocked by the seven-child cap is itself blocked regardless of row order |

### Blast radius

16 referencing files (validation count). Projects: Core only. Schema/public-API impact: none.

### Risks and mitigations

- The two-pass propagation order is load-bearing (see the comment at [`PropagateBlockedParents()`](src/GanttCreator.Core/GanttRowValidator.cs:119)). Mitigation: move bodies verbatim; [`Validate()`](src/GanttCreator.Core/GanttRowValidator.cs:50) call order unchanged.
- [`ValidatedRow`](src/GanttCreator.Core/GanttRowValidator.cs:148) visibility widening private → internal: Core-internal only, no public surface change.

### Re-measure target

[`GanttRowValidator.cs`](src/GanttCreator.Core/GanttRowValidator.cs:32): 2 types / 1,344 LOC → 1 type / <700 LOC.

### Non-goals

No new validation rule, code, severity, or ordering change. No change to [`EntityTypeCatalog`](src/GanttCreator.Core/GanttCatalogues.cs:22) or any catalogue.

---

## Candidate 8 — [`ActivityPasteParser.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:9) (validated rank 8, score 2.0; sequenced first as quick win)

### Target boundary (declarations)

- [`ActivityPasteParser.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:9) keeps: [`Parse()`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:24) as the sole public entry point, the row-classification loop, [`Finish()`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:1019), [`Refuse()`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:1054).
- New [`src/GanttCreator.Core/Paste/PasteDelimiterSelection.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:222): `internal static class PasteDelimiterSelection` holding [`SelectCandidate()`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:222), [`Score()`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:254), and the delimiter table currently at [`_delimiters`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:11).
- New [`src/GanttCreator.Core/Paste/PasteHeaderDetection.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:309): `internal static class PasteHeaderDetection` holding [`FindHeader()`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:309), [`ReadRoles()`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:341), [`HasP6HeaderSignal()`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:347).
- New [`src/GanttCreator.Core/Paste/PasteRoleResolution.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:488): `internal static class PasteRoleResolution` holding [`ResolveRoles()`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:488), [`RefineAgainstData()`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:419), and [`RoleMap`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:1093) (private nested → internal).
- [`Candidate`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:1086) moves with delimiter selection (private nested → internal, Paste assembly-internal only).
- Preserved: [`ActivityPasteParser.Parse()`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:24) signature and all refusal kinds/messages unchanged. Existing sibling helpers ([`PasteTextScanner`](src/GanttCreator.Core/Paste/PasteTextScanner.cs:19), [`PasteRowClassifier`](src/GanttCreator.Core/Paste/PasteRowClassifier.cs:7), [`PasteDateParser`](src/GanttCreator.Core/Paste/PasteDateParser.cs:48)) untouched.

### Staged steps

| Step | Change | Proof |
|---|---|---|
| 1 | Pin: paste suites green (validation baseline included these filters, 94/94) | [`PasteActivityListTests`](tests/GanttCreator.Core.Tests/PasteActivityListTests.cs:12), [`PasteActivityParserBranchTests`](tests/GanttCreator.Core.Tests/PasteActivityParserBranchTests.cs:16), [`PasteActivityParserRoleAndSummaryTests`](tests/GanttCreator.Core.Tests/PasteActivityParserRoleAndSummaryTests.cs:17), [`PasteActivityFixtureMatrixTests`](tests/GanttCreator.Core.Tests/PasteActivityFixtureMatrixTests.cs:22) |
| 2 | Extract delimiter selection + header detection | Same suites |
| 3 | Extract role resolution; delete moved private nested types from [`ActivityPasteParser.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:9) | Same suites plus [`PasteTextScannerContractTests`](tests/GanttCreator.Core.Tests/PasteTextScannerContractTests.cs:9) (asserted through [`Parse()`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:24)) |

### Blast radius

2 referencing files (validation count): one production caller ([`PasteActivitiesCommand.cs`](src/GanttCreator.AddIn/PasteActivitiesCommand.cs:108)) plus its own file. Projects: Core only. Schema/public-API impact: none.

### Risks and mitigations

- Low churn (6 commits) means low urgency, not low safety: the risk is wasted effort, mitigated by sequencing it first as a cheap, reversible win. Behaviour risk is low because every phase is already a separate private method and tests assert through [`Parse()`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:24).

### Re-measure target

[`ActivityPasteParser.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:9): ≥3 types / 1,100 LOC → 1 type / <600 LOC.

### Non-goals

No change to delimiter scoring, header/P6 detection, role mapping, preview reasons, or draft validation. No new public entry point.

---

## Candidate 9 — [`ExcelWorkbookRecovery.cs`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:24) (validated rank 9, score 2.0)

### Target boundary (declarations)

Partial-class split of the same public type implementing [`IWorkbookRecovery`](src/GanttCreator.Office/IWorkbookRecovery.cs:165).

- [`ExcelWorkbookRecovery.cs`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:24) keeps: constructor/ports, [`Inspect()`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:84) entry and refusal mapping, [`Recover()`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:371) entry (protection guard first), [`ITableWalkSeams`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:35).
- New partial [`src/GanttCreator.Office/ExcelWorkbookRecovery.Inspect.cs`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:84): [`InspectStructureRepair()`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:179), [`InspectRebuild()`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:220), [`RefusalForConfigState()`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:912), [`Refused()`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:1039).
- New partial [`src/GanttCreator.Office/ExcelWorkbookRecovery.Apply.cs`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:371): [`ApplyRebuild()`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:468), [`ApplyStructureRepair()`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:542), [`ApplyTableRename()`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:621), [`ApplyCreateGanttSheet()`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:685), [`CreateConfigurationSheet()`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:784), [`RenameConfigurationSheet()`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:846), and the column-visibility reapply helper used after sheet recreation.
- Preserved: [`IWorkbookRecovery`](src/GanttCreator.Office/IWorkbookRecovery.cs:165) unchanged; [`Inspect()`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:84) remains read-only (no host write before confirmation); [`Recover()`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:371) remains the only mutating entry.

### Staged steps

| Step | Change | Proof |
|---|---|---|
| 1 | Pin: recovery contract suites green | [`WorkbookRecoveryTests`](tests/GanttCreator.Office.ContractTests/WorkbookRecoveryTests.cs:8), [`ExcelWorkbookRecoveryColumnVisibilityTests`](tests/GanttCreator.Office.ContractTests/ExcelWorkbookRecoveryColumnVisibilityTests.cs:18) |
| 2 | Move inspect helpers to [`ExcelWorkbookRecovery.Inspect.cs`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:84) | Same suites |
| 3 | Move apply helpers to [`ExcelWorkbookRecovery.Apply.cs`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:371); update [`ProtectionGuardFirstTests.cs`](tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:68) registry if [`Recover()`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:371) moves file (it should not); live gate | [`CorruptedSettingsRecoveryIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/CorruptedSettingsRecoveryIntegrationTests.cs:416) |

### Blast radius

4 referencing files (validation count). Projects: Office only. Schema/public-API impact: none.

### Risks and mitigations

- [`Inspect()`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:84) must stay read-only; a helper extracted from the apply side must never be called from inspect. Mitigation: partial split keeps the call graph identical; [`WorkbookRecoveryTests`](tests/GanttCreator.Office.ContractTests/WorkbookRecoveryTests.cs:8) pin refusal-before-write.
- Chart targeting ([`_chart`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:48), ADR-0078 D11) is constructor state on the same type. Mitigation: partial split, no new type, no state threading.

### Re-measure target

[`ExcelWorkbookRecovery.cs`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:24): 1 top-level type / 1,864 LOC → 1 type across 3 partial files, main file <900 LOC.

### Non-goals

No change to inspection decisions, confirmation flow, repair plans, or refusal reasons. No new helper type.

---

## ADR-0088 acceptance edits (specification only — code mode applies)

Current state: [`docs/adr/0088-workbook-session-boundary.md`](docs/adr/0088-workbook-session-boundary.md:3) line 3 reads `- **Status:** Draft (pending owner acceptance; drafted 2026-12-12 by architect decision for CR01+CR04+CR05b)`, line 4 `- **Date:** 2026-12-12`. Index row at [`docs/DECISIONS.md`](docs/DECISIONS.md:80) reads `Draft (pending owner acceptance) | 2026-12-12`.

Conventions observed in accepted neighbours: [`docs/adr/0087-commercial-signing-route.md`](docs/adr/0087-commercial-signing-route.md:3) uses `- **Status**: Accepted (owner decisions 2026-12-09; implementation **planned**, not started)` with `- **Date**: 2026-12-09` unchanged; [`docs/adr/0084-msi-installer-and-packaging.md`](docs/adr/0084-msi-installer-and-packaging.md:3) and [`docs/adr/0080-paste-bulk-row-insert.md`](docs/adr/0080-paste-bulk-row-insert.md:3) likewise carry the acceptance date inside the Status text while the Date line stays the decision date. Index rows in [`docs/DECISIONS.md`](docs/DECISIONS.md:76) mirror the same `Accepted (owner decisions YYYY-MM-DD; …)` wording.

Exact edits (two files, no other ADR text changes):

1. [`docs/adr/0088-workbook-session-boundary.md`](docs/adr/0088-workbook-session-boundary.md:3), line 3: replace the whole Status line with `- **Status:** Accepted (owner acceptance 2026-12-12)`. Keep the existing `**Status:**` colon placement in this file (do not reformat to the neighbours' `**Status**:` — that would be an unrelated formatting change). Remove the "drafted … by architect decision" clause: it is Draft wording and must not survive acceptance.
2. [`docs/adr/0088-workbook-session-boundary.md`](docs/adr/0088-workbook-session-boundary.md:4), line 4: **no change**. Date stays `2026-12-12` (drafted and accepted the same day; per the neighbour convention the Date line is the decision date and acceptance is recorded in Status).
3. [`docs/DECISIONS.md`](docs/DECISIONS.md:80), ADR-0088 row: replace `Draft (pending owner acceptance)` with `Accepted (owner acceptance 2026-12-12)`. Title, date cell (`2026-12-12`), and link cell unchanged.

No other line in [`docs/adr/0088-workbook-session-boundary.md`](docs/adr/0088-workbook-session-boundary.md:1) changes: Context, Decision (items 1–4), Consequences, and Alternatives rejected are untouched. Recommended as its own `docs:` commit, separate from any refactor candidate, followed by [`scripts/check-md-links.ps1`](scripts/check-md-links.ps1:1) and [`scripts/check-status.ps1`](scripts/check-status.ps1:1) (both **Not run** in this design pass).

---

## Overall sequence, commit grouping, and guard

Implementation order (validated rank order, with validation's own sequencing adjustments: rank 8 first as quick win, rank 7 before the Office three because it needs no live-Office gate):

1. Candidate 8 — [`ActivityPasteParser.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:9) (quick win, 1 caller).
2. Candidate 1 — [`SceneBuilder.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346) (records first, phases second).
3. Candidate 2 — [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46) (timings first, pre-mutation writes second).
4. Candidate 3 (merged) — [`RibbonStateService`](src/GanttCreator.AddIn/RibbonStateService.cs:41) group: Step A ([`AddEntityFamily`](src/GanttCreator.AddIn/RibbonStateService.State.cs:1490)) → Step B (main-file setters) → Step C (plot measurement) → Step D (settings persistence, conditional).
5. Candidate 7 — [`GanttRowValidator.cs`](src/GanttCreator.Core/GanttRowValidator.cs:32) (Core, no live gate).
6. Candidate 4 — [`ExcelWorkbookInitialiser.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:70) (live gate).
7. Candidate 5 — [`ExcelGanttRowInserter.cs`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:14) (live gate).
8. Candidate 6 — [`ExcelConfigCatalogueWriter.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48) (live gate).
9. Candidate 9 — [`ExcelWorkbookRecovery.cs`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:24) (live gate).

Dependencies: none between candidates except internal staging (records before phases in Candidate 1; timings before pre-mutation writes in Candidate 2; Step A before B/C/D in Candidate 3). Candidates 4–6 and 9 are independent of each other but all require the live-Office gate ([`scripts/verify-office.ps1`](scripts/verify-office.ps1:1)) before merge; if the gate cannot run, those commits do not land.

Commit grouping: one commit per candidate preferred, Conventional Commit prefix per [`AGENTS.md`](AGENTS.md:1) (e.g. `refactor:`), with the candidate's staged steps as separate commits only where a step is independently green and reversible (Candidate 1 records vs phases; Candidate 2 timings vs writes; Candidate 3 Steps A–D). Architecture-test registry updates ([`ProtectionGuardFirstTests.cs`](tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:62), [`RefreshOrchestratorAuthorityTests.cs`](tests/GanttCreator.Architecture.Tests/RefreshOrchestratorAuthorityTests.cs:35), [`PlotGeometryAuthorityTests.cs`](tests/GanttCreator.Architecture.Tests/PlotGeometryAuthorityTests.cs:35)) land in the same commit as the move that necessitates them. ADR-0088 acceptance is a separate `docs:` commit. Each commit: targeted tests → [`scripts/verify-quick.ps1`](scripts/verify-quick.ps1:1) → [`docs/STATUS.md`](docs/STATUS.md:1) update → checklist self-certification per [`docs/08-TEST-CHECKLIST.md`](docs/08-TEST-CHECKLIST.md:1).

Guard recommendation: no new tooling. Reuse the existing architecture-test patterns — file/method registries in [`ProtectionGuardFirstTests.cs`](tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:62) and single-caller authority in [`RefreshOrchestratorAuthorityTests.cs`](tests/GanttCreator.Architecture.Tests/RefreshOrchestratorAuthorityTests.cs:35) — updated in the same commit as each move. Re-measure after each candidate with the validation method (splitlines LOC + type regex over `src/**/*.cs`, hotspot loop) and record before/after in [`docs/STATUS.md`](docs/STATUS.md:1); do not invent a new CI rule for file size in this programme.

## DEFERRED / conditional items (explicit)

No candidate is fully deferred. Two sub-steps are conditional and must stop rather than guess:

- Candidate 1, Step 3 (phase split): DEFER the phase extraction (ship records-only) if extracting a phase requires changing [`SceneBuilder.TryBuild()`](src/GanttCreator.Core/Scene/SceneBuilder.cs:358)'s signature, refusal order, or any public type. Evidence trigger: the internal context cannot carry the threaded locals without a public change.
- Candidate 3, Step D (settings persistence): DEFER if [`RibbonSettingsPersistence`](src/GanttCreator.AddIn/RibbonStateService.State.cs:248) cannot be extracted without changing presenter/scheduler semantics or dropping a `CA1031` guard. Evidence trigger: extraction needs behaviour change, which the staged pattern forbids.

Everything else is designed as safely refactorable as ranked: move-only or partial-split steps, entry points preserved, behaviour pinned by existing tests named per candidate.

## Outcome / Changed / Proof / Office / Risk / Deferred / Next

- **Outcome:** Target boundaries, staged steps, blast radii, risks, re-measure targets, and non-goals designed for all nine merged validated REFACTOR candidates, plus exact ADR-0088 acceptance edits.
- **Changed:** only [`plans/file-health-refactor-design.md`](plans/file-health-refactor-design.md:1) created. No code, tests, or ADR files edited.
- **Proof:** file structure, entry points, and test names observed via `read_file`/`search_files` this session; ranking, LOC, churn, and referencer counts taken from [`plans/file-health-refactor-survey.md`](plans/file-health-refactor-survey.md:348). No test or build command was run in this design pass (**Not run**).
- **Office:** Not run — live-Office gate required by code mode for Candidates 4, 5, 6, 9 before merge.
- **Risk:** Candidate 3 Step D and Candidate 1 Step 3 are conditional (see DEFERRED). Office partial splits carry architecture-registry churn, mitigated by same-commit registry updates.
- **Deferred:** [`ExcelShapeWriter`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) group (MONITOR, excluded by validation); conditional sub-steps above.
- **Next:** Code mode implements in the sequence above, one candidate per commit, starting with Candidate 8; ADR-0088 acceptance edits land as a separate `docs:` commit.

## Post-implementation verification

VERDICT: SUCCESSFUL-WITH-DEFECTS
SCOPE: Commits [`1ac6abad`](plans/file-health-refactor-design.md:1) to [`604f58a3`](plans/file-health-refactor-design.md:1), checked against [`plans/file-health-refactor-design.md`](plans/file-health-refactor-design.md:1) and [`plans/file-health-refactor-survey.md`](plans/file-health-refactor-survey.md:348). Full gates were not re-run. Targeted tests were re-run. Live Office was not run.
COUNTS: 0 blockers, 0 high, 2 medium, 1 low

TOP RISK: No behaviour defect was found. The only code defect is a duplicated documentation block in Candidate 4. Two size targets were missed and were recorded honestly.

### Re-measured sizes (splitlines LOC, type regex, before [`275f8424`](plans/file-health-refactor-design.md:1) to after [`604f58a3`](plans/file-health-refactor-design.md:1))

| Candidate | Main file before | Main file after | Verdict |
|---|---|---|---|
| C8 [`ActivityPasteParser.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:9) | 1,100 LOC, 3 types | 576 LOC, 1 type | VERIFIED |
| C1 [`SceneBuilder.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:30) | 1,963 LOC, 7 types | 307 LOC, 1 type | VERIFIED |
| C2 [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46) | 1,950 LOC, 3 types | 1,797 LOC, 1 type | VERIFIED-WITH-DEFECTS |
| C3 [`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:601) group | 4,220 LOC (1,699 + 2,521) | 3,604 LOC (1,463 + 2,141) | VERIFIED-WITH-DEFECTS |
| C7 [`GanttRowValidator.cs`](src/GanttCreator.Core/GanttRowValidator.cs:32) | 1,344 LOC, 2 types | 145 LOC, 1 type | VERIFIED |
| C4 [`ExcelWorkbookInitialiser.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:70) | 1,871 LOC, 1 type | 581 LOC, 1 type | VERIFIED-WITH-DEFECTS |
| C5 [`ExcelGanttRowInserter.cs`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:14) | 1,893 LOC, 2 types | 847 LOC, 1 type | VERIFIED |
| C6 [`ExcelConfigCatalogueWriter.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48) | 2,036 LOC, 3 types | 903 LOC, 1 type | VERIFIED |
| C9 [`ExcelWorkbookRecovery.cs`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:24) | 1,864 LOC, 1 type | 544 LOC, 1 type | VERIFIED |

New files measured: [`PasteDelimiterSelection.cs`](src/GanttCreator.Core/Paste/PasteDelimiterSelection.cs:1) 106 LOC, [`PasteHeaderDetection.cs`](src/GanttCreator.Core/Paste/PasteHeaderDetection.cs:1) 99 LOC, [`PasteRoleResolution.cs`](src/GanttCreator.Core/Paste/PasteRoleResolution.cs:1) 339 LOC, [`SceneBuildRequest.cs`](src/GanttCreator.Core/Scene/SceneBuildRequest.cs:1) 242 LOC, [`SceneBuilderRefusal.cs`](src/GanttCreator.Core/Scene/SceneBuilderRefusal.cs:1) 82 LOC, [`SceneBuilderPhases.cs`](src/GanttCreator.Core/Scene/SceneBuilderPhases.cs:1) 1,340 LOC, [`GanttRefreshTimings.cs`](src/GanttCreator.Office/GanttRefreshTimings.cs:1) 59 LOC, [`GanttRefreshPreMutationWrites.cs`](src/GanttCreator.Office/GanttRefreshPreMutationWrites.cs:38) 140 LOC, [`RibbonPlotMeasurement.cs`](src/GanttCreator.AddIn/RibbonPlotMeasurement.cs:1) 198 LOC, [`RibbonSettingsPersistence.cs`](src/GanttCreator.AddIn/RibbonSettingsPersistence.cs:62) 241 LOC, [`RibbonPlotSettings.cs`](src/GanttCreator.AddIn/RibbonPlotSettings.cs:1) 327 LOC, [`GanttRowFieldValidator.cs`](src/GanttCreator.Core/GanttRowFieldValidator.cs:1) 779 LOC, [`GanttRowCrossRowValidator.cs`](src/GanttCreator.Core/GanttRowCrossRowValidator.cs:1) 432 LOC.

### Per-candidate findings

| # | Severity | Where | Issue |
|---|---|---|---|
| 1 | P2 | [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46) | Design target under 1,600 LOC was not reached. After is 1,797 LOC. Recorded in [`docs/STATUS.md`](docs/STATUS.md:1). |
| 2 | P2 | [`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:601) group | Design target under 3,400 LOC was not reached. After is 3,604 LOC. Date setters were deferred. Recorded in [`docs/STATUS.md`](docs/STATUS.md:1). |
| 3 | P3 | [`ExcelWorkbookInitialiser.TableCreation.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.TableCreation.cs:92) | One documentation block is duplicated before [`HideGridlines()`](src/GanttCreator.Office/ExcelWorkbookInitialiser.TableCreation.cs:128). The move is not fully verbatim. No behaviour effect was found. |

### Detail

#### C8 Paste — VERIFIED

[`ActivityPasteParser.Parse()`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:24) stays the sole entry point. Extracted bodies differ only by type qualification, visibility, and new summary lines. Normalised line comparison found no logic change. Re-run observed 332 passed, 0 failed.

#### C1 SceneBuilder — VERIFIED

[`SceneBuilder.TryBuild()`](src/GanttCreator.Core/Scene/SceneBuilder.cs:30) signature is unchanged. Refusal order is unchanged: null request, validation, null bounds, invalid plot range, invalid layout settings, empty events, unresolvable projection, unresolvable style, invalid layout settings, unresolvable lane anchor, invalid layout settings. The conditional stop-point was honoured. Phase extraction did not need a public change. Re-run observed 94 passed, 0 failed. Architecture observed 185 passed, 0 failed.

#### C2 Orchestrator — VERIFIED-WITH-DEFECTS (P2, target miss only)

[`IGanttRefreshOrchestrator`](src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:292) has no diff. [`GanttRefreshPreMutationWrites.Apply()`](src/GanttCreator.Office/GanttRefreshPreMutationWrites.cs:38) keeps outline, then duration, then StyleKey order. It short-circuits on the first refusal. Refusal mapping stays in [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:668), including [`RefuseAfterWrites()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1725). Stage scope and timestamps are threaded through unchanged. Re-run observed 88 passed, 0 failed. The size target miss is finding 1.

#### C3 Ribbon — VERIFIED-WITH-DEFECTS (P2, partial scope only)

[`RibbonStateService.Instance`](src/GanttCreator.AddIn/RibbonStateService.cs:601) facade is unchanged. [`AddEntityFamily`](src/GanttCreator.AddIn/EntityAddMenuModel.cs:15) moved to [`EntityAddMenuModel.cs`](src/GanttCreator.AddIn/EntityAddMenuModel.cs:15). Shims were deleted. Test edits only rename the enum reference. [`RibbonSettingsPersistence.TryWriteSettings()`](src/GanttCreator.AddIn/RibbonSettingsPersistence.cs:133) keeps the [`CA1031`](src/GanttCreator.AddIn/RibbonSettingsPersistence.cs:152) guard verbatim at [`RibbonSettingsPersistence.cs`](src/GanttCreator.AddIn/RibbonSettingsPersistence.cs:152). The catalogue writer is read through an accessor at call time. Date setters stay in [`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:968). They call [`InvalidatePlotDateRow()`](src/GanttCreator.AddIn/RibbonStateService.State.cs:77) and the dialog path at [`PickPlotDate()`](src/GanttCreator.AddIn/RibbonStateService.cs:897). The deferral is justified by that coupling. Re-run observed 136 passed, 0 failed. The size target miss is finding 2.

#### C7 Validator — VERIFIED

[`GanttRowValidator.Validate()`](src/GanttCreator.Core/GanttRowValidator.cs:40) signatures are unchanged. Extracted bodies differ only by type qualification and visibility. Call order is unchanged. Re-run observed 149 passed, 0 failed.

#### C4 Initialiser — VERIFIED-WITH-DEFECTS (P3, documentation only)

Normalised comparison found no code-line change. It found 17 extra documentation lines. [`ExcelWorkbookInitialiser.TableCreation.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.TableCreation.cs:92) repeats the [`HideGridlines()`](src/GanttCreator.Office/ExcelWorkbookInitialiser.TableCreation.cs:128) documentation block. Delete one block. Behaviour change: none. Office contract filter observed 188 passed, 0 failed for Candidates 4, 5, 6, and 9 combined.

#### C5 Inserter — VERIFIED

Normalised comparison found no code-line change. The source-assertion test in [`GanttRowInserterTests.cs`](tests/GanttCreator.Office.ContractTests/GanttRowInserterTests.cs:1606) now reads all three parts. Assertions are unchanged.

#### C6 CatalogueWriter — VERIFIED

Normalised comparison found no code-line change apart from region markers. Entry points stayed in the main part. The inline [`CA1031`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48) suppression moved with its method. No new suppression was added.

#### C9 Recovery — VERIFIED

Normalised comparison found no code-line change. [`Inspect()`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:84) and [`Recover()`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:371) stayed in the main part.

#### ADR-0088 — VERIFIED

Commit [`2c89ab78`](plans/file-health-refactor-design.md:1) changed exactly two lines. [`docs/adr/0088-workbook-session-boundary.md`](docs/adr/0088-workbook-session-boundary.md:3) now reads Accepted (owner acceptance 2026-12-12). [`docs/adr/0088-workbook-session-boundary.md`](docs/adr/0088-workbook-session-boundary.md:4) Date is unchanged. [`docs/DECISIONS.md`](docs/DECISIONS.md:80) row matches. No other ADR text changed.

### Boundaries, registries, and hygiene

- No port interface diff was found for [`IGanttRefreshOrchestrator`](src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:292), [`IWorkbookInitialiser`](src/GanttCreator.Office/IWorkbookInitialiser.cs:23), [`IGanttRowInserter`](src/GanttCreator.Office/IGanttRowInserter.cs:6), [`IConfigCatalogueWriter`](src/GanttCreator.Office/IConfigCatalogueWriter.cs:116), or [`IWorkbookRecovery`](src/GanttCreator.Office/IWorkbookRecovery.cs:165).
- No project file diff was found. Core extractions add no Office reference. New Core files contain no Office using directive.
- Pragma disable count in source is 171 before and 171 after. No new suppression was added. No [`Thread.Sleep()`](src/GanttCreator.AddIn/RibbonStateService.cs:601) and no COM [`Task.Run()`](src/GanttCreator.AddIn/RibbonStateService.cs:601) were introduced in the diff scan.
- No file was deleted in the 11 commits. No test file was deleted.
- Registry edits in [`ProtectionGuardFirstTests.Classification.cs`](tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.Classification.cs:731) fold partial parts in declared order and fail on an undeclared part. [`NoSheetActivationTests.cs`](tests/GanttCreator.Architecture.Tests/NoSheetActivationTests.cs:76) adds the two new creator parts. [`SheetLayoutAuthorityTests.cs`](tests/GanttCreator.Architecture.Tests/SheetLayoutAuthorityTests.cs:181) moves one required site to the part that now holds it. No assertion was weakened. Architecture re-run observed 185 passed, 0 failed.
- Commit messages are Conventional. One candidate per commit holds, plus the ADR commit and the STATUS commit.
- [`docs/STATUS.md`](docs/STATUS.md:1) records the C2 target miss, the C3 partial scope, the date-setter deferral, and the live gate as owed. The entry is factual.
- Tree state: clean. [`git status --short`](plans/file-health-refactor-design.md:1) was empty before tests and after tests. The visible [`_status.py`](plans/file-health-refactor-design.md:1) file is in the VS Code tasks folder outside the repo. It is not tracked. It is not in the repo root.

### Gates run by this verifier

- Core filter SceneBuilder: 94 passed, 0 failed.
- Core filter Paste: 332 passed, 0 failed.
- Core filter GanttRowValidator: 149 passed, 0 failed.
- Office contract filter GanttRefreshOrchestrator: 88 passed, 0 failed.
- AddIn filter RibbonState: 136 passed, 0 failed.
- Architecture full project: 185 passed, 0 failed.
- Office contract filter for Candidates 4, 5, 6, and 9: 188 passed, 0 failed.
- Full [`scripts/verify-quick.ps1`](scripts/verify-quick.ps1:1): Not run. Targeted results did not contradict the claim.
- Full [`scripts/verify.ps1`](scripts/verify.ps1:1): Not run. Same reason.
- Live [`scripts/verify-office.ps1`](scripts/verify-office.ps1:1): Not run. Correctly recorded as owed in [`docs/STATUS.md`](docs/STATUS.md:1). No live claim was found.

NEXT: Code mode deletes the duplicated documentation block in finding 3. The live Office gate remains owed to a human host for Candidates 4, 5, 6, and 9.

---

## Continuation design (C3 date setters + C2 slice 2)

Design only. No code changed by this section. Binding bar carried over from the verification above: structural moves only, behaviour unchanged, [`AGENTS.md`](AGENTS.md:1) wins, [`00-ponytail`](docs/00-PONYTAIL.md:1) smallest-diff ladder after tracing the real flow, [`02-architecture`](docs/02-ARCHITECTURE.md:1) boundaries. Deferral evidence: [`docs/STATUS.md`](docs/STATUS.md:1) line 1 records the C3 date setters as DEFERRED for coupling to the date-picker dialog and [`PlotDateRow`](src/GanttCreator.AddIn/RibbonStateService.State.cs:57) invalidation, and the C2 <1,600 LOC target as not reached by the designed steps alone.

### C3 — date setters: DESIGN-READY

#### Dependency inventory (every dependency of the date cluster, as read in current code)

The cluster is [`SetPlotStartAuto()`](src/GanttCreator.AddIn/RibbonStateService.cs:689), [`SetPlotFinishAuto()`](src/GanttCreator.AddIn/RibbonStateService.cs:791), [`PickPlotDate()`](src/GanttCreator.AddIn/RibbonStateService.cs:897), [`SetPlotStartDate()`](src/GanttCreator.AddIn/RibbonStateService.cs:968) and [`SetPlotFinishDate()`](src/GanttCreator.AddIn/RibbonStateService.cs:1164), plus the [`TryAcceptExplicitStart()`](src/GanttCreator.AddIn/RibbonStateService.cs:1038) / [`TryAcceptExplicitFinish()`](src/GanttCreator.AddIn/RibbonStateService.cs:1055) wrappers. Dependencies, exhaustively:

| Dependency | How the cluster uses it | Direction needed |
|---|---|---|
| [`_state`](src/GanttCreator.AddIn/RibbonStateService.cs:186) snapshot | Read on every path; committed with `with` before persist; restored to `previous` on a refused write | extracted → host: `Func<RibbonState>` getter + `Action<RibbonState>` setter (the [`RibbonPlotSettings`](src/GanttCreator.AddIn/RibbonPlotSettings.cs:19) pattern) |
| [`TryPersistPlotRange()`](src/GanttCreator.AddIn/RibbonStateService.State.cs:39) | Called AFTER the state commit on every accepted path; `false` restores `previous`. Scheduling lives inside it: [`TryWriteSettings()`](src/GanttCreator.AddIn/RibbonSettingsPersistence.cs:133) calls the scheduler only on success at [`RibbonSettingsPersistence.cs`](src/GanttCreator.AddIn/RibbonSettingsPersistence.cs:168) | extracted → host: `Func<bool>` (method group). The extracted type must NOT schedule anything itself |
| [`PresentWarning()`](src/GanttCreator.AddIn/RibbonStateService.cs:1064) | Every refusal path (unparseable text, inverted range, seeded-bound inversion). Its `CA1031` guard at [`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:1067) wraps the mutable [`_warningPresenter`](src/GanttCreator.AddIn/RibbonStateService.cs:377) field, mutated by [`SetWarningPresenter()`](src/GanttCreator.AddIn/RibbonStateService.cs:390) | extracted → host: `Action<string>` method group `PresentWarning`. Capturing `_warningPresenter` by value at construction would break [`SetWarningPresenter()`](src/GanttCreator.AddIn/RibbonStateService.cs:390) — forbidden |
| [`InvalidatePlotDateRow()`](src/GanttCreator.AddIn/RibbonStateService.State.cs:77) | Every exit path except the picker cancel/no-op returns in [`PickPlotDate()`](src/GanttCreator.AddIn/RibbonStateService.cs:897), which invalidate nothing | extracted → host: `Action<PlotDateRow>` method group. The helper itself stays on the host (it owns the three [`InvalidateControl()`](src/GanttCreator.AddIn/RibbonStateService.State.cs:1866) calls) |
| [`PlotDateRow`](src/GanttCreator.AddIn/RibbonStateService.State.cs:57) enum | Private nested enum; referenced only inside the two [`RibbonStateService`](src/GanttCreator.AddIn/RibbonStateService.cs:41) partial files (18 hits, all in those files) | Move the enum to the new file as a top-level `internal enum`; host helper signature unchanged in shape |
| [`ShowPlotDatePicker()`](src/GanttCreator.AddIn/RibbonStateService.cs:875) | `protected virtual`, called once in [`PickPlotDate()`](src/GanttCreator.AddIn/RibbonStateService.cs:925); overridden by `PickService` in [`PlotDatePickerTests.cs`](tests/GanttCreator.AddIn.Tests/PlotDatePickerTests.cs:467) | extracted → host: `Func<PlotDatePickerRequest, DateOnly?>` method group. A method-group delegate bound to `this` dispatches virtually at call time, so the override still fires |
| [`Today()`](src/GanttCreator.AddIn/RibbonStateService.State.cs:594) | `internal virtual`, called once in [`PickPlotDate()`](src/GanttCreator.AddIn/RibbonStateService.cs:910) as the no-effective-date fallback; overridden at [`PlotDatePickerTests.cs`](tests/GanttCreator.AddIn.Tests/PlotDatePickerTests.cs:473) | extracted → host: `Func<DateOnly>` method group, same virtual-dispatch rule |
| [`PlotRangeProjection.TryAcceptExplicitStart()`](src/GanttCreator.AddIn/PlotRangeProjection.cs:177) / `TryAcceptExplicitFinish` | Static, pure, takes a [`RibbonState`](src/GanttCreator.AddIn/RibbonState.cs:228) snapshot. The host wrappers exist only for the cluster | No callback: extracted type calls the static directly with `_getState()`. Host wrappers are deleted with the cluster |
| [`PlotRangeResolver.TryParsePlotDate()`](src/GanttCreator.AddIn/RibbonStateService.cs:976), [`GanttDateFormatting.FormatDdMMMyy()`](src/GanttCreator.AddIn/RibbonStateService.cs:989) | Static Core helpers | No callback; direct calls, verbatim |
| Scheduler / refresh trigger | None directly. Reached only through [`TryPersistPlotRange()`](src/GanttCreator.AddIn/RibbonStateService.State.cs:39) → [`RibbonSettingsPersistence.TryWriteSettings()`](src/GanttCreator.AddIn/RibbonSettingsPersistence.cs:133) | None. Do not add a scheduler callback |
| Ribbon-state publication | `_setState` commit + [`InvalidatePlotDateRow()`](src/GanttCreator.AddIn/RibbonStateService.State.cs:77) (three targeted [`InvalidateControl()`](src/GanttCreator.AddIn/RibbonStateService.State.cs:1866) calls). Never the blanket [`Invalidate()`](src/GanttCreator.AddIn/RibbonStateService.State.cs:1857) | Covered by the setter + invalidation callbacks above |

No other field is touched: no `_catalogueWriter`, no `_eventWiring`, no `_commandBoundary` access from the cluster. The two `CA1031` guards that protect this path stay exactly where they are — [`PresentWarning()`](src/GanttCreator.AddIn/RibbonStateService.cs:1064) on the host and [`TryWriteSettings()`](src/GanttCreator.AddIn/RibbonSettingsPersistence.cs:152) inside [`RibbonSettingsPersistence`](src/GanttCreator.AddIn/RibbonSettingsPersistence.cs:8). The date setters themselves contain no `try`/`catch`; extraction adds none and adds no suppression.

#### Extracted type (declarations)

New file [`src/GanttCreator.AddIn/RibbonPlotDates.cs`](src/GanttCreator.AddIn/RibbonPlotDates.cs:1), namespace `GanttCreator.AddIn`, following the [`RibbonPlotSettings`](src/GanttCreator.AddIn/RibbonPlotSettings.cs:7) / [`RibbonSettingsPersistence`](src/GanttCreator.AddIn/RibbonSettingsPersistence.cs:8) / [`RibbonPlotMeasurement`](src/GanttCreator.AddIn/RibbonPlotMeasurement.cs:40) shape: `internal sealed`, constructor-injected delegates, no captured mutable instance.

```csharp
internal enum PlotDateRow { Start, Finish }

internal sealed class RibbonPlotDates
{
    internal RibbonPlotDates(
        Func<RibbonState> getState,
        Action<RibbonState> setState,
        Func<bool> persistPlotRange,
        Action<string> presentWarning,
        Action<PlotDateRow> invalidatePlotDateRow,
        Func<PlotDatePickerRequest, DateOnly?> showPlotDatePicker,
        Func<DateOnly> today);

    internal void SetPlotStartAuto(bool pressed);
    internal void SetPlotFinishAuto(bool pressed);
    internal void PickPlotStartDate();
    internal void PickPlotFinishDate();
    internal void SetPlotStartDate(string dateText);
    internal void SetPlotFinishDate(string dateText);
    private void PickPlotDate(PlotDateRow row);
}
```

Direction is one-way: host → extracted calls (the six public methods above, through the facade), extracted → host callbacks only (the seven constructor delegates). The extracted type never references [`RibbonStateService`](src/GanttCreator.AddIn/RibbonStateService.cs:41).

Host wiring, in the [`RibbonStateService()`](src/GanttCreator.AddIn/RibbonStateService.cs:307) constructor beside the existing collaborators at [`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:329), as method groups — never lambdas capturing a value:

```csharp
_plotDates = new RibbonPlotDates(
    () => _state,
    state => _state = state,
    TryPersistPlotRange,
    PresentWarning,
    InvalidatePlotDateRow,
    ShowPlotDatePicker,
    Today);
```

Facade preserved on [`RibbonStateService`](src/GanttCreator.AddIn/RibbonStateService.cs:41) with identical signatures, each a one-line delegation: [`SetPlotStartAuto(bool)`](src/GanttCreator.AddIn/RibbonStateService.cs:689), [`SetPlotFinishAuto(bool)`](src/GanttCreator.AddIn/RibbonStateService.cs:791), [`SetPlotStartDate(string)`](src/GanttCreator.AddIn/RibbonStateService.cs:968), [`SetPlotFinishDate(string)`](src/GanttCreator.AddIn/RibbonStateService.cs:1164), [`PickPlotStartDate()`](src/GanttCreator.AddIn/RibbonStateService.cs:879), [`PickPlotFinishDate()`](src/GanttCreator.AddIn/RibbonStateService.cs:882), [`TogglePlotStartAuto()`](src/GanttCreator.AddIn/RibbonStateService.cs:772), [`TogglePlotFinishAuto()`](src/GanttCreator.AddIn/RibbonStateService.cs:865). [`ShowPlotDatePicker()`](src/GanttCreator.AddIn/RibbonStateService.cs:875) and [`Today()`](src/GanttCreator.AddIn/RibbonStateService.State.cs:594) stay on the host as the virtual seams. [`InvalidatePlotDateRow()`](src/GanttCreator.AddIn/RibbonStateService.State.cs:77) stays on the host. Deleted from the host: the five bodies, [`PickPlotDate()`](src/GanttCreator.AddIn/RibbonStateService.cs:897), and the two `TryAcceptExplicit*` wrappers.

Ordering preserved verbatim, because the bodies move unchanged apart from the mechanical renames `_state` → `_getState()` / `_setState(...)`, `PresentWarning` → `_presentWarning`, `TryPersistPlotRange()` → `_persistPlotRange()`, `InvalidatePlotDateRow(row)` → `_invalidatePlotDateRow(row)`, `ShowPlotDatePicker(request)` → `_showPlotDatePicker(request)`, `Today()` → `_today()`: parse → inversion check → state commit → persist → restore-on-refusal → invalidate. The picker path still commits through the extracted [`SetPlotStartDate(string)`](src/GanttCreator.AddIn/RibbonStateService.cs:968) / [`SetPlotFinishDate(string)`](src/GanttCreator.AddIn/RibbonStateService.cs:1164), so parse, inversion, persistence and scheduling remain one path.

STA/threading: unchanged. The extracted type is called only from ribbon callbacks on Excel's STA/main thread; [`PlotDatePickerForm.Show()`](src/GanttCreator.AddIn/RibbonStateService.cs:876) still runs modally on the calling thread through the delegate. No `Task.Run`, no async, no new thread anywhere in the design.

#### Steps

| Step | Change | Proof |
|---|---|---|
| 1 | Pin: run the AddIn date suites before any move — [`RibbonStatePlotTests`](tests/GanttCreator.AddIn.Tests/RibbonStatePlotTests.cs:20), [`PlotDatePickerTests`](tests/GanttCreator.AddIn.Tests/PlotDatePickerTests.cs:26) (its `PickService` overrides both virtual seams), [`PlotRangeWarningTests`](tests/GanttCreator.AddIn.Tests/PlotRangeWarningTests.cs:51), date facts in [`GanttRibbonChartTests`](tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:785) | All green at the pre-move count |
| 2 | Create [`RibbonPlotDates.cs`](src/GanttCreator.AddIn/RibbonPlotDates.cs:1) with the moved [`PlotDateRow`](src/GanttCreator.AddIn/RibbonStateService.State.cs:57) enum and the six bodies verbatim (mechanical renames only, listed above) | Compiles against the new constructor; host bodies still present and still called |
| 3 | Rewire the host: construct `_plotDates` with method groups, replace the six bodies + [`PickPlotDate()`](src/GanttCreator.AddIn/RibbonStateService.cs:897) + the two wrappers with facade delegations, delete the nested enum | Same suites; `PickService` facts prove virtual dispatch through the delegates |
| 4 | Guard/re-measure: [`scripts/verify-quick.ps1`](scripts/verify-quick.ps1:1); re-measure LOC/types | AddIn suite + architecture suite |

#### Blast radius

Production callers of the setters are only the ribbon callbacks in [`GanttRibbon.Callbacks.cs`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:372) — [`OnPlotStartAutoClick()`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:361), [`OnPlotFinishAutoClick()`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:387), [`OnPlotStartDateChange()`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:412), [`OnPlotFinishDateChange()`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:437), [`OnPlotStartCalendarClick()`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:2100), [`OnPlotFinishCalendarClick()`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:2123) — all through the unchanged facade, so zero caller edits. Test callers (71 hits across [`RibbonStatePlotTests`](tests/GanttCreator.AddIn.Tests/RibbonStatePlotTests.cs:38), [`PlotDatePickerTests`](tests/GanttCreator.AddIn.Tests/PlotDatePickerTests.cs:26), [`PlotRangeWarningTests`](tests/GanttCreator.AddIn.Tests/PlotRangeWarningTests.cs:51), [`GanttRibbonChartTests`](tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:785)) also go through the facade; the only test-surface risk is the two virtual overrides, pinned in step 1. Projects: AddIn only. Schema/public-API impact: none ([`RibbonStateService`](src/GanttCreator.AddIn/RibbonStateService.cs:41) is `internal`).

#### Risks

- Capturing a value instead of a method group for [`ShowPlotDatePicker()`](src/GanttCreator.AddIn/RibbonStateService.cs:875) / [`Today()`](src/GanttCreator.AddIn/RibbonStateService.State.cs:594) / [`PresentWarning()`](src/GanttCreator.AddIn/RibbonStateService.cs:1064) would silently break test overrides and [`SetWarningPresenter()`](src/GanttCreator.AddIn/RibbonStateService.cs:390). Mitigation: method groups only, as written above; step 1's `PickService` facts fail loudly if dispatch is lost.
- Persist-before-commit or commit-before-inversion reordering would change behaviour. Mitigation: bodies move verbatim; the rename list above is the only permitted edit.
- The enum move touches [`RibbonStateService.State.cs`](src/GanttCreator.AddIn/RibbonStateService.State.cs:57) references. Mitigation: verified above that all 18 [`PlotDateRow`](src/GanttCreator.AddIn/RibbonStateService.State.cs:57) hits are inside the two partial files.

#### Re-measure target

[`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:41): 1,464 LOC → <1,150 LOC. [`RibbonStateService.State.cs`](src/GanttCreator.AddIn/RibbonStateService.State.cs:9): 2,142 LOC → <2,135 LOC (enum only). Group: 3,604 LOC → <3,300 LOC. New [`RibbonPlotDates.cs`](src/GanttCreator.AddIn/RibbonPlotDates.cs:1): ~420 LOC, 2 types. Types/file: main 2 → 2, State 4 → 3 (enum leaves).

### C2 slice 2 — trace publication extraction: DESIGN-READY (trace block only)

#### Assessment of what remains in [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46) at 1,797 LOC

[`RunRefresh()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:324) is a ~826-line pipeline (Steps 1–13) with locals threaded through every step, early `return Refuse(...)` / `return RefuseAfterWrites(...)` exits, and `Stopwatch.GetTimestamp()` captures interleaved at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:326) and throughout. Extracting any pipeline phase from it would require threading that local set plus the refusal outcome plus the timestamp set — not a move, and explicitly not designed here. The tail helpers after [`RunRefresh()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:324) split into three groups:

| Block | Lines | Verdict |
|---|---|---|
| Trace publication: [`TraceRefreshSummary()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1181), [`TraceRefreshPhases()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1248), [`IdSample()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1272), [`TraceReconcileResult()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1302), [`ElapsedMs()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1328), [`TraceSceneWarnings()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1358) | ~241 incl. docs | DESIGN-READY: pure formatting over passed-in facts; no port calls, no mutation, no timestamp taken inside (only [`ElapsedMs()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1328) arithmetic on passed longs) |
| Refusal mapping: [`Refuse()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1669), [`OneLine()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1687), [`RefuseAfterWrites()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1725), both [`Describe()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1751) overloads | ~130 incl. docs | DEFER in this slice: slice 1 deliberately kept refusal mapping in the orchestrator; it is moveable later as its own step if a touching change needs it. Not bundled here (one concern per commit) |
| Validation reporting: [`ReportValidation()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1578), [`ResolveColumnIndex()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1656), [`_rowLevelIssueCodes`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1549), [`MergeDurationWarnings()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1497), [`ProjectTypeTexts()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1452), [`SettingHidesEveryColumn()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1410) | ~260 incl. docs | DEFER: [`ReportValidation()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1578) drives the mutating [`IRowWarningHighlighter`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1582) port, so extraction needs architecture classification work, not just a move. The static helpers are moveable but splitting them from their caller buys nothing this slice |

#### Extracted type (declarations)

New file [`src/GanttCreator.Office/GanttRefreshTracePublication.cs`](src/GanttCreator.Office/GanttRefreshTracePublication.cs:1), following [`GanttRefreshPreMutationWrites`](src/GanttCreator.Office/GanttRefreshPreMutationWrites.cs:7):

```csharp
internal sealed class GanttRefreshTracePublication
{
    internal GanttRefreshTracePublication(Action<string>? trace, bool useDeltaCache);

    internal void TraceRefreshSummary(
        List<OfficeShapeRequest> desired,
        ShapeDeltaSnapshot? previousSnapshot,
        OutlineGroupOutcome outline,
        int rowHeightsWritten,
        int gridRowCount);
    internal void TraceRefreshPhases(
        ShapeReconcileOutcome reconcile,
        IReadOnlyDictionary<string, string> settings,
        PhaseTimings timings);
    internal void TraceReconcileResult(
        ShapeReconcileOutcome reconcile,
        int desiredCount,
        RefreshTimings timings);
    internal void TraceSceneWarnings(IReadOnlyList<SceneWarning> warnings);
}
```

Constructor facts are both immutable for the orchestrator's life: [`_trace`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:191) is `readonly` from `options?.Trace`, and [`_useDeltaCache`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:163) is `readonly` from `options?.UseDeltaCache ?? true` — capturing them by value at construction cannot go stale, unlike the mutable presenters in C3. The [`_splitterBandRoleSuffix`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:200) constant moves into the extracted type as a private const (its only use is [`TraceRefreshSummary()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1181)). [`IdSample()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1272) and [`ElapsedMs()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1328) move as private statics; [`ElapsedMs()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1328) has no other caller in the file. Each method keeps its verbatim `if (_trace is null) return;` guard and its exact format strings, invariant culture included.

Host changes: one field beside [`_preMutationWrites`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:69) — `private readonly GanttRefreshTracePublication _tracePublication = new(options?.Trace, options?.UseDeltaCache ?? true);` — and four call-site prefixes: [`TraceSceneWarnings()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:871), [`TraceRefreshSummary()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1014), [`TraceReconcileResult()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1040), [`TraceRefreshPhases()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1057). The host keeps its own [`TraceRefresh()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1333) for the remaining direct call sites in [`RunRefresh()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:324) and [`ReportValidation()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1643). [`IGanttRefreshOrchestrator`](src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:292) unchanged; pipeline order, short-circuits and every timestamp capture point in [`RunRefresh()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:324) unchanged.

#### Steps

| Step | Change | Proof |
|---|---|---|
| 1 | Pin: [`GanttRefreshOrchestratorTests`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:24) + [`GanttRefreshOrchestratorTests.Pipeline`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.Pipeline.cs:5) green (88/88 at slice 1) | Pre-move count recorded |
| 2 | Create [`GanttRefreshTracePublication.cs`](src/GanttCreator.Office/GanttRefreshTracePublication.cs:1) with the six members verbatim; rewire the four call sites; delete the old block | Same suites; trace-line assertions unchanged |
| 3 | Guard/re-measure: architecture suite ([`RefreshOrchestratorAuthorityTests`](tests/GanttCreator.Architecture.Tests/RefreshOrchestratorAuthorityTests.cs:36) restricts only factory/reconciler callers — the new type calls neither, so no registry change is expected; if the source-classification gate requires an entry for the new file, add it read-only in the same commit); [`scripts/verify-quick.ps1`](scripts/verify-quick.ps1:1) | Architecture + contract suites |

#### Blast radius

One production construction site pattern (field initializer, mirroring [`_preMutationWrites`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:69)); four private call sites; zero caller edits outside [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46). No test references the four method names (verified by search). Projects: Office only. Schema/public-API impact: none.

#### Risks

- Format-string drift would change log lines that tests assert. Mitigation: verbatim move; step 1 pin.
- A new Office source file may trip the every-file-classified architecture gate. Mitigation: step 3 names the same-commit read-only registration if required; the type performs no mutation shape (it invokes only the trace `Action` and the static [`ShapeDeltaCache.Signature()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1205) read).

#### Re-measure target

[`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46): 1,797 LOC / 1 type → <1,600 LOC / 1 type (expected ~1,560). New [`GanttRefreshTracePublication.cs`](src/GanttCreator.Office/GanttRefreshTracePublication.cs:1): ~250 LOC, 1 type.

### Live gate — [`scripts/verify-office.ps1`](scripts/verify-office.ps1:1) prerequisites (read, not run)

What it needs, precisely:

- **Shell and build:** PowerShell 7 (`#requires -Version 7` at [`verify-office.ps1`](scripts/verify-office.ps1:1)); a prior restore, because the build step is `dotnet build --no-restore -warnaserror` at [`verify-office.ps1`](scripts/verify-office.ps1:483); discovery via `dotnet test --list-tests` at [`verify-office.ps1`](scripts/verify-office.ps1:491), failing closed with exit 6 when no tests list at [`verify-office.ps1`](scripts/verify-office.ps1:519).
- **Office install:** a real Microsoft 365 x64 install, proven by the ClickToRun registry key at [`verify-office.ps1`](scripts/verify-office.ps1:425); absent key exits 2 at [`verify-office.ps1`](scripts/verify-office.ps1:433). The synopsis names the self-hosted runner host per [`ADR-0001`](docs/adr/0001-self-hosted-office-runner.md:6): this machine is that runner, and the gate is excluded from the routine gates by design.
- **Interactive session:** the tests launch real Excel/PowerPoint COM in-process (the fixture comment at [`verify-office.ps1`](scripts/verify-office.ps1:627)); COM Office automation requires an interactive logged-on desktop session. Nothing in the script creates or checks a session — a Session-0/service context will fail or hang inside the fixtures, not at a script guard.
- **Excel/PowerPoint instance state:** pre-existing user-owned `EXCEL`/`POWERPNT` processes are snapshotted at [`verify-office.ps1`](scripts/verify-office.ps1:465) and are never killed — the sweep kills only harness-owned processes proven by recorded PID **and** start time at [`verify-office.ps1`](scripts/verify-office.ps1:364), with parentage as fallback at [`verify-office.ps1`](scripts/verify-office.ps1:385). But "not killed" is not "unaffected": a user PowerPoint open during the run makes the zero-deck attach tests attach to the user's deck and fail (recorded in [`docs/STATUS.md`](docs/STATUS.md:1) R8.8 close-out), and a user Excel holding the packed XLL blocks the build's pack step — the preflight sweep at [`verify-office.ps1`](scripts/verify-office.ps1:454) clears only the previous run's recorded harness processes, never the user's.
- **Duration:** default deadline 900 s per shard at [`verify-office.ps1`](scripts/verify-office.ps1:100) (smoke subset 420 s at [`verify-office.ps1`](scripts/verify-office.ps1:196)), plus build and discovery time. Observed green runs measure ~741 s of test time (12 m 14 s) at [`verify-office.ps1`](scripts/verify-office.ps1:95); budget ~15–20 minutes end to end, and a timeout kills the owned test tree at [`verify-office.ps1`](scripts/verify-office.ps1:636).
- **Side effects:** creates/overwrites `scripts/_artifacts/office-evidence/` (owned-PID manifest, forced-kill log, archived `.trx` per verdict path at [`verify-office.ps1`](scripts/verify-office.ps1:204)) and `scripts/_artifacts/verify-office.txt`; deletes stale trx/manifest files before each shard; sets `GANTTCREATOR_OWNED_PIDS_PATH` / `GANTTCREATOR_FORCED_KILLS_PATH` for its child processes; launches and force-kills harness-owned Excel/PowerPoint processes (`taskkill /T /F` at [`verify-office.ps1`](scripts/verify-office.ps1:368)); the tests themselves seize the clipboard and open real workbooks. It never saves a user workbook and never kills a user-owned Office process.

**Verdict: unattended-safe — N** for a dev machine in active use. It is safe to run unattended only under all of: interactive logged-on session, no user `EXCEL.EXE`/`POWERPNT.EXE` running (or none holding the packed XLL / a deck the attach tests would find), machine otherwise idle for ~15–20 minutes, and no modal host dialog pending. Code mode instruction: do not fire it-and-forget during interactive work; run it as a deliberate idle-session gate (or `-Smoke` for the ~3.5-minute subset), and record `Not run` with that reason otherwise. This matches the standing record in [`docs/STATUS.md`](docs/STATUS.md:1): the live gate remains owed to a human host for Candidates 4, 5, 6 and 9.

### Continuation sequence

1. C3 date setters (above) — one `refactor:` commit, AddIn only, no live gate needed (host-free suites pin both virtual seams).
2. C2 slice 2 trace publication — one `refactor:` commit, Office only, contract + architecture suites; live gate not required for a formatting-only move, but the already-owed live gate for Candidates 4/5/6/9 remains owed regardless.
3. Re-measure both files and record before/after in [`docs/STATUS.md`](docs/STATUS.md:1) per [`AGENTS.md`](AGENTS.md:1).

Deferred explicitly: C2 refusal-mapping and validation-reporting extractions, and any [`RunRefresh()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:324) phase split — each needs its own touching change or classification decision, not a number-driven slice.

---

## Continuation verification

VERDICT: VERIFIED
SCOPE: Commits [`6fd2d6b8`](plans/file-health-refactor-design.md:1), [`1d03121f`](plans/file-health-refactor-design.md:1), and [`f72aba8b`](plans/file-health-refactor-design.md:1), checked against the continuation design above and the prior verification at [`plans/file-health-refactor-design.md`](plans/file-health-refactor-design.md:443). Targeted tests were re-run by this verifier. Full gates were not re-run. Live Office was not run.
COUNTS: 0 blockers, 0 high, 0 medium, 0 low

TOP RISK: No behaviour defect was found in either slice. Both moves are verbatim apart from the mechanical renames the design permits.

### C3 date setters — VERIFIED

Commit [`6fd2d6b8`](plans/file-health-refactor-design.md:1) touches three files only. The new file is [`RibbonPlotDates.cs`](src/GanttCreator.AddIn/RibbonPlotDates.cs:16). It holds two types: [`PlotDateRow`](src/GanttCreator.AddIn/RibbonPlotDates.cs:6) and [`RibbonPlotDates`](src/GanttCreator.AddIn/RibbonPlotDates.cs:16).

A normalised sequence comparison against parent [`8fa32134`](plans/file-health-refactor-design.md:1) matched all five moved bodies line for line, in order: [`SetPlotStartAuto()`](src/GanttCreator.AddIn/RibbonPlotDates.cs:61), [`SetPlotFinishAuto()`](src/GanttCreator.AddIn/RibbonPlotDates.cs:156), [`PickPlotDate()`](src/GanttCreator.AddIn/RibbonPlotDates.cs:244), [`SetPlotStartDate()`](src/GanttCreator.AddIn/RibbonPlotDates.cs:315), and [`SetPlotFinishDate()`](src/GanttCreator.AddIn/RibbonPlotDates.cs:378). The only differences are the permitted renames. State reads become [`_getState()`](src/GanttCreator.AddIn/RibbonPlotDates.cs:63). State commits become [`_setState()`](src/GanttCreator.AddIn/RibbonPlotDates.cs:66). The two host wrappers are inlined as the static calls the wrappers delegated to. Order is unchanged: parse, then inversion check, then commit, then persist, then restore on refusal, then invalidate.

Host wiring is at [`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:340). The seven callbacks are method groups, plus the two state accessors the design prescribes. No callback value is captured at construction. [`PresentWarning()`](src/GanttCreator.AddIn/RibbonStateService.cs:721) is passed as a method group. The presenter field is therefore read at call time, inside the host guard. [`ShowPlotDatePicker()`](src/GanttCreator.AddIn/RibbonStateService.cs:707) and [`Today()`](src/GanttCreator.AddIn/RibbonStateService.State.cs:584) stay virtual on the host. A method group bound to the host dispatches virtually at call time. The extracted code calls [`_showPlotDatePicker()`](src/GanttCreator.AddIn/RibbonPlotDates.cs:272) only at the picker site. It calls [`_today()`](src/GanttCreator.AddIn/RibbonPlotDates.cs:257) only in the no-effective-date fallback. Nothing is evaluated eagerly. Nothing is cached.

The [`CA1031`](src/GanttCreator.AddIn/RibbonStateService.cs:721) guard in [`PresentWarning()`](src/GanttCreator.AddIn/RibbonStateService.cs:721) is byte-identical to the parent. [`TryPersistPlotRange()`](src/GanttCreator.AddIn/RibbonStateService.State.cs:39) stays on the host and delegates to [`RibbonSettingsPersistence.TryWriteSettings()`](src/GanttCreator.AddIn/RibbonSettingsPersistence.cs:133). Scheduling stays inside that call. The extracted type schedules nothing itself. Facades are one-line delegations, for example [`SetPlotStartAuto()`](src/GanttCreator.AddIn/RibbonStateService.cs:681) and [`SetPlotFinishDate()`](src/GanttCreator.AddIn/RibbonStateService.cs:807).

Re-measured sizes match the claims. [`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:41) is 1,061 LOC, down from 1,463 LOC. Target under 1,150 LOC is met. [`RibbonStateService.State.cs`](src/GanttCreator.AddIn/RibbonStateService.State.cs:39) is 2,131 LOC, down from 2,141 LOC. The group is 3,192 LOC, down from 3,604 LOC. Target under 3,300 LOC is met. [`RibbonPlotDates.cs`](src/GanttCreator.AddIn/RibbonPlotDates.cs:1) is 424 LOC with 2 types.

### C2 slice 2 trace publication — VERIFIED

Commit [`1d03121f`](plans/file-health-refactor-design.md:1) touches three files only. The new file is [`GanttRefreshTracePublication.cs`](src/GanttCreator.Office/GanttRefreshTracePublication.cs:9). It holds one type.

A normalised sequence comparison against parent [`6fd2d6b8`](plans/file-health-refactor-design.md:1) matched all five braced bodies line for line, in order: [`TraceRefreshSummary()`](src/GanttCreator.Office/GanttRefreshTracePublication.cs:49), [`TraceRefreshPhases()`](src/GanttCreator.Office/GanttRefreshTracePublication.cs:115), [`IdSample()`](src/GanttCreator.Office/GanttRefreshTracePublication.cs:139), [`TraceReconcileResult()`](src/GanttCreator.Office/GanttRefreshTracePublication.cs:169), and [`TraceSceneWarnings()`](src/GanttCreator.Office/GanttRefreshTracePublication.cs:225). The only difference is visibility, from private to internal. [`ElapsedMs()`](src/GanttCreator.Office/GanttRefreshTracePublication.cs:195) is identical to the parent. [`TraceRefresh()`](src/GanttCreator.Office/GanttRefreshTracePublication.cs:200) is identical to the parent helper. The extracted file contains no [`Stopwatch.GetTimestamp()`](src/GanttCreator.Office/GanttRefreshTracePublication.cs:195) call. Timestamps are taken by the caller only. [`ElapsedMs()`](src/GanttCreator.Office/GanttRefreshTracePublication.cs:195) does arithmetic on passed values only.

The host change is one field at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:70), built from the immutable trace and delta-cache facts. Four call sites gain the [`_tracePublication`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:70) prefix: [`TraceSceneWarnings()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:869), [`TraceRefreshSummary()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1012), [`TraceReconcileResult()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1038), and [`TraceRefreshPhases()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1055). The diff has seven hunks. No hunk touches [`RunRefresh()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:322) phases beyond those four prefixes. No hunk touches refusal mapping. No hunk touches [`ReportValidation()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1338). [`IGanttRefreshOrchestrator`](src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:292) has no diff.

Re-measured size matches the claim. [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46) is 1,557 LOC, down from 1,797 LOC. Target under 1,600 LOC is met. [`GanttRefreshTracePublication.cs`](src/GanttCreator.Office/GanttRefreshTracePublication.cs:1) is 263 LOC with 1 type.

### Architecture registry edit

Commit [`1d03121f`](plans/file-health-refactor-design.md:1) adds five lines to [`ProtectionGuardFirstTests.cs`](tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:510). The edit adds one read-only classification entry for [`GanttRefreshTracePublication.cs`](src/GanttCreator.Office/GanttRefreshTracePublication.cs:9), with a reason comment. No assertion changed. No threshold changed. No test was deleted in any of the three commits. The other two commits touch no test file.

### Boundaries and hygiene

No new suppression was added in code. The only pragma line in the three-commit diff is an unchanged context line in [`PresentWarning()`](src/GanttCreator.AddIn/RibbonStateService.cs:721). No [`Thread.Sleep()`](src/GanttCreator.AddIn/RibbonPlotDates.cs:16) was added. No COM [`Task.Run()`](src/GanttCreator.AddIn/RibbonPlotDates.cs:16) was added. No catch-and-ignore was added. C3 touches the AddIn project only. C2 touches the Office project and one architecture test only. Core is untouched by both extractions. Namespaces are correct in both new files.

Commit messages use Conventional prefixes. Each commit carries the checklist line for sections G and I. One concern per commit holds. [`git status --short`](plans/file-health-refactor-design.md:1) was empty before tests and after tests. The tree is clean.

### Live gate disposition

Not run is correct. [`docs/STATUS.md`](docs/STATUS.md:1) records the live gate as owed to a human host, with the reason stated. No commit message claims a live run. The architect reading of [`verify-office.ps1`](scripts/verify-office.ps1:1) is accurate in substance. Spot-checks confirm the PowerShell 7 requirement at [`verify-office.ps1`](scripts/verify-office.ps1:1), the 900-second deadline at [`verify-office.ps1`](scripts/verify-office.ps1:100), the ClickToRun check at [`verify-office.ps1`](scripts/verify-office.ps1:425), the process snapshot at [`verify-office.ps1`](scripts/verify-office.ps1:465), the build step at [`verify-office.ps1`](scripts/verify-office.ps1:483), and the in-process Excel fixture note at [`verify-office.ps1`](scripts/verify-office.ps1:627).

### Gates run by this verifier

- AddIn filter RibbonState: 136 passed, 0 failed. Observed.
- Design suites [`RibbonStatePlotTests`](tests/GanttCreator.AddIn.Tests/RibbonStatePlotTests.cs:20), [`PlotDatePickerTests`](tests/GanttCreator.AddIn.Tests/PlotDatePickerTests.cs:26), and [`PlotRangeWarningTests`](tests/GanttCreator.AddIn.Tests/PlotRangeWarningTests.cs:51): 47 passed, 0 failed. Observed. The picker facts prove virtual dispatch through the delegates.
- Office contract filter GanttRefreshOrchestrator: 88 passed, 0 failed. Observed.
- Architecture full project: 185 passed, 0 failed. Observed.
- Full [`scripts/verify-quick.ps1`](scripts/verify-quick.ps1:1): Not run by this verifier. Targeted results did not contradict the claim.
- Full [`scripts/verify.ps1`](scripts/verify.ps1:1): Not run by this verifier. Same reason.
- Live [`scripts/verify-office.ps1`](scripts/verify-office.ps1:1): Not run. Correctly recorded as owed in [`docs/STATUS.md`](docs/STATUS.md:1).

NEXT: No code fix is owed for either slice. The live Office gate remains owed to a human host.

---

## Continuation 2 design (C2 refusal/validation + live-gate checklist)

Design only. No code changed by this section, and the live gate was not run. Bar carried over: structural moves only; a touching change is acceptable only where pinning tests lock current behaviour BEFORE the move and the change is mechanical (identical values, order, timestamps). [`AGENTS.md`](AGENTS.md:1) wins; [`00-ponytail`](docs/00-PONYTAIL.md:1) smallest-diff ladder after tracing the real flow; [`02-architecture`](docs/02-ARCHITECTURE.md:1) boundaries. Current state as read: [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46) at 1,557 LOC after slice 2, with [`GanttRefreshPreMutationWrites`](src/GanttCreator.Office/GanttRefreshPreMutationWrites.cs:7) (slice 1) and [`GanttRefreshTracePublication`](src/GanttCreator.Office/GanttRefreshTracePublication.cs:9) (slice 2) as the patterns to follow. The two extractions below are separate commits (one concern per commit, [`AGENTS.md`](AGENTS.md:1)); refusal mapping first (pure, smaller), validation reporting second.

### C2 slice 3 — refusal mapping extraction: DESIGN-READY (helpers only)

#### Inventory: where refusal mapping lives now

Slice 1 deliberately kept refusal mapping in [`RunRefresh()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:322). It has three parts, and only the first two move:

| Part | Location | Moves? |
|---|---|---|
| [`Refuse()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1429) — trace line `gantt.refresh refusal=<enum> message=<OneLine>` then [`GanttRefreshOutcome.Refused()`](src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:241) with zero counts | [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1429) | Yes |
| [`RefuseAfterWrites()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1485) — same trace line, then [`GanttRefreshOutcome.Refused()`](src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:241) carrying issues + duration/shapes/styleKey counts | [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1485) | Yes |
| [`OneLine()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1447) + [`_maxTraceMessageLength`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1461) (160) — flatten line endings, trim, truncate with `...`, whitespace → `none` | [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1447) | Yes (private static + const move with the type) |
| Both [`Describe()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1511) overloads — [`ConfigReadRefusalReason`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1511) → remedy message (8 arms + default), [`GanttTableReadRefusalReason`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1544) → message (4 arms + default) | [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1511) | Yes (become `internal static`) |
| Caller-side enum/message selection: read-refusal ternary at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:340), protection ternary at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:424), literal messages, `request.Message!` at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:833), `"The chart could not be composed: " + scene.Refusal` at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:851), translated-count concat at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:877) | [`RunRefresh()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:322) body | No — stays; only the [`Describe()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1511) call prefix changes |
| Inline [`GanttRefreshOutcome.Refused()`](src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:241) constructions that bypass the helpers: [`BlockingValidationErrors`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:637) at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:637), [`PartialReconciliation`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1119) / [`ReconciliationRefused`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1129) at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1118) | [`RunRefresh()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:322) body | No — explicitly excluded (see Risks) |
| Pre-refusal trace invokes that precede a helper call: `gantt.refresh config refused=` at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:363), blocked-validation lines at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:634), `gantt.refresh measurement failed` at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:787), empty-measurement line at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:811) | [`RunRefresh()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:322) body | No — stays; ordering before the refusal trace line is preserved because the call sites do not move |

Call-site census (all inside [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46), verified by search — the helpers are `private`, so there are no external callers): [`Refuse()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1429) at 14 sites (lines 341, 342, 364, 424, 450, 471, 496, 497, 527, 528, 564, 606, 671, 678), [`RefuseAfterWrites()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1485) at 6 sites (lines 684, 747, 790, 831, 849, 875), [`Describe()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1511) at 7 sites (lines 341, 342, 364, 496, 497, 527, 528). No site passes `shapesWritten` non-zero; the StyleKey site at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:684) is the only one passing `styleKeyCellsWritten`. The parameter is kept verbatim regardless — dropping it would be a signature change for zero benefit.

Inputs/outputs: inputs are the refusal enum, the already-computed message string, and (after-writes only) the issues list plus the three counts — all caller locals passed by value/reference exactly as today. Outputs are the [`GanttRefreshOutcome`](src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:129) and one trace line via [`_trace`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:192). No timestamp is taken inside any helper (verified: no [`Stopwatch.GetTimestamp()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:324) in lines 1429–1556), no port is called, nothing mutates. [`_trace`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:192) is `readonly` from `options?.Trace`, so capturing it by value at construction cannot go stale — the same fact slice 2 relied on for [`GanttRefreshTracePublication`](src/GanttCreator.Office/GanttRefreshTracePublication.cs:17).

#### Extracted type (declarations)

New file [`src/GanttCreator.Office/GanttRefreshRefusals.cs`](src/GanttCreator.Office/GanttRefreshRefusals.cs:1), namespace `GanttCreator.Office`, `internal sealed`, following [`GanttRefreshTracePublication`](src/GanttCreator.Office/GanttRefreshTracePublication.cs:9):

```csharp
internal sealed class GanttRefreshRefusals
{
    private readonly Action<string>? _trace;
    private const int _maxTraceMessageLength = 160;

    internal GanttRefreshRefusals(Action<string>? trace);

    internal GanttRefreshOutcome Refuse(GanttRefreshRefusal refusal, string message);
    internal GanttRefreshOutcome RefuseAfterWrites(
        GanttRefreshRefusal refusal,
        string message,
        IReadOnlyList<GanttValidationIssue> issues,
        int durationCellsWritten,
        int shapesWritten = 0,
        int styleKeyCellsWritten = 0);
    internal static string Describe(ConfigReadRefusalReason refusal);
    internal static string Describe(GanttTableReadRefusalReason refusal);
    private static string OneLine(string? message);
}
```

Verbatim-move feasibility: full. Bodies move unchanged; the only edits are visibility (`private` → `internal` on the four public-to-host members), `_trace` becoming the constructor field (same name, same semantics), and call-site prefixes. The named-argument construction inside [`GanttRefreshOutcome.Refused()`](src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:241) (whose parameter order reverses the record's, per the warning at [`IGanttRefreshOrchestrator.cs`](src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:248)) moves byte-for-byte — code mode must not "tidy" it.

Host changes: one field beside [`_tracePublication`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:70) — `private readonly GanttRefreshRefusals _refusals = new(options?.Trace);` — 14 [`Refuse()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1429) prefixes, 6 [`RefuseAfterWrites()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1485) prefixes, 7 [`Describe()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1511) prefixes (`GanttRefreshRefusals.Describe(...)`). The host [`_trace`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:192) field and [`TraceRefresh()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1155) helper stay (direct invokes at lines 363, 634, 643, 787, 811 and the title line at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:979) still use them). [`IGanttRefreshOrchestrator`](src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:292) unchanged. Classification: add one read-only entry for the new file in [`ProtectionGuardFirstTests`](tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:510) beside the slice-2 entry, reason: pure outcome construction plus trace invoke, no COM proxy, no mutation shape, no timestamp. [`RefreshOrchestratorAuthorityTests`](tests/GanttCreator.Architecture.Tests/RefreshOrchestratorAuthorityTests.cs:36) restricts only reconciler/factory callers — the new type calls neither, so no registry change there.

#### Pinning tests — existing (88) coverage of refusal paths

Already pinned, no new test needed:

- [`A_refusal_at_any_preflight_step_mutates_no_shape`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.Pipeline.cs:736) — 10-case theory (table, config, protection, duration, outline, rowheight, measure, factory, columns, identity) pinning the refusal enum per step and zero shape calls.
- [`Every_refusal_carries_a_message`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.Pipeline.cs:898) and [`The_application_state_is_restored_on_a_refusal_too`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.Pipeline.cs:1028).
- After-writes counts: [`SceneRequestRefused`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.Pipeline.cs:559) with `DurationCellsWritten == 3` at [`GanttRefreshOrchestratorTests.Pipeline.cs`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.Pipeline.cs:560); `LeftPartiallyApplied` on counts at [`GanttRefreshOrchestratorTests.Pipeline.cs`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.Pipeline.cs:600); [`StyleKeyWriteRefused`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.Pipeline.cs:1415) with duration count at [`GanttRefreshOrchestratorTests.Pipeline.cs`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.Pipeline.cs:1416).
- After-writes trace line: measurement-refusal test at [`GanttRefreshOrchestratorTests.Pipeline.cs`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.Pipeline.cs:779) asserts a trace line containing `refusal=MeasurementRefused`.
- Plain-refusal zero counts: [`A_refused_highlight_update_stops_the_refresh_before_any_shape_is_touched`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:247) asserts `DurationCellsWritten == 0` and `ShapesWritten == 0` at [`GanttRefreshOrchestratorTests.cs`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:259).
- One [`Describe()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1511) arm: [`A_1904_workbook_is_refused_with_the_date_system_named`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.Pipeline.cs:1345) asserts the message contains `1904`.
- Re-read refusal mapping: [`TableMissing`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.Pipeline.cs:1112) after identity repair and [`NoActiveWorkbook`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.Pipeline.cs:1229) after type normalisation.

#### Pinning tests — new, required BEFORE the move (code mode adds first, green pre-move, unchanged post-move)

Two test-only fake seams are needed because the current fakes hardcode the injected values: the config fake always refuses with [`ConfigSheetMissing`](tests/GanttCreator.Office.ContractTests/RefreshFakes.cs:720), and the factory fake always refuses with message `"injected"` at [`RefreshFakes.cs`](tests/GanttCreator.Office.ContractTests/RefreshFakes.cs:1069). Code mode adds settable properties defaulting to today's hardcoded values (existing tests unaffected), then:

| # | New test | Pins |
|---|---|---|
| R1 | Theory over every [`ConfigReadRefusalReason`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1511) arm + a cast-unknown default, via the new fake property: assert [`GanttRefreshRefusal.ConfigurationUnreadable`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:364) and the remedy substring per arm (`no active workbook`, `Run Fix to rebuild`, `missing a catalogue table`, `have been edited`, `wrong number of catalogue rows`, `does not match this version`, `earlier version`, `not valid. Run Fix`, `not in the required format`, default `could not be read from the hidden configuration sheet`) | All 9 [`Describe(ConfigReadRefusalReason)`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1511) arms — currently only the enum is pinned (at [`GanttRefreshOrchestratorTests.cs`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:69)), no message text |
| R2 | Theory over every [`GanttTableReadRefusalReason`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1544) arm + cast-unknown default, via the existing [`FirstReadRefusal`](tests/GanttCreator.Office.ContractTests/RefreshFakes.cs:66) fake property: assert refusal enum (`NoActiveWorkbook` vs `TableMissing`) and message substring per arm (`columns do not match`, `could not be read` default; `1904` arm already pinned) | All 5 [`Describe(GanttTableReadRefusalReason)`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1544) arms |
| R3 | [`OneLine()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1447) via the new factory-message fake property: (a) 200-char message → trace line carries first 160 chars + `...`; (b) message with embedded newline → no trace entry contains a newline, flattened text present; (c) whitespace-only message → trace carries `message=none` while `outcome.Message` stays verbatim | Truncation bound, flattening, `none` fallback — currently unpinned |
| R4 | Plain-refusal trace exactness: first-read [`TableMissing`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.Pipeline.cs:1112) with trace capture → trace contains the exact line `gantt.refresh refusal=TableMissing message=The Gantt table was not found on the active sheet.` | [`Refuse()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1429) trace format (only the after-writes variant is pinned today) |

#### Steps

| Step | Change | Proof |
|---|---|---|
| 1 | Add fake seams + R1–R4 pinning tests; run Office contract filter | New tests green pre-move; 88 existing still green |
| 2 | Create [`GanttRefreshRefusals.cs`](src/GanttCreator.Office/GanttRefreshRefusals.cs:1) with the five members verbatim; add host field; prefix 27 call sites; delete old block | Same suites incl. R1–R4 unchanged |
| 3 | Classification entry in [`ProtectionGuardFirstTests`](tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:510) (same commit); architecture suite; [`scripts/verify-quick.ps1`](scripts/verify-quick.ps1:1) | Architecture + contract suites |

#### Blast radius

One new production file, one host field, 27 mechanical call-site prefixes, zero callers outside [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46). Projects: Office + Office.ContractTests (fakes/tests) + Architecture.Tests (one classification line). Schema/public-API impact: none.

#### Risks

- Routing the three inline [`GanttRefreshOutcome.Refused()`](src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:241) sites through the helpers would ADD a `gantt.refresh refusal=` trace line they do not emit today (they emit blocked-validation/result lines instead) — a behaviour change, not a move. Excluded above; unifying them is a separate decision.
- Reordering trace-before-construction inside [`Refuse()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1429) would change nothing observable today (construction cannot throw observably), but verbatim order is still required — it is the order R4 pins.
- Argument-order swap in [`GanttRefreshOutcome.Refused()`](src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:241) (record order reverses parameter order, [`IGanttRefreshOrchestrator.cs`](src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:248)) — mitigated by byte-for-byte body move plus the existing count pins.

#### Re-measure target

Refusal block is lines 1429–1556 (~128 LOC incl. docs). [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46): 1,557 → <1,450 LOC (expected ~1,430). New [`GanttRefreshRefusals.cs`](src/GanttCreator.Office/GanttRefreshRefusals.cs:1): ~140 LOC, 1 type.

### C2 slice 4 — validation reporting extraction: DESIGN-READY (classification done)

#### Classification of [`ReportValidation()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1338) — what mutates, what is read-only

[`ReportValidation()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1338) (lines 1338–1410) plus its two private helpers [`_rowLevelIssueCodes`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1309) (lines 1309–1314) and [`ResolveColumnIndex()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1416) (lines 1416–1427). The prior design deferred this as "mutating port, needs classification work". The classification, now done:

| Part | Kind | Evidence |
|---|---|---|
| Target projection: distinct ordered rows, per-row grouping, row-level check against [`_rowLevelIssueCodes`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1309), cell targets via [`ResolveColumnIndex()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1416) over the static [`GanttTableSchema.Default`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1418), unknown-field fallback to column 1 | Read-only (pure over passed-in issues) | Lines 1350–1382; no port call, no host read |
| Summary string: bounded to 12 issues + `+N more`, invariant culture | Read-only | Lines 1388–1401 |
| Trace line `gantt.validation issues=… targets=… […]` via [`TraceRefresh()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1155) | Read-only (trace sink only) | Lines 1403–1405 |
| Null-highlighter early return [`GanttValidationReportOutcome.Ok(0)`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1344) | Read-only | Lines 1342–1345 |
| [`_rowWarningHighlighter.ReconcileHighlights(targets, chart: chart)`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1409) | **The single mutating call** — delegated to the port | Line 1409; the only port call in the method |

The mutation is delegated, not direct: the implementation [`ExcelRowWarningHighlighter.ReconcileHighlights()`](src/GanttCreator.Office/ExcelRowWarningHighlighter.cs:358) is a registered mutating adapter (entry at [`ProtectionGuardFirstTests.cs`](tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:147)) that consults the protection guard itself, and the orchestrator has already consulted the guard at step 3 ([`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:414)) before the single call site at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:601). This is exactly the [`GanttRefreshPreMutationWrites`](src/GanttCreator.Office/GanttRefreshPreMutationWrites.cs:7) shape — a helper holding ports, classified read-only at [`ProtectionGuardFirstTests.cs`](tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:509) with the reason "every write is delegated to a registered mutating adapter, and the orchestrator consults the guard before calling it". The seam is therefore clean: constructor-injected [`IRowWarningHighlighter`](src/GanttCreator.Office/IRowWarningHighlighter.cs:41) (nullable, as today) + trace `Action`, both immutable `readonly` facts ([`_rowWarningHighlighter`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:135), [`_trace`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:192)). The extracted file contains no [`DataMutationPatterns`](tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:600) token (no `.Value2 =`, no `Sheets.Add(`, no `Shapes.AddShape(`, … — `ReconcileHighlights(` matches none), so the discovery rule in [`ProtectionGuardFirstTests`](tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:18) will not flag it as an unregistered mutator; it takes a read-only classification entry like its two predecessors. Explicitly NOT moved (separate helpers, separate callers, out of scope): [`MergeDurationWarnings()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1257), [`SortedMerge()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1266), [`ReadCurrentDurations()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1292), [`ProjectTypeTexts()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1212), [`SettingHidesEveryColumn()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1170), [`ThemedMetric()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1150).

#### Extracted type (declarations)

New file [`src/GanttCreator.Office/GanttRefreshValidationReporting.cs`](src/GanttCreator.Office/GanttRefreshValidationReporting.cs:1), namespace `GanttCreator.Office`, `internal sealed`:

```csharp
internal sealed class GanttRefreshValidationReporting
{
    private readonly IRowWarningHighlighter? _rowWarningHighlighter;
    private readonly Action<string>? _trace;
    private static readonly HashSet<string> _rowLevelIssueCodes = new(StringComparer.Ordinal)
    {
        GanttValidationCodes.IdMissingOrMalformed,
        GanttValidationCodes.DuplicateId,
        GanttValidationCodes.UnknownType,
    };

    internal GanttRefreshValidationReporting(IRowWarningHighlighter? rowWarningHighlighter, Action<string>? trace);

    internal GanttValidationReportOutcome ReportValidation(
        IReadOnlyList<GanttValidationIssue> issues,
        GanttChartRef? chart);
    private static int ResolveColumnIndex(string fieldName);
    private void TraceRefresh(string message) => _trace?.Invoke(message);
}
```

Host changes: one field beside [`_preMutationWrites`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:69) — `private readonly GanttRefreshValidationReporting _validationReporting = new(options?.RowWarningHighlighter, options?.Trace);` — and one call-site prefix at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:601), still inside the `EnterStage("refresh.validate")` block (stage scope stays in [`RunRefresh()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:322)). The host [`_rowWarningHighlighter`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:135) field is then deleted (its only uses were lines 1342 and 1409, both moving); construction reads `options?.RowWarningHighlighter` directly, mirroring [`_preMutationWrites`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:69). The caller-side refusal mapping at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:604) ([`ValidationNotesRefused`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:607)) stays in [`RunRefresh()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:322) — and after slice 3 it reads `_refusals.Refuse(...)`. The extracted type must call only [`ReconcileHighlights()`](src/GanttCreator.Office/IRowWarningHighlighter.cs:140) — never [`HighlightRow()`](src/GanttCreator.Office/IRowWarningHighlighter.cs:61), [`HighlightCell()`](src/GanttCreator.Office/IRowWarningHighlighter.cs:82) or [`ClearHighlight()`](src/GanttCreator.Office/IRowWarningHighlighter.cs:99) — verbatim. Classification: one read-only entry in [`ProtectionGuardFirstTests`](tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:509) beside [`GanttRefreshPreMutationWrites.cs`](src/GanttCreator.Office/GanttRefreshPreMutationWrites.cs:7), reason mirroring it (delegates the single write to the registered [`ExcelRowWarningHighlighter`](src/GanttCreator.Office/ExcelRowWarningHighlighter.cs:358); guard consulted by the orchestrator before the call).

#### Pinning tests — existing coverage

- Empty-issue clear: [`A_successful_refresh_reconciles_empty_highlights_to_clear_stale_indicators`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:175) — single reconciliation, empty target list.
- Cell target exactness: weekend-row test at [`GanttRefreshOrchestratorTests.cs`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:99) asserts the [`Duration`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:103) warning target `(Row 1, Duration column, Warning)` at [`GanttRefreshOrchestratorTests.cs`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:111).
- Blocked refresh highlights: [`A_blocked_refresh_with_no_chart_highlights_its_errors_and_renders_an_empty_chart`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:204) asserts a target with `Row == 1` at [`GanttRefreshOrchestratorTests.cs`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:220) (row only — column/severity unpinned, see V1).
- Refusal propagation: [`A_refused_highlight_update_stops_the_refresh_before_any_shape_is_touched`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:247) via [`WarningHighlightsRefused`](tests/GanttCreator.Office.ContractTests/RefreshFakes.cs:313).
- Null highlighter: [`A_refresh_with_no_reporter_wired_still_succeeds`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:274).

#### Pinning tests — new, required BEFORE the move

| # | New test | Pins |
|---|---|---|
| V1 | Row-level projection: empty-Id row (setup as at [`GanttRefreshOrchestratorTests.cs`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:210)) → exactly one target `(1, null, Error)` and no cell targets for that row | [`_rowLevelIssueCodes`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1309) row-fill branch + suppression of cell targets — today only `Row == 1` is asserted |
| V2 | Trace line: weekend row + trace capture → trace contains `gantt.validation issues=1 targets=1 [row=1 code=` + [`DurationNoWorkingDays`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:101) + ` sev=Warning field=Duration]` | Summary format — currently unpinned (no test references `gantt.validation`) |
| V3 | Bound: 13 weekend rows → trace contains `issues=13` and `+1 more` | `MaxLoggedIssues = 12` bound at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1388) |
| V4 | Chart passthrough: non-default chart context (pattern at [`GanttRefreshOrchestratorTests.cs`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:461)) → fake records the chart argument. Requires a test-only fake addition: [`FakeRowWarningHighlighter.ReconcileHighlights()`](tests/GanttCreator.Office.ContractTests/RefreshFakes.cs:1013) currently discards `chart` and `rowsToReconcile`; record `chart` in a new `LastHighlightChart` property (default behaviour unchanged) | `chart: chart` forwarding at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1409) — currently unpinned |

Known residual gap, accepted explicitly: the unknown-field fallback in [`ResolveColumnIndex()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1416) (returns −1 → column 1 at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1375)) is not reachable through validator-produced issues, whose `Field` values are schema names by construction. No integration pin is possible without inventing a new seam; the arm is three verbatim lines and the cell-target pin above covers the reachable projection path. Code mode must not add a seam solely to test it.

#### Steps

| Step | Change | Proof |
|---|---|---|
| 1 | Fake chart recording + V1–V4 pinning tests | New tests green pre-move; 88 existing still green |
| 2 | Create [`GanttRefreshValidationReporting.cs`](src/GanttCreator.Office/GanttRefreshValidationReporting.cs:1) verbatim; host field; one prefix; delete host field + old block | Same suites incl. V1–V4 unchanged |
| 3 | Read-only classification entry (same commit); architecture suite; [`scripts/verify-quick.ps1`](scripts/verify-quick.ps1:1) | Architecture + contract suites |

#### Blast radius

One new production file, one host field, one call-site prefix, one deleted host field. Single production caller at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:601) (verified by search). Projects: Office + Office.ContractTests + Architecture.Tests (one line). Schema/public-API impact: none.

#### Risks

- Capturing the highlighter by value is safe only because the field is `readonly` and never re-set after construction (unlike the mutable presenters in C3) — verified at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:135); there is no setter.
- Empty-issue pass-through must survive: the extracted method must still call [`ReconcileHighlights()`](src/GanttCreator.Office/IRowWarningHighlighter.cs:140) with an empty list (pinned by the existing clear test), and must still skip the trace line when the highlighter is null (early return precedes it).
- If the new file accidentally contains a [`DataMutationPatterns`](tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:600) token, the discovery rule flags it as an unregistered mutator and the architecture suite fails loudly — the desired failure mode, not a silent pass.

#### Re-measure target

Validation block is lines 1303–1427 (~123 LOC incl. docs). After slice 3 (~1,430) and slice 4: [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46) → <1,330 LOC (expected ~1,308). New [`GanttRefreshValidationReporting.cs`](src/GanttCreator.Office/GanttRefreshValidationReporting.cs:1): ~135 LOC, 1 type.

### [`RunRefresh()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:322) phase split — DEFER (confirmed)

Verdict: still DEFER. [`RunRefresh()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:322) (lines 322–1135) threads ~15 locals (`rows` reassigned at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:490) and [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:522), `validation` reassigned at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:579), `events` reassigned at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:692)) through 20 early refusal exits, with 11 [`Stopwatch.GetTimestamp()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:324) capture points (lines 324, 345, 367, 433, 456, 502, 534, 551, 646, 758, 816, 839, 882, 1023, 1036) feeding the 18-field [`PhaseTimings`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1058) assembled only on the success path. Extracting any middle phase requires a result/parameter object carrying those locals plus the refusal enum/message plus the timestamp set, and converts early `return Refuse(...)` exits into result returns the caller re-checks — a control-flow restructure, not mechanical threading with identical values/order/timestamps. The 88 existing tests pin outcomes and refusal enums but do not pin timestamp capture points (no timings line is emitted on refusal paths, and the success-path phases line is asserted only by substring at [`GanttRefreshOrchestratorTests.cs`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:584)), so current timestamp behaviour cannot be locked before the move to the standard this design requires. The only candidate block is the tail (steps 11–13, lines 841–1135), which returns the outcome directly, but it still needs the earlier timestamps passed in for [`RefreshTimings`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1041)/[`PhaseTimings`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1058) and contains the inline refusal mapping excluded above. Revisit condition: after slices 3–4 land (~1,308 LOC) and IF a full phases-line pinning test is added first; until then, no phase split.

### Live-gate prerequisite checklist — [`scripts/verify-office.ps1`](scripts/verify-office.ps1:1) (read, not run)

Code mode executes every automatable check below and runs the gate ONLY if all automatable checks pass AND no user `EXCEL`/`POWERPNT` process is running (check A4). Any failure: record `Not run` with the failing check as the reason, per [`AGENTS.md`](AGENTS.md:1). The script itself refuses on almost none of these — it snapshots user processes without refusing (line 465), sweeps only harness-owned leftovers (lines 452–459), and has no session check — so this checklist is deliberately stricter than the script.

| # | Prerequisite | Exact check (pwsh 7 unless stated) | Source in [`verify-office.ps1`](scripts/verify-office.ps1:1) | Class |
|---|---|---|---|---|
| A1 | PowerShell 7 present | `pwsh -NoProfile -Command '$PSVersionTable.PSVersion.Major'` → `>= 7` | `#requires -Version 7` at line 1 | Automatable-now |
| A2 | Microsoft 365 x64 ClickToRun installed | `(Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction Stop).Platform` → `x64` (absent key = script exit 2) | Lines 425–433 | Automatable-now |
| A3 | Restore state complete (script builds `--no-restore`) | `dotnet restore GanttCreator.slnx` → exit 0, run by code mode as part of this check | Build at line 483; discovery at line 491 | Automatable-now |
| A4 | **No user Office processes** | `@(Get-Process EXCEL,POWERPNT -ErrorAction SilentlyContinue).Count` → `0`. Hard gate: any hit = do not run | Script only snapshots at line 465; stricter checklist rule | Automatable-now |
| A5 | No harness leftovers holding the packed XLL | Owned-PID manifest `scripts/_artifacts/office-evidence/owned-office-pids.json` absent, or every recorded PID dead / start-time mismatched (parse JSON lines, `Get-Process -Id` per PID); A4 empty is the operative condition | Preflight sweep lines 452–459; manifest path line 441 | Automatable-now |
| A6 | Artifact paths gitignored | `git check-ignore -v scripts/_artifacts/office-evidence/office-check.trx scripts/_artifacts/verify-office.txt` → exit 0 for both ([`.gitignore`](.gitignore:470) `scripts/_artifacts/`, [`*.trx`](.gitignore:98)) | Evidence dir lines 181–185; trx archive line 215 | Automatable-now |
| A7 | Disk budget on the repo drive | `(Get-PSDrive C).Free` → `>= 2 GB` (checklist-imposed floor for build outputs + trx + evidence; the script imposes none) | Outputs under `scripts/_artifacts/` lines 181–185 | Automatable-now |
| A8 | Signal env vars unset in the launching shell | `$env:GANTTCREATOR_OWNED_PIDS_PATH` and `$env:GANTTCREATOR_FORCED_KILLS_PATH` both empty (script sets them at lines 471, 479) | Lines 471, 479 | Automatable-now |
| A9 | Interactive session, not Session 0 | `(Get-Process -Id $PID).SessionId -ne 0` and `[Environment]::UserInteractive` → `$true` (proves session type only; idle/unlocked is H1) | No script check exists; COM fixtures at line 627 | Automatable-now |
| A10 | Clipboard accessible | `Get-Clipboard -Raw` succeeds without error (content loss is H2) | Synopsis line 9 (requires clipboard) | Automatable-now |
| H1 | Idle, unlocked desktop for the full run; no modal dialog pending; machine undisturbed ~15–20 min | Human confirms: session unlocked, no dialog, no other work scheduled | Deadline 900 s at line 100 (smoke 420 s at line 196); observed 741 s test time at lines 95–96 | Needs-human-idle-session |
| H2 | Clipboard contents disposable | Human saves/copies anything needed before the run; tests seize the clipboard | Synopsis line 9 | Needs-human-idle-session |
| H3 | Harness-owned Office launch/kill accepted | Human accepts real Excel/PowerPoint processes launching and being force-killed on timeout (`taskkill /T /F`) | Lines 368, 636 | Needs-human-idle-session |
| H4 | Human present to observe a hang or host modal | Human stays available; a wedged host surfaces inside fixtures, not at a script guard | PowerPoint lump risk recorded at lines 72–99 | Needs-human-idle-session |

Summary: 10 automatable-now checks (A1–A10), 4 needs-human-idle-session items (H1–H4). Side effects to state in the handoff when run: creates/overwrites `scripts/_artifacts/office-evidence/` and `scripts/_artifacts/verify-office.txt` (lines 181–185, both gitignored per A6), deletes stale trx/manifest files before each shard (line 592), sets the two env vars (lines 471, 479), launches and may force-kill harness-owned Office processes, and seizes the clipboard. Exit-code meanings for the verdict: 0 pass, 2 no Office install (line 433), 3 stray harness process killed (line 958), 4 per-teardown forced-exit ceiling (line 998), 5 unmeasured signal (lines 967, 975), 6 discovery/coverage proof failed (lines 521, 740, 745), 7 leaked application reference (line 986), 124 shard timeout (line 943). The `-Smoke` subset (420 s, line 196) is the fallback only if H1 cannot cover the full 900 s deadline — a human choice, recorded as such.

### Continuation 2 sequence

1. C2 slice 3 refusal mapping — pinning tests R1–R4 first (incl. two fake seams), then the verbatim move; one `refactor:` commit, Office + tests only.
2. C2 slice 4 validation reporting — pinning tests V1–V4 first (incl. one fake recording), then the verbatim move + read-only classification; one `refactor:` commit, Office + tests only.
3. Re-measure [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46) (target <1,330 LOC) and record before/after in [`docs/STATUS.md`](docs/STATUS.md:1) per [`AGENTS.md`](AGENTS.md:1).
4. Live gate: code mode runs A1–A10; runs [`scripts/verify-office.ps1`](scripts/verify-office.ps1:1) only if all pass, A4 is empty, and H1–H4 are satisfied by a human idle session. Neither slice requires the live gate (contract suites pin both moves), but the gate remains owed for Candidates 4, 5, 6 and 9 regardless.

Deferred explicitly: [`RunRefresh()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:322) phase split (verdict above); unifying the three inline [`GanttRefreshOutcome.Refused()`](src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:241) sites into the refusal helpers (would add trace lines — separate decision); the unknown-field arm of [`ResolveColumnIndex()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1416) (unreachable via validator issues, verbatim move only).

---

## Continuation 2 verification

VERDICT: Ship with fixes is not required for the code. Both slices are VERIFIED. The live gate FAIL is PRE-EXISTING-HARNESS, not refactor-caused. The gate remains owed.
SCOPE: Commits `2a665e1f`, `5b3e7a15`, `66d5e0fd`. The design at [`plans/file-health-refactor-design.md`](plans/file-health-refactor-design.md:786). Targeted tests re-run by this verifier. The live gate was not re-run.
COUNTS: 0 blockers, 0 high, 0 medium, 1 low (evidence note below).

TOP RISK: None in the moved code. The only open risk is the unproven live gate. It stays owed.

### Slice 3 — VERIFIED

- [`GanttRefreshRefusals.cs`](src/GanttCreator.Office/GanttRefreshRefusals.cs:1) holds [`Refuse()`](src/GanttCreator.Office/GanttRefreshRefusals.cs:20), [`RefuseAfterWrites()`](src/GanttCreator.Office/GanttRefreshRefusals.cs:45), [`OneLine()`](src/GanttCreator.Office/GanttRefreshRefusals.cs:70) and both [`Describe()`](src/GanttCreator.Office/GanttRefreshRefusals.cs:85) overloads.
- A normalised line compare against the parent block found no missing code line. Extra lines are only usings, namespace, class, constructor and fields.
- Call-site prefixes counted in [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:71): 14 [`Refuse()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:71), 6 [`RefuseAfterWrites()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:71), 7 [`Describe()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:71). Total 27. No other host line changed in the diff.
- The three inline [`GanttRefreshOutcome.Refused()`](src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:241) sites remain at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:631), [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1113) and [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1123). The diff does not touch them.
- No timestamp call and no port call exists in [`GanttRefreshRefusals.cs`](src/GanttCreator.Office/GanttRefreshRefusals.cs:1). Search found none.
- LOC re-measured: 1,557 before, 1,430 after. Target was under 1,450. Met.

### Slice 4 — VERIFIED

- [`GanttRefreshValidationReporting.cs`](src/GanttCreator.Office/GanttRefreshValidationReporting.cs:1) holds [`ReportValidation()`](src/GanttCreator.Office/GanttRefreshValidationReporting.cs:50) and [`ResolveColumnIndex()`](src/GanttCreator.Office/GanttRefreshValidationReporting.cs:130).
- A normalised line compare against the parent block found no missing code line. Extra lines are only usings, namespace, class, constructor, fields and the private [`TraceRefresh()`](src/GanttCreator.Office/GanttRefreshValidationReporting.cs:143) delegate the design specified.
- The sole mutating call is [`ReconcileHighlights()`](src/GanttCreator.Office/GanttRefreshValidationReporting.cs:124). It is delegated unchanged. No [`HighlightRow()`](src/GanttCreator.Office/IRowWarningHighlighter.cs:61), [`HighlightCell()`](src/GanttCreator.Office/IRowWarningHighlighter.cs:82) or [`ClearHighlight()`](src/GanttCreator.Office/IRowWarningHighlighter.cs:99) call exists in the new file.
- One call site exists at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:595). It stays inside the `refresh.validate` stage block. The host `_rowWarningHighlighter` field is deleted. Count in the host is now zero.
- Guard order is unchanged. The protection query sits at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:412). The validation stage sits at [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:593). The guard is still consulted first.
- No timestamp call exists in [`GanttRefreshValidationReporting.cs`](src/GanttCreator.Office/GanttRefreshValidationReporting.cs:1).
- LOC re-measured: 1,430 before, 1,297 after. Target was under 1,330. Met.

### Pinning tests — VERIFIED

- R1 at [`GanttRefreshOrchestratorTests.cs`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:745) covers all 8 config arms plus a cast-unknown default. It asserts the refusal enum and the remedy text per arm.
- R2 at [`GanttRefreshOrchestratorTests.cs`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:767) covers all 4 table arms plus a cast-unknown default. It asserts enum and message per arm.
- R3 at [`GanttRefreshOrchestratorTests.cs`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:786) asserts 160-char truncation plus ellipsis. R3b at [`GanttRefreshOrchestratorTests.cs`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:805) asserts newline flattening. R3c at [`GanttRefreshOrchestratorTests.cs`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:825) asserts `message=none` in trace and verbatim message on the outcome.
- R4 at [`GanttRefreshOrchestratorTests.cs`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:845) asserts the exact plain-refusal trace line.
- V1 at [`GanttRefreshOrchestratorTests.cs`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:862) asserts exactly one target `(1, null, Error)`. It uses `Assert.Single` twice. A cell target would fail it.
- V2 at [`GanttRefreshOrchestratorTests.cs`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:884) asserts the full `gantt.validation` trace format.
- V3 at [`GanttRefreshOrchestratorTests.cs`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:919) uses 13 successive-weekend rows. It asserts `issues=13` and `+1 more` in trace and 13 validation issues on the outcome. It does not assert downstream success. The correction is sound. Identical-date rows refuse the scene build before the bound can be observed. The intent — the 12-issue bound — is unchanged.
- V4 at [`GanttRefreshOrchestratorTests.cs`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:961) asserts the chart object reaches the fake highlighter.
- Fake seams are test-only. [`ConfigRefusal`](tests/GanttCreator.Office.ContractTests/RefreshFakes.cs:720) defaults to `ConfigSheetMissing`. [`FactoryRefusalMessage`](tests/GanttCreator.Office.ContractTests/RefreshFakes.cs:1069) defaults to `"injected"`. [`LastHighlightChart`](tests/GanttCreator.Office.ContractTests/RefreshFakes.cs:1013) only records. No production file changed for the tests.
- Mutation reasoning: a changed message arm fails R1 or R2. A changed truncation bound fails R3a. A dropped trace line fails R4 or V2. A changed bound fails V3. A dropped chart argument fails V4. A cell target for a row-level error fails V1. The pins would have caught a behaviour change in either move.

### Registry and hygiene — VERIFIED

- [`ProtectionGuardFirstTests.cs`](tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:515) gained one read-only entry per slice, same-commit. Each entry states no COM proxy, no timestamp, no mutation. No entry was removed or weakened.
- Test diffs remove no [`Fact`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:785), no [`Theory`](tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:733) and no assertion. The only removed test lines are the two hardcoded fake values the new seams replace.
- No new suppression, no catch-and-ignore, no `Thread.Sleep` and no `Task.Run` around COM appears in either slice diff. Search of both commits found none.
- [`docs/STATUS.md`](docs/STATUS.md:1) records the live result as FAIL. It does not record a pass. Slice counts and LOC in STATUS match the re-measurement above. The [`RunRefresh()`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:322) phase-split deferral is restated.

### Live-gate adjudication — PRE-EXISTING-HARNESS

- Shard 0 is the whole gate. [`verify-office.ps1`](scripts/verify-office.ps1:47) defaults to 1 shard. The preserved log at [`scripts/_artifacts/verify-office.txt`](scripts/_artifacts/verify-office.txt:1) states 1 shard, 44 classes, 137 tests, deadline 900 s. Shard partition logic sits at [`verify-office.ps1`](scripts/verify-office.ps1:565). With one shard, shard 0 holds every class.
- The 900 s failure mode is documented and pre-existing. The comment at [`verify-office.ps1`](scripts/verify-office.ps1:72) records the 2026-12-06 raise to 900 s. It names PowerPoint host lumps of about 61 s. It records two timeouts at 780 s with no trx. That predates both C2 slices.
- The suite grew under the same deadline. The comment at [`verify-office.ps1`](scripts/verify-office.ps1:73) records a 113-body set at 761.7 s. The gate now discovers 137 tests. About 24 more bodies at the recorded per-body cost exceed 900 s with no refactor effect needed.
- The preserved forced-kill log holds 88 teardown records for the timed-out run. No single hang is identified. The pattern matches cumulative fixture cost, as the 2026-12-06 note describes.
- The C2 extractions cannot plausibly cause a shard timeout. Both moves are verbatim. [`GanttRefreshRefusals.cs`](src/GanttCreator.Office/GanttRefreshRefusals.cs:1) is pure outcome construction plus one trace invoke. [`GanttRefreshValidationReporting.cs`](src/GanttCreator.Office/GanttRefreshValidationReporting.cs:1) delegates one call unchanged. The only added live cost is two object allocations at orchestrator construction. No loop, retry, sleep or COM path changed.
- The retry clipboard failure is not refactor-caused. [`ShapeOwnershipRepairIntegrationTests.cs`](tests/GanttCreator.Office.IntegrationTests/ShapeOwnershipRepairIntegrationTests.cs:97) calls `Paste()` after `Copy()`. That class references neither extracted type. Search found zero references. `0x800A03EC` is a generic COM failure. The suite seizes the clipboard by design. This matches a flaky Office signature. It is implementer-reported only. No trx exists to corroborate it, because the shard was killed.
- Two attempts were correct. [`AGENTS.md`](AGENTS.md:1) allows one recorded retry for a documented flaky Office operation. The implementer ran two attempts and stopped. No third run occurred.
- Evidence note (P3, nice-to-have): the first attempt artifact was overwritten by the second. [`verify-office.ps1`](scripts/verify-office.ps1:596) deletes shard logs at shard start. The preserved log is the second attempt, started 10:21:06 UTC. It corroborates the second timeout. The first attempt rests on the STATUS record and the commit timeline only.
- Artifacts are gitignored and uncommitted. [`git status`](plans/file-health-refactor-design.md:786) is clean apart from this appended section. No `EXCEL` or `POWERPNT` process was running when this verifier checked. Both `tasklist` queries returned no tasks.
- `status-newline.md` is not repo junk. It is not in the repository. `git status --short` shows nothing for it. The editor path points outside the repo. The tree-clean claim holds.

### Gates run by this verifier

- Orchestrator targeted suite: 111 passed, 0 failed. Observed directly.
- [`ProtectionGuardFirstTests`](tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:18): 18 passed, 0 failed. Observed directly.
- Full architecture suite: 185 passed, 0 failed. Observed directly.
- [`scripts/verify-quick.ps1`](scripts/verify-quick.ps1:1): Not run. Targeted results did not contradict the claim.
- [`scripts/verify.ps1`](scripts/verify.ps1:1): Not run. Same reason.
- [`scripts/verify-office.ps1`](scripts/verify-office.ps1:1): Not run. Per instructions. The FAIL stands as recorded.

QUESTIONS
- None. No contract question blocks either slice.

NEXT: No code fix is owed for slice 3 or slice 4. A human host owes the live gate. The gate needs a fresh measurement before any deadline change, per [`verify-office.ps1`](scripts/verify-office.ps1:98).
