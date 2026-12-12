# File-health refactor survey — `src/**/*.cs`

Survey only. No code was changed. No behaviour change is proposed bundled with any move below.

## Method and honesty about tools

- Skills followed: [`improve-codebase-architecture`](https://example.invalid/skill) procedure adapted to C# (measure → nominate → read → rank by `signals × pain ÷ effort`), routed via [`gantt-creator-contract`](.roo/skills/gantt-creator-contract/SKILL.md:1), with [`00-ponytail`](docs/00-PONYTAIL.md:1) (smallest diff, understand first) and [`02-architecture`](docs/02-ARCHITECTURE.md:1) boundaries. [`AGENTS.md`](AGENTS.md:1) wins; [`docs/REPO-MAP.md`](docs/REPO-MAP.md:1) was read for project boundaries.
- **No shell/execute tool is available in this mode.** Therefore git churn, co-change, `wc -l` over all files, and test runs are **`Not run`** (see Limitations). Numbers below are only numbers actually observed via `list_files`, `search_files`, and `read_file` in this session. Nothing is claimed from a command that did not run.
- Counting method (types/file): regex `(class|record|struct|interface|enum)\s+[A-Z]\w*` over `*.cs`, per project, via `search_files`. Nested types counted separately (stated per file). Delegates are **not** counted as types except where noted for [`ExportPngCommand.cs`](src/GanttCreator.AddIn/ExportPngCommand.cs:17). Partial declarations counted once per file part; partial *groups* are also totalled as one type.
- LOC: exact total line count reported by `read_file` header (`Showing lines 1-N of X total lines`) for every suspect read. Files not read have no LOC claim.
- Fan-in: approximate, by `search_files` for the main type name across `src/**/*.cs`, counting distinct referencing files observed in output (doc-comment references included where visible; stated as approximate). Fan-out: ports/types named in the file's constructor/dependencies as read.
- Baseline tests: **Not run** — no shell tool; per skill §1 a red baseline would stop the work, and no baseline was observed either way. Re-measure with `pwsh -NoProfile -File scripts/verify-quick.ps1` before any refactor PR (see [`docs/REPO-MAP.md`](docs/REPO-MAP.md:1) gates).

### Limitations (explicit)

| Measurement requested | Status |
|---|---|
| Per-file LOC + types/file for **all** `src/**/*.cs` | Partial: types via search (Core/Office searches truncated at 300 results — stated where used); LOC exact only for files read (suspects + partial groups) |
| Median/mean LOC and types/file over all files | **Not run** — requires shell aggregation; not fabricated here |
| Hotspots (commits × LOC, last 12 months) | **Not run** — no `git` tool |
| Co-change pairs (≥5 commits, ≥50%) | **Not run** — no `git` tool; no co-change claim is made |
| Fan-out/fan-in per file | Approximate for top candidates only, method above |
| Tests / build | **Not run** |

## Distribution (observed, not extrapolated)

Project file inventories from `list_files` (`.cs` only, generated `.g.cs`/`Designer.cs` noted separately):

| Project | `.cs` files (from listing) | Type declarations observed | Notes |
|---|---:|---:|---|
| [`src/GanttCreator.Core/`](src/GanttCreator.Core/GanttCatalogues.cs:1) | ~165 (89 top-level + ConfigIntegrity 3 + Export 5 + Logging 4 + Operations 2 + Paste 8 + Scene 54) | ≥300 (search truncated at 300) | Dominant pattern: 1 builder/planner + its request/result/refusal/outcome records in one file |
| [`src/GanttCreator.Office/`](src/GanttCreator.Office/ExcelShapeWriter.cs:1) | ~143 | ≥300 (search truncated at 300) | Dominant pattern: 1 port interface + refusal enum + outcome record per file |
| [`src/GanttCreator.AddIn/`](src/GanttCreator.AddIn/GanttRibbon.cs:1) | ~74 | 126 (search complete) | Mean ≈1.7 types/file; most files 1 type |
| [`src/GanttCreator.Raster/`](src/GanttCreator.Raster/SceneRasterRenderer.cs:1) | 21 | 29 (search complete) | Mean ≈1.4 types/file; most files 1 type |

Repo norm (grounding for "classes per file"): **1–2 types/file is the norm; 3–5 types/file is the established builder/port family pattern and is usually healthy; ≥8 types/file or >1,000 LOC in one file is the outlier zone.** The pain is therefore not "many files have 3 types" — it is a small set of god files and partial-class god types (below) plus a few tangled multi-responsibility files. Splitting every 3-type builder file would scatter deliberate families and is explicitly **not** recommended.

Counts from the complete AddIn/Raster searches: AddIn files with ≥3 types = 12 of ~74; Raster files with ≥3 types = 1 of 21 ([`PinnedFontSource.cs`](src/GanttCreator.Raster/PinnedFontSource.cs:203)). Core/Office ≥3-type counts are in the full table (§Full ranked table) — every such file found by search is listed there with a verdict.

## Largest files read (exact LOC from `read_file`)

| LOC | File | Types in file (nested counted) |
|---:|---|---|
| 2,522 | [`RibbonStateService.State.cs`](src/GanttCreator.AddIn/RibbonStateService.State.cs:9) | 4: [`RibbonStateService`](src/GanttCreator.AddIn/RibbonStateService.State.cs:9) (partial), [`PlotMeasurement`](src/GanttCreator.AddIn/RibbonStateService.State.cs:44), [`PlotDateRow`](src/GanttCreator.AddIn/RibbonStateService.State.cs:191), [`AddEntityFamily`](src/GanttCreator.AddIn/RibbonStateService.State.cs:1490) |
| 2,237 | [`GanttRibbon.Callbacks.cs`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:7) | 1: [`GanttRibbon`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:7) (partial) |
| 2,037 | [`ExcelConfigCatalogueWriter.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48) | 3: [`ExcelConfigCatalogueWriter`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48), [`CataloguePreservation`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:68), [`TableSnapshot`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:86) |
| 1,964 | [`SceneBuilder.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346) | 7: [`SceneWarningCodes`](src/GanttCreator.Core/Scene/SceneBuilder.cs:4), [`SceneBuilderRefusal`](src/GanttCreator.Core/Scene/SceneBuilder.cs:11), [`SceneBuildRequest`](src/GanttCreator.Core/Scene/SceneBuilder.cs:93), [`SceneBuildResult`](src/GanttCreator.Core/Scene/SceneBuilder.cs:314), [`SceneBuildOutcome`](src/GanttCreator.Core/Scene/SceneBuilder.cs:319), [`SceneBuilder`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346), [`ResolvedEventStyle`](src/GanttCreator.Core/Scene/SceneBuilder.cs:692) |
| 1,951 | [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46) | 3: [`GanttRefreshOrchestrator`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46), [`RefreshTimings`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1288), [`PhaseTimings`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1318) |
| 1,894 | [`ExcelGanttRowInserter.cs`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:14) | 2: [`ExcelGanttRowInserter`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:14), [`ParentDecision`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:1347) |
| 1,872 | [`ExcelWorkbookInitialiser.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:70) | 1: [`ExcelWorkbookInitialiser`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:70) |
| 1,727 | [`ThemeSettingsForm.Handlers.cs`](src/GanttCreator.AddIn/ThemeSettingsForm.Handlers.cs:5) | 4: [`ThemeSettingsForm`](src/GanttCreator.AddIn/ThemeSettingsForm.Handlers.cs:5) (partial), [`HatchPatternItem`](src/GanttCreator.AddIn/ThemeSettingsForm.Handlers.cs:371), [`LabelPositionItem`](src/GanttCreator.AddIn/ThemeSettingsForm.Handlers.cs:382), [`StrokeDashItem`](src/GanttCreator.AddIn/ThemeSettingsForm.Handlers.cs:393) |
| 1,700 | [`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:41) | 2: [`RibbonStateService`](src/GanttCreator.AddIn/RibbonStateService.cs:41) (partial), [`AcceptedChartFacts`](src/GanttCreator.AddIn/RibbonStateService.cs:96) |
| 1,668 | [`ThemeSettingsForm.cs`](src/GanttCreator.AddIn/ThemeSettingsForm.cs:59) | 3: [`CustomStyleState`](src/GanttCreator.AddIn/ThemeSettingsForm.cs:22), [`EntityStyleColours`](src/GanttCreator.AddIn/ThemeSettingsForm.cs:57), [`ThemeSettingsForm`](src/GanttCreator.AddIn/ThemeSettingsForm.cs:59) (partial) |
| 1,345 | [`GanttRowValidator.cs`](src/GanttCreator.Core/GanttRowValidator.cs:32) | 2: [`GanttRowValidator`](src/GanttCreator.Core/GanttRowValidator.cs:32), [`ValidatedRow`](src/GanttCreator.Core/GanttRowValidator.cs:148) |
| 1,322 | [`ExportPngCommand.cs`](src/GanttCreator.AddIn/ExportPngCommand.cs:360) | 8 (+3 delegates): [`IExportContinuation`](src/GanttCreator.AddIn/ExportPngCommand.cs:53), [`InlineContinuation`](src/GanttCreator.AddIn/ExportPngCommand.cs:61), [`HostMacroContinuation`](src/GanttCreator.AddIn/ExportPngCommand.cs:72), [`IExportProgressView`](src/GanttCreator.AddIn/ExportPngCommand.cs:87), [`ExportPngRefusal`](src/GanttCreator.AddIn/ExportPngCommand.cs:118), [`ExportPngOutcome`](src/GanttCreator.AddIn/ExportPngCommand.cs:190), [`ExportPngRequest`](src/GanttCreator.AddIn/ExportPngCommand.cs:308), [`ExportPngCommand`](src/GanttCreator.AddIn/ExportPngCommand.cs:360); delegates [`PngRender`](src/GanttCreator.AddIn/ExportPngCommand.cs:17), [`PngEncode`](src/GanttCreator.AddIn/ExportPngCommand.cs:25) |
| 1,228 | [`ExcelSceneBuildRequestFactory.cs`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:40) | 2: [`ExcelSceneBuildRequestFactory`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:40), [`EditableExportRequest`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:1204) |
| 1,101 | [`ActivityPasteParser.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:9) | ≥3: [`ActivityPasteParser`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:9), [`Candidate`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:1086), [`RoleMap`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:1093) |
| 1,019 | [`LabelPlanner.cs`](src/GanttCreator.Core/Scene/LabelPlanner.cs:218) | 7: [`LabelOccupant`](src/GanttCreator.Core/Scene/LabelPlanner.cs:27), [`LabelRequest`](src/GanttCreator.Core/Scene/LabelPlanner.cs:101), [`LabelMetrics`](src/GanttCreator.Core/Scene/LabelPlanner.cs:134), [`LabelPlanResult`](src/GanttCreator.Core/Scene/LabelPlanner.cs:157), [`LabelRefusal`](src/GanttCreator.Core/Scene/LabelPlanner.cs:167), [`LabelPlanCreationOutcome`](src/GanttCreator.Core/Scene/LabelPlanner.cs:197), [`LabelPlanner`](src/GanttCreator.Core/Scene/LabelPlanner.cs:218) |
| 986 | [`FrameBandsBuilder.cs`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:74) | 5: [`ITextWidthMeasurer`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:15), [`WidthOnlyMetrics`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:33), [`TextWidthMeasurer`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:54), [`FrameBandsBuilder`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:74), [`PlotSpanGeometry`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:829) |
| 982 | [`GanttRibbon.cs`](src/GanttCreator.AddIn/GanttRibbon.cs:21) | 1: [`GanttRibbon`](src/GanttCreator.AddIn/GanttRibbon.cs:21) (partial) |
| 965 | [`DelineatorBuilder.cs`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:134) | 10: [`DelineatorRequest`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:38), [`DelineatorResult`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:68), [`DelineatorRefusal`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:80), [`DelineatorCreationOutcome`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:107), [`DelineatorBuilder`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:134), [`DelineatorGroupRequest`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:690), [`DelineatorGroupResult`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:699), [`DelineatorGroupRefusal`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:706), [`DelineatorGroupCreationOutcome`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:742), [`DelineatorLayout`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:755) |
| 917 | [`ExcelPanelGridMeasurement.cs`](src/GanttCreator.Office/ExcelPanelGridMeasurement.cs:55) | 1: [`ExcelPanelGridMeasurement`](src/GanttCreator.Office/ExcelPanelGridMeasurement.cs:55) |
| 872 | [`ExcelRowWarningHighlighter.cs`](src/GanttCreator.Office/ExcelRowWarningHighlighter.cs:75) | 2: [`ExcelRowWarningHighlighter`](src/GanttCreator.Office/ExcelRowWarningHighlighter.cs:75), [`HighlightSetup`](src/GanttCreator.Office/ExcelRowWarningHighlighter.cs:813) |
| 771 | [`PowerPointTransferAdapter.cs`](src/GanttCreator.Office/PowerPointTransferAdapter.cs:38) | 1: [`PowerPointTransferAdapter`](src/GanttCreator.Office/PowerPointTransferAdapter.cs:38) |
| 755 | [`ExcelApplicationAdapter.cs`](src/GanttCreator.Office/ExcelApplicationAdapter.cs:26) | 6: [`ExcelApplicationAdapter`](src/GanttCreator.Office/ExcelApplicationAdapter.cs:26), [`WorkbookActivatedSubscription`](src/GanttCreator.Office/ExcelApplicationAdapter.cs:244), [`SheetActivateSubscription`](src/GanttCreator.Office/ExcelApplicationAdapter.cs:371), [`SheetChangeSubscription`](src/GanttCreator.Office/ExcelApplicationAdapter.cs:446), [`WorkbookStateSubscription`](src/GanttCreator.Office/ExcelApplicationAdapter.cs:530), [`InertSubscription`](src/GanttCreator.Office/ExcelApplicationAdapter.cs:730) |
| 721 | [`RibbonSnapshotFactory.cs`](src/GanttCreator.AddIn/RibbonSnapshotFactory.cs:56) | 8: [`SnapshotSources`](src/GanttCreator.AddIn/RibbonSnapshotFactory.cs:20), [`SnapshotProbeFacts`](src/GanttCreator.AddIn/RibbonSnapshotFactory.cs:39), [`RibbonSnapshotFactory`](src/GanttCreator.AddIn/RibbonSnapshotFactory.cs:56), [`DescriptionLabelContext`](src/GanttCreator.AddIn/RibbonSnapshotFactory.cs:674), [`DateLabelContext`](src/GanttCreator.AddIn/RibbonSnapshotFactory.cs:685), [`DateLabelPlacementContext`](src/GanttCreator.AddIn/RibbonSnapshotFactory.cs:696), [`CustomStyleContext`](src/GanttCreator.AddIn/RibbonSnapshotFactory.cs:707), [`RowActionContext`](src/GanttCreator.AddIn/RibbonSnapshotFactory.cs:717) |
| 703 | [`ExcelGanttTableReader.cs`](src/GanttCreator.Office/ExcelGanttTableReader.cs:48) | 1: [`ExcelGanttTableReader`](src/GanttCreator.Office/ExcelGanttTableReader.cs:48) |
| 658 | [`StagingLifecycle.cs`](src/GanttCreator.Office/StagingLifecycle.cs:291) | 7: [`StagingLifecycleRefusal`](src/GanttCreator.Office/StagingLifecycle.cs:9), [`StagingCopyResult`](src/GanttCreator.Office/StagingLifecycle.cs:82), [`StagingTransferResult`](src/GanttCreator.Office/StagingLifecycle.cs:109), [`StagingLifecycleOutcome`](src/GanttCreator.Office/StagingLifecycle.cs:154), [`StagingLifecycleStage`](src/GanttCreator.Office/StagingLifecycle.cs:173), [`StagingLifecycleRequest`](src/GanttCreator.Office/StagingLifecycle.cs:224), [`StagingLifecycle`](src/GanttCreator.Office/StagingLifecycle.cs:291) |
| 645 | [`GanttSheetLayout.cs`](src/GanttCreator.Core/GanttSheetLayout.cs:37) | 5: [`GanttSheetLayout`](src/GanttCreator.Core/GanttSheetLayout.cs:37), [`BottomPaddingRefusalReason`](src/GanttCreator.Core/GanttSheetLayout.cs:546), [`BottomPaddingResolution`](src/GanttCreator.Core/GanttSheetLayout.cs:577), [`AnchorRowRefusalReason`](src/GanttCreator.Core/GanttSheetLayout.cs:600), [`AnchorRowResolution`](src/GanttCreator.Core/GanttSheetLayout.cs:630) |
| 525 | [`GanttCatalogueTokens.cs`](src/GanttCreator.Core/GanttCatalogueTokens.cs:11) | 8: [`GanttHatchPattern`](src/GanttCreator.Core/GanttCatalogueTokens.cs:11), [`GanttStrokeDash`](src/GanttCreator.Core/GanttCatalogueTokens.cs:50), [`GanttMetricToken`](src/GanttCreator.Core/GanttCatalogueTokens.cs:76), [`GanttColourToken`](src/GanttCreator.Core/GanttCatalogueTokens.cs:151), [`GanttTypographyToken`](src/GanttCreator.Core/GanttCatalogueTokens.cs:223), [`GanttSettingDefinition`](src/GanttCreator.Core/GanttCatalogueTokens.cs:268), [`GanttStylePreset`](src/GanttCreator.Core/GanttCatalogueTokens.cs:305), [`GanttTypeCatalogueRow`](src/GanttCreator.Core/GanttCatalogueTokens.cs:516) |
| 472 | [`SceneRasterRenderer.cs`](src/GanttCreator.Raster/SceneRasterRenderer.cs:45) | 1: [`SceneRasterRenderer`](src/GanttCreator.Raster/SceneRasterRenderer.cs:45) |
| 463 | [`PanelBuilder.cs`](src/GanttCreator.Core/Scene/PanelBuilder.cs:142) | 7: [`PanelRow`](src/GanttCreator.Core/Scene/PanelBuilder.cs:15), [`PanelTheme`](src/GanttCreator.Core/Scene/PanelBuilder.cs:23), [`PanelBuildRequest`](src/GanttCreator.Core/Scene/PanelBuilder.cs:52), [`PanelBuildRefusal`](src/GanttCreator.Core/Scene/PanelBuilder.cs:60), [`PanelBuildResult`](src/GanttCreator.Core/Scene/PanelBuilder.cs:109), [`PanelBuildOutcome`](src/GanttCreator.Core/Scene/PanelBuilder.cs:117), [`PanelBuilder`](src/GanttCreator.Core/Scene/PanelBuilder.cs:142) |
| 431 | [`SceneSnapshot.cs`](src/GanttCreator.Core/Scene/SceneSnapshot.cs:7) | 9: [`SceneSnapshot`](src/GanttCreator.Core/Scene/SceneSnapshot.cs:7) + 8 private nested DTOs ([`SceneDocument`](src/GanttCreator.Core/Scene/SceneSnapshot.cs:352) … [`WarningDocument`](src/GanttCreator.Core/Scene/SceneSnapshot.cs:424)) |

### Partial-class groups (one type split across files — the inverse pattern)

| Type | Parts (LOC each, exact) | Total | Verdict |
|---|---|---:|---|
| [`ExcelShapeWriter`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) | [`ExcelShapeWriter.cs`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) 474 + [`ExcelShapeWriter.Appearance.cs`](src/GanttCreator.Office/ExcelShapeWriter.Appearance.cs:7) 461 + [`ExcelShapeWriter.Update.cs`](src/GanttCreator.Office/ExcelShapeWriter.Update.cs:8) 432 + [`ExcelShapeWriter.Geometry.cs`](src/GanttCreator.Office/ExcelShapeWriter.Geometry.cs:8) 430 + [`ExcelShapeWriter.Text.cs`](src/GanttCreator.Office/ExcelShapeWriter.Text.cs:7) 407 + [`ExcelShapeWriter.Host.cs`](src/GanttCreator.Office/ExcelShapeWriter.Host.cs:8) 358 + [`ExcelShapeWriter.Identity.cs`](src/GanttCreator.Office/ExcelShapeWriter.Identity.cs:5) 321 + [`ExcelShapeWriter.Creation.cs`](src/GanttCreator.Office/ExcelShapeWriter.Creation.cs:7) 294 + [`ExcelShapeWriter.Ownership.cs`](src/GanttCreator.Office/ExcelShapeWriter.Ownership.cs:6) 282 + [`ExcelShapeWriter.Placement.cs`](src/GanttCreator.Office/ExcelShapeWriter.Placement.cs:8) 233 | **3,692** | Partial sprawl hiding a god type — per-file LOC healthy, type-level LOC worst in Office |
| [`RibbonStateService`](src/GanttCreator.AddIn/RibbonStateService.cs:41) | [`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:41) 1,700 + [`RibbonStateService.State.cs`](src/GanttCreator.AddIn/RibbonStateService.State.cs:9) 2,522 | **4,222** | Partial sprawl + god type; largest type in repo |
| [`ThemeSettingsForm`](src/GanttCreator.AddIn/ThemeSettingsForm.cs:59) | [`ThemeSettingsForm.cs`](src/GanttCreator.AddIn/ThemeSettingsForm.cs:59) 1,668 + [`ThemeSettingsForm.Handlers.cs`](src/GanttCreator.AddIn/ThemeSettingsForm.Handlers.cs:5) 1,727 | **3,395** | Partial sprawl + god type (WinForms dialog) |
| [`GanttRibbon`](src/GanttCreator.AddIn/GanttRibbon.cs:21) | [`GanttRibbon.cs`](src/GanttCreator.AddIn/GanttRibbon.cs:21) 982 + [`GanttRibbon.Callbacks.cs`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:7) 2,237 | **3,219** | Partial sprawl; type must stay discoverable by Excel-DNA (framework-required type, not file layout) |
| [`Redactor`](src/GanttCreator.Core/Logging/Redactor.cs:9) | 1 part found by partial search | — | MONITOR only if it grows; single part observed |
| [`ShapeReconciler`](src/GanttCreator.Office/ShapeReconciler.cs:54) | 1 part found | — | Not a sprawl problem on current evidence |
| [`ExcelSheetChangeAnalyzer`](src/GanttCreator.Office/ExcelSheetChangeAnalyzer.cs:31) | 1 part found (declared `partial`, one file) | — | Not a sprawl problem on current evidence |
| [`WindowsClipboardFormatReader`](src/GanttCreator.Office/WindowsClipboardFormatReader.cs:40) | 1 file + nested [`NativeMethods`](src/GanttCreator.Office/WindowsClipboardFormatReader.cs:458) | — | MONITOR (see table) |

Generated/framework files excluded from ranking: [`RibbonGlyphCatalog.g.cs`](src/GanttCreator.AddIn/RibbonGlyphCatalog.g.cs:28), [`RibbonResources.Designer.cs`](src/GanttCreator.AddIn/RibbonResources.Designer.cs:24), WinForms designer partials ([`ChartTitleForm.cs`](src/GanttCreator.AddIn/ChartTitleForm.cs:10), [`WarningsPanelForm.cs`](src/GanttCreator.AddIn/WarningsPanelForm.cs:19), [`WorkdaySettingsForm.cs`](src/GanttCreator.AddIn/WorkdaySettingsForm.cs:30)).

## Hotspots / co-change / fan-out leaders

- **Hotspots (commits × LOC): Not run** — no `git` tool in this mode. Do not substitute LOC alone for churn; re-run the skill's `git log` loop before sequencing beyond the first PR.
- **Co-change: Not run** — same reason. No pair is claimed.
- **Fan-in leaders (approximate, `search_files` over `src/**/*.cs`):**

| Type | Approx. referencing `src` files | Evidence |
|---|---:|---|
| [`RibbonStateService`](src/GanttCreator.AddIn/RibbonStateService.cs:41) | ~30 (224 hits) | Referenced from [`AddInHost.cs`](src/GanttCreator.AddIn/AddInHost.cs:169), [`GanttRibbon.cs`](src/GanttCreator.AddIn/GanttRibbon.cs:31), [`GanttRibbon.Callbacks.cs`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:30), [`ExportPngCommand.cs`](src/GanttCreator.AddIn/ExportPngCommand.cs:448), [`RefreshSheetCommand.cs`](src/GanttCreator.AddIn/RefreshSheetCommand.cs:331) and most AddIn commands — highest fan-in in `src` |
| [`SceneBuilder`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346) | ~13 (48 hits) | Called by [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:901), [`ExportBoundsResolver.cs`](src/GanttCreator.Core/Scene/ExportBoundsResolver.cs:162); refusal consumed by [`CopyEditableCommand.cs`](src/GanttCreator.AddIn/CopyEditableCommand.cs:566), [`SendToPowerPointCommand.cs`](src/GanttCreator.AddIn/SendToPowerPointCommand.cs:754) |
| [`ExcelShapeWriter`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) | ~15 files incl. own 10 parts (37 hits) | Constructed in [`RefreshSheetCommand.cs`](src/GanttCreator.AddIn/RefreshSheetCommand.cs:695), [`CopyEditableCommand.cs`](src/GanttCreator.AddIn/CopyEditableCommand.cs:276), [`SendToPowerPointCommand.cs`](src/GanttCreator.AddIn/SendToPowerPointCommand.cs:248), [`ToggleChartLockCommand.cs`](src/GanttCreator.AddIn/ToggleChartLockCommand.cs:41) |
| [`GanttRefreshOrchestrator`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46) | 1 production constructor file (12 hits) | Only [`RefreshSheetCommand.cs`](src/GanttCreator.AddIn/RefreshSheetCommand.cs:584) constructs the concrete type; everyone else uses [`IGanttRefreshOrchestrator`](src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:292) — low fan-in, high fan-out (~10 ports via [`GanttRefreshDependencies`](src/GanttCreator.Office/GanttRefreshDependencies.cs:13)) |
| [`ActivityPasteParser`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:9) | 1 (4 hits) | Only [`PasteActivitiesCommand.cs`](src/GanttCreator.AddIn/PasteActivitiesCommand.cs:108) calls [`ActivityPasteParser.Parse`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:24) — ideal internal-split candidate, no public API break |

- **Fan-out leaders (by read):** [`GanttRefreshOrchestrator`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46) (~10 injected ports), [`RibbonStateService`](src/GanttCreator.AddIn/RibbonStateService.cs:41) (≥8 injected ports + singleton), [`ExcelGanttRowInserter`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:14) (5 ports + 3 interfaces implemented), [`ExcelWorkbookInitialiser`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:70) (catalogue writer, protection guard, TypeOptions materialiser, trace).

## Ranked candidate cards (≤5 main)

Score = independent signals (1–3) × relevance to stated pain (file health / classes-per-file / maintainability, 1–3) ÷ effort (1 = ≤2 PRs, 2 = ≤5 PRs, 3 = >5 PRs).

### C1. [`SceneBuilder.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346) — god file, one orchestrator carrying its request contract
- **Kind:** god file (one static type, 1,964 LOC, 7 types).
- **Evidence:** 1,964 LOC (exact); types [`SceneWarningCodes`](src/GanttCreator.Core/Scene/SceneBuilder.cs:4), [`SceneBuilderRefusal`](src/GanttCreator.Core/Scene/SceneBuilder.cs:11), [`SceneBuildRequest`](src/GanttCreator.Core/Scene/SceneBuilder.cs:93) (~220 lines of request record), [`SceneBuildResult`](src/GanttCreator.Core/Scene/SceneBuilder.cs:314), [`SceneBuildOutcome`](src/GanttCreator.Core/Scene/SceneBuilder.cs:319), [`SceneBuilder`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346), nested [`ResolvedEventStyle`](src/GanttCreator.Core/Scene/SceneBuilder.cs:692); fan-in ~13 `src` files; Core must stay Office-free — this refactor stays in Core, no boundary risk.
- **Cost today:** every scene-input change edits the same 1,964-line file that also owns validation, style resolution, lane anchoring and frame composition; the request record alone is a fifth of the file.
- **Proposed direction (no behaviour change):** (1) extract [`SceneBuildRequest`](src/GanttCreator.Core/Scene/SceneBuilder.cs:93) + [`SceneBuildResult`](src/GanttCreator.Core/Scene/SceneBuilder.cs:314) + [`SceneBuildOutcome`](src/GanttCreator.Core/Scene/SceneBuilder.cs:319) to `src/GanttCreator.Core/Scene/SceneBuildRequest.cs`; (2) extract [`SceneBuilderRefusal`](src/GanttCreator.Core/Scene/SceneBuilder.cs:11) + [`SceneWarningCodes`](src/GanttCreator.Core/Scene/SceneBuilder.cs:4) to `src/GanttCreator.Core/Scene/SceneBuilderRefusal.cs`; (3) only then split [`SceneBuilder`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346) phases (validate → resolve styles → build) behind the unchanged [`SceneBuilder.TryBuild`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346) entry point.
- **Blast radius:** ~13 referencing files, but steps 1–2 are pure moves (same namespace, same names); step 3 is internal.
- **Risk:** medium — scene equivalence is pinned by golden tests; move-only PRs first.
- **Effort:** 2 (≤5 PRs). **Score: 3 × 3 ÷ 2 = 4.5**

### C2. [`ActivityPasteParser.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:9) — god file with a single caller
- **Kind:** god file (one static type, 1,101 LOC).
- **Evidence:** 1,101 LOC (exact); nested [`Candidate`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:1086) and [`RoleMap`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:1093) at the very end of the file; fan-in = 1 file ([`PasteActivitiesCommand.cs`](src/GanttCreator.AddIn/PasteActivitiesCommand.cs:108)); sibling helpers already exist as separate files ([`PasteTextScanner.cs`](src/GanttCreator.Core/Paste/PasteTextScanner.cs:19), [`PasteRowClassifier.cs`](src/GanttCreator.Core/Paste/PasteRowClassifier.cs:7), [`PasteDateParser.cs`](src/GanttCreator.Core/Paste/PasteDateParser.cs:48)) — the parser is the remaining monolith in `Paste/`.
- **Cost today:** delimiter selection, header detection, profile detection, role resolution, row classification orchestration and draft validation all live in one type; a paste-format change cannot be reviewed in isolation.
- **Proposed direction:** extract phases to `src/GanttCreator.Core/Paste/PasteDelimiterSelection.cs` (candidate selection), `src/GanttCreator.Core/Paste/PasteHeaderDetection.cs` (header + P6 signal), `src/GanttCreator.Core/Paste/PasteRoleResolution.cs` ([`RoleMap`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:1093)); keep [`ActivityPasteParser.Parse`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:24) as the sole entry point. All stays in Core (Office-free preserved).
- **Blast radius:** 1 production caller; internal types only.
- **Risk:** low. **Effort:** 1 (≤2 PRs). **Score: 2 × 2 ÷ 1 = 4.0**

### C3. [`RibbonStateService`](src/GanttCreator.AddIn/RibbonStateService.cs:41) — partial-class god type (4,222 LOC, highest fan-in)
- **Kind:** partial-class sprawl hiding a god type.
- **Evidence:** [`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:41) 1,700 LOC + [`RibbonStateService.State.cs`](src/GanttCreator.AddIn/RibbonStateService.State.cs:9) 2,522 LOC = 4,222 LOC, one type; nested [`AcceptedChartFacts`](src/GanttCreator.AddIn/RibbonStateService.cs:96), [`PlotMeasurement`](src/GanttCreator.AddIn/RibbonStateService.State.cs:44), [`PlotDateRow`](src/GanttCreator.AddIn/RibbonStateService.State.cs:191), [`AddEntityFamily`](src/GanttCreator.AddIn/RibbonStateService.State.cs:1490); fan-in ~30 `src` files (224 hits) — the highest in the repo; already partially decomposed ([`RibbonSnapshotFactory.cs`](src/GanttCreator.AddIn/RibbonSnapshotFactory.cs:56), [`RibbonEventWiring.cs`](src/GanttCreator.AddIn/RibbonEventWiring.cs:23), [`PlotRangeProjection.cs`](src/GanttCreator.AddIn/PlotRangeProjection.cs:18)) which proves the direction.
- **Cost today:** snapshot ownership, settings persistence, plot measurement, event handling and ribbon invalidation are one type; almost every AddIn change touches it.
- **Proposed direction:** continue the existing extraction pattern, one responsibility per PR: (1) plot measurement ([`PlotMeasurement`](src/GanttCreator.AddIn/RibbonStateService.State.cs:44) + `MeasurePlot`) to `src/GanttCreator.AddIn/RibbonPlotMeasurement.cs`; (2) settings persistence (`TryPersistPlotRange`/`TryPersistPlotLayout`/`TryWriteSettings` family) to `src/GanttCreator.AddIn/RibbonSettingsPersistence.cs`; (3) move [`AddEntityFamily`](src/GanttCreator.AddIn/RibbonStateService.State.cs:1490) to its consumer [`EntityAddMenuModel.cs`](src/GanttCreator.AddIn/EntityAddMenuModel.cs:15) as a top-level internal enum. Keep [`RibbonStateService.Instance`](src/GanttCreator.AddIn/RibbonStateService.cs:567) facade unchanged for callers.
- **Blast radius:** ~30 files reference the type name, but the facade/signature stays; internal moves only.
- **Risk:** medium-high (ribbon state is on the Excel callback path; CA1031 guards must move with their methods). **Effort:** 3 (>5 PRs). **Score: 3 × 3 ÷ 3 = 3.0**

### C4. [`ExcelShapeWriter`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) — partial sprawl (10 files, 3,692 LOC, one type)
- **Kind:** partial-class sprawl hiding a god type. Per-file LOC (233–474) is healthy; type-level LOC is the problem — the inverse of C1/C2.
- **Evidence:** 10 parts totalling 3,692 LOC (table above); main file alone carries 5 types ([`ExcelShapeWriter`](src/GanttCreator.Office/ExcelShapeWriter.cs:74), [`ShapeTemplateKey`](src/GanttCreator.Office/ExcelShapeWriter.cs:179), [`StyleGroupKey`](src/GanttCreator.Office/ExcelShapeWriter.cs:232), [`TypographyGroupKey`](src/GanttCreator.Office/ExcelShapeWriter.cs:275), [`BatchScope`](src/GanttCreator.Office/ExcelShapeWriter.cs:316)); fan-in ~15 files; a collaborator already exists ([`ShapeAppearanceWriter`](src/GanttCreator.Office/ShapeAppearanceWriter.cs:81) via [`IShapeAppearanceHost`](src/GanttCreator.Office/ShapeAppearanceWriter.cs:23)) proving extraction is viable. Office-only — no Core boundary issue.
- **Cost today:** a reader must open up to 10 files to follow one shape write; the `internal virtual` test seams are scattered across parts.
- **Proposed direction:** extract collaborators behind the unchanged [`IShapeWritePort`](src/GanttCreator.Office/IShapeWritePort.cs:114), one per PR, keeping the partial class as a delegating facade during migration: template/batch state ([`ShapeTemplateKey`](src/GanttCreator.Office/ExcelShapeWriter.cs:179), [`BatchScope`](src/GanttCreator.Office/ExcelShapeWriter.cs:316)) to `src/GanttCreator.Office/ShapeWriteBatchState.cs` (note existing [`ShapeWriteBatch.cs`](src/GanttCreator.Office/ShapeWriteBatch.cs:25)); ownership ([`ExcelShapeWriter.Ownership.cs`](src/GanttCreator.Office/ExcelShapeWriter.Ownership.cs:6)) to `src/GanttCreator.Office/ShapeOwnershipWriter.cs`; placement/text similarly. Do **not** collapse the partials into one file — that would create a 3,692-line file.
- **Blast radius:** ~15 files; public surface ([`IShapeWritePort`](src/GanttCreator.Office/IShapeWritePort.cs:114)) unchanged.
- **Risk:** high (COM ownership/release discipline; live-Office gate required). **Effort:** 3. **Score: 3 × 3 ÷ 3 = 3.0**

### C5. [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46) — god orchestrator, high fan-out
- **Kind:** god file (one type, 1,951 LOC, ~10 ports).
- **Evidence:** 1,951 LOC (exact); 3 types ([`GanttRefreshOrchestrator`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46), [`RefreshTimings`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1288), [`PhaseTimings`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1318)); fan-out ~10 ports from [`GanttRefreshDependencies`](src/GanttCreator.Office/GanttRefreshDependencies.cs:13); fan-in low (only [`RefreshSheetCommand.cs`](src/GanttCreator.AddIn/RefreshSheetCommand.cs:584) constructs it) — internal split is safe.
- **Cost today:** the fixed pipeline order (a product rule, per the file's own remarks) is interleaved with timing/diagnostics and the three pre-mutation worksheet writes (Duration, StyleKey, outline).
- **Proposed direction:** (1) extract [`RefreshTimings`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1288)/[`PhaseTimings`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1318) to `src/GanttCreator.Office/GanttRefreshTimings.cs`; (2) extract the pre-mutation writes phase to an internal `RefreshPreMutationWrites` helper in `src/GanttCreator.Office/GanttRefreshPreMutationWrites.cs`; keep [`IGanttRefreshOrchestrator`](src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:292) and step order unchanged. Office-only.
- **Blast radius:** 1 construction site + contract tests.
- **Risk:** medium (ordering is the contract; pin with existing orchestrator tests first). **Effort:** 2. **Score: 2 × 3 ÷ 2 = 3.0**

| Rank | Candidate | Signals | Pain | Effort | Score |
|---|---|---:|---:|---:|---:|
| C1 | [`SceneBuilder.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346) | 3 | 3 | 2 | 4.5 |
| C2 | [`ActivityPasteParser.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:9) | 2 | 2 | 1 | 4.0 |
| C3 | [`RibbonStateService`](src/GanttCreator.AddIn/RibbonStateService.cs:41) partial group | 3 | 3 | 3 | 3.0 |
| C4 | [`ExcelShapeWriter`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) partial group | 3 | 3 | 3 | 3.0 |
| C5 | [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46) | 2 | 3 | 2 | 3.0 |

Next below the cut (in full table as REFACTOR, not carded): [`ThemeSettingsForm`](src/GanttCreator.AddIn/ThemeSettingsForm.cs:59) group (3,395 LOC), [`GanttRibbon.Callbacks.cs`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:7) (2,237 LOC), [`ExcelConfigCatalogueWriter.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48) (2,037 LOC), [`ExcelGanttRowInserter.cs`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:14) (1,894 LOC), [`ExcelWorkbookInitialiser.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:70) (1,872 LOC), [`ExportPngCommand.cs`](src/GanttCreator.AddIn/ExportPngCommand.cs:360) (1,322 LOC), [`GanttRowValidator.cs`](src/GanttCreator.Core/GanttRowValidator.cs:32) (1,345 LOC).

## Full ranked table — every file with ≥3 types, plus top-LOC files

Verdict key: **REFACTOR** = god/tangled/partial-sprawl, split or extract; **MONITOR** = large or multi-responsibility but cohesive today, re-measure before touching; **HEALTHY** = established family pattern (builder+records or port+outcome), do not split by count alone. LOC shown only where read exactly; `—` = not read, no claim.

**Verdict counts (122 rows): REFACTOR 14 · MONITOR 26 · HEALTHY 82.** By project: Core 58 rows (3 REFACTOR / 8 MONITOR / 47 HEALTHY), Office 51 rows (5 / 12 / 34; [`ExcelShapeWriter`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) counted as one grouped row covering its 10 partial files), AddIn 12 rows (6 / 5 / 1), Raster 1 row (0 / 1 / 0).

### Core

| File | Types | LOC | Verdict | Reason |
|---|---:|---:|---|---|
| [`SceneBuilder.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346) | 7 | 1,964 | REFACTOR | C1 god file |
| [`GanttRowValidator.cs`](src/GanttCreator.Core/GanttRowValidator.cs:32) | 2 | 1,345 | REFACTOR | God validator; extract field-pass/cross-row-pass phases |
| [`ActivityPasteParser.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:9) | ≥3 | 1,101 | REFACTOR | C2 god file, 1 caller |
| [`LabelPlanner.cs`](src/GanttCreator.Core/Scene/LabelPlanner.cs:218) | 7 | 1,019 | MONITOR | Large but single-responsibility planner family |
| [`FrameBandsBuilder.cs`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:74) | 5 | 986 | MONITOR | Adapters + builder + [`PlotSpanGeometry`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:829) second class |
| [`DelineatorBuilder.cs`](src/GanttCreator.Core/Scene/DelineatorBuilder.cs:134) | 10 | 965 | MONITOR | Single + group layout in one file; split group layout only if it grows |
| [`GanttSheetLayout.cs`](src/GanttCreator.Core/GanttSheetLayout.cs:37) | 5 | 645 | MONITOR | Bottom-padding/anchor-row types appended after main class (line 545+) |
| [`GanttCatalogueTokens.cs`](src/GanttCreator.Core/GanttCatalogueTokens.cs:11) | 8 | 525 | HEALTHY | Token catalogue — type-only convention |
| [`PanelBuilder.cs`](src/GanttCreator.Core/Scene/PanelBuilder.cs:142) | 7 | 463 | HEALTHY | Builder + request/result family, moderate LOC |
| [`SceneSnapshot.cs`](src/GanttCreator.Core/Scene/SceneSnapshot.cs:7) | 9 | 431 | HEALTHY | Private serialization DTOs nested by design |
| [`ConfigSheetLocator.cs`](src/GanttCreator.Core/ConfigSheetLocator.cs:69) | 4 | — | HEALTHY | State + observation + location + locator family |
| [`DestructiveCommandPolicy.cs`](src/GanttCreator.Core/DestructiveCommandPolicy.cs:35) | 4 | — | MONITOR | Two nested enums inside the policy class; watch growth |
| [`AdditiveSchemaUpgrade.cs`](src/GanttCreator.Core/ConfigIntegrity/AdditiveSchemaUpgrade.cs:66) | 4 | — | HEALTHY | Refusal + plan + outcome + planner family |
| [`DurationCalculator.cs`](src/GanttCreator.Core/DurationCalculator.cs:97) | 5 | — | HEALTHY | Refusal + writes + plan + calculator family |
| [`ShapeOwnershipRepair.cs`](src/GanttCreator.Core/ConfigIntegrity/ShapeOwnershipRepair.cs:101) | 4 | — | HEALTHY | Observation/finding/assessment + classifier family |
| [`EntityTypeTransition.cs`](src/GanttCreator.Core/EntityTypeTransition.cs:59) | 3 | — | HEALTHY | Row + change + transition family |
| [`AddChildPlanner.cs`](src/GanttCreator.Core/AddChildPlanner.cs:63) | 4 | — | HEALTHY | Refusal + write + plan + planner family |
| [`CloneReseedPlanner.cs`](src/GanttCreator.Core/CloneReseedPlanner.cs:91) | 4 | — | HEALTHY | Outcome + refusal + plan + planner family |
| [`ConfigIntegrity.cs`](src/GanttCreator.Core/ConfigIntegrity/ConfigIntegrity.cs:150) | 5 | — | HEALTHY | Finding-kind/classification/message/finding/plan family |
| [`PowerPointPasteValidator.cs`](src/GanttCreator.Core/Export/PowerPointPasteValidator.cs:106) | 3 | — | HEALTHY | Refusal + validation + validator family |
| [`PowerPointTargetDecision.cs`](src/GanttCreator.Core/Export/PowerPointTargetDecision.cs:91) | 3 | — | HEALTHY | Action + refusal + decision family |
| [`GanttChartSettings.cs`](src/GanttCreator.Core/GanttChartSettings.cs:50) | 3 | — | HEALTHY | Two enums + settings parser family |
| [`GanttColumnVisibility.cs`](src/GanttCreator.Core/GanttColumnVisibility.cs:52) | 3 | — | HEALTHY | Refusal + outcome + planner family |
| [`GanttStyleFamilies.cs`](src/GanttCreator.Core/GanttStyleFamilies.cs:47) | 4 | — | MONITOR | Three static classes ([`GanttStyleFamilies`](src/GanttCreator.Core/GanttStyleFamilies.cs:47), [`GanttUserAuthoredStyles`](src/GanttCreator.Core/GanttStyleFamilies.cs:144), [`GanttStyleDashPolicy`](src/GanttCreator.Core/GanttStyleFamilies.cs:201)) in one file |
| [`GanttStyleResolution.cs`](src/GanttCreator.Core/GanttStyleResolution.cs:78) | 5 | — | MONITOR | Resolver + [`GanttStyleChange`](src/GanttCreator.Core/GanttStyleResolution.cs:300) second static class |
| [`GanttTableColumns.cs`](src/GanttCreator.Core/GanttTableColumns.cs:102) | 3 | — | HEALTHY | Access enum + column + schema family |
| [`GanttTableHeaderAlignment.cs`](src/GanttCreator.Core/GanttTableHeaderAlignment.cs:48) | 8 | — | MONITOR | Two planners (header alignment + structure repair) in one file |
| [`HierarchyMutations.cs`](src/GanttCreator.Core/HierarchyMutations.cs:214) | 7 | — | HEALTHY | Promote/demote/move plan family for one planner |
| [`PlotRangeModes.cs`](src/GanttCreator.Core/PlotRangeModes.cs:17) | 4 | — | HEALTHY | Mode + parser + refusal + outcome family |
| [`OperationBudget.cs`](src/GanttCreator.Core/Operations/OperationBudget.cs:63) | 3 | — | HEALTHY | Decision + result + budget family |
| [`PasteRecords.cs`](src/GanttCreator.Core/Paste/PasteRecords.cs:6) | 5 | — | HEALTHY | Record catalogue for paste |
| [`PasteEnums.cs`](src/GanttCreator.Core/Paste/PasteEnums.cs:6) | 10 | — | HEALTHY | Enum catalogue + [`PasteLimits`](src/GanttCreator.Core/Paste/PasteEnums.cs:198) — type-only convention |
| [`PasteTextScanner.cs`](src/GanttCreator.Core/Paste/PasteTextScanner.cs:19) | 3 | — | HEALTHY | Line + outcome + scanner family |
| [`PasteDateParser.cs`](src/GanttCreator.Core/Paste/PasteDateParser.cs:48) | 3 | — | HEALTHY | Status + result + parser family |
| [`RowHeightNormaliser.cs`](src/GanttCreator.Core/RowHeightNormaliser.cs:64) | 3 | — | HEALTHY | Normalisation + plan + normaliser family |
| [`StyleKeyWritePlanner.cs`](src/GanttCreator.Core/StyleKeyWritePlanner.cs:65) | 3 | — | HEALTHY | Write + plan + planner family |
| [`SizePreset.cs`](src/GanttCreator.Core/SizePreset.cs:56) | 3 | — | HEALTHY | Orientation + preset + catalogue family |
| [`BandSequence.cs`](src/GanttCreator.Core/Scene/BandSequence.cs:30) | 3 | — | HEALTHY | Refusal + outcome + sequence family |
| [`ChartFrameGeometry.cs`](src/GanttCreator.Core/Scene/ChartFrameGeometry.cs:22) | 6 | — | HEALTHY | Frame/bands record family |
| [`CriticalOverlayBuilder.cs`](src/GanttCreator.Core/Scene/CriticalOverlayBuilder.cs:97) | 5 | — | HEALTHY | Request/result/refusal/outcome/builder family |
| [`DateLabelBuilder.cs`](src/GanttCreator.Core/Scene/DateLabelBuilder.cs:133) | 4 | — | HEALTHY | Request/refusal/result/outcome/builder family |
| [`EntityProjection.cs`](src/GanttCreator.Core/Scene/EntityProjection.cs:119) | 5 | — | HEALTHY | Mode/projection/refusal/resolution/resolver family |
| [`LaneEventLayout.cs`](src/GanttCreator.Core/Scene/LaneEventLayout.cs:74) | 5 | — | HEALTHY | Placement/result/refusal/outcome/layout family |
| [`LaneGeometry.cs`](src/GanttCreator.Core/Scene/LaneGeometry.cs:31) | 3 | — | HEALTHY | Metrics + geometry + result family |
| [`LaneLayoutBuilder.cs`](src/GanttCreator.Core/Scene/LaneLayoutBuilder.cs:57) | 3 | — | HEALTHY | Refusal + outcome + builder family |
| [`LaneMetricsResolver.cs`](src/GanttCreator.Core/Scene/LaneMetricsResolver.cs:75) | 3 | — | HEALTHY | Resolution + refusal + resolver family |
| [`LaneRowAnchorResolver.cs`](src/GanttCreator.Core/Scene/LaneRowAnchorResolver.cs:135) | 4 | — | HEALTHY | Anchor + refusal + resolution + resolver family |
| [`MilestoneMarkerBuilder.cs`](src/GanttCreator.Core/Scene/MilestoneMarkerBuilder.cs:64) | 5 | — | HEALTHY | Request/result/refusal/outcome/builder family |
| [`PanelCellGrid.cs`](src/GanttCreator.Core/Scene/PanelCellGrid.cs:121) | 4 | — | HEALTHY | Column + refusal + outcome + grid family |
| [`PanelRowProjection.cs`](src/GanttCreator.Core/Scene/PanelRowProjection.cs:66) | 3 | — | HEALTHY | Refusal + result + projection family |
| [`PlotGeometryResolver.cs`](src/GanttCreator.Core/Scene/PlotGeometryResolver.cs:95) | 4 | — | HEALTHY | Refusal + geometry + outcome + resolver family |
| [`SceneValidator.cs`](src/GanttCreator.Core/Scene/SceneValidator.cs:50) | 3 | — | HEALTHY | Finding + report + validator family |
| [`SpanBarBuilder.cs`](src/GanttCreator.Core/Scene/SpanBarBuilder.cs:57) | 5 | — | HEALTHY | Request/result/refusal/outcome/builder family |
| [`SplitterBuilder.cs`](src/GanttCreator.Core/Scene/SplitterBuilder.cs:97) | 5 | — | HEALTHY | Request/result/refusal/outcome/builder family |
| [`ThemeEditRequest.cs`](src/GanttCreator.Core/ThemeEditRequest.cs:160) | 6 | — | HEALTHY | Theme/custom-style edit request family |
| [`WorkingCalendarSettings.cs`](src/GanttCreator.Core/WorkingCalendarSettings.cs:63) | 3 | — | HEALTHY | Refusal + outcome + settings family |
| [`OutlineGroupPlanner.cs`](src/GanttCreator.Core/OutlineGroupPlanner.cs:83) | 3 | — | HEALTHY | Group + plan + planner family |
| [`OutlineCollapsePlanner.cs`](src/GanttCreator.Core/OutlineCollapsePlanner.cs:72) | 4 | — | HEALTHY | Direction + row-level + plan + planner family |

### Office

| File | Types | LOC | Verdict | Reason |
|---|---:|---:|---|---|
| [`ExcelConfigCatalogueWriter.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48) | 3 | 2,037 | REFACTOR | God writer; split per catalogue table |
| [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46) | 3 | 1,951 | REFACTOR | C5 god orchestrator |
| [`ExcelGanttRowInserter.cs`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:14) | 2 | 1,894 | REFACTOR | God inserter (parent decision + insert + batch append + regroup) |
| [`ExcelWorkbookInitialiser.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:70) | 1 | 1,872 | REFACTOR | God initialiser; split sheet/table/config/anchor steps |
| [`ExcelShapeWriter.cs`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) (+9 partials) | 5 in main | 3,692 total | REFACTOR | C4 partial sprawl god type |
| [`ExcelSceneBuildRequestFactory.cs`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:40) | 2 | 1,228 | MONITOR | Factory + [`EditableExportRequest`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:1204) second type; factory itself large |
| [`ExcelPanelGridMeasurement.cs`](src/GanttCreator.Office/ExcelPanelGridMeasurement.cs:55) | 1 | 917 | MONITOR | Single cohesive read-only measurement adapter |
| [`ExcelRowWarningHighlighter.cs`](src/GanttCreator.Office/ExcelRowWarningHighlighter.cs:75) | 2 | 872 | MONITOR | Single adapter + nested setup; cohesive |
| [`PowerPointTransferAdapter.cs`](src/GanttCreator.Office/PowerPointTransferAdapter.cs:38) | 1 | 771 | MONITOR | Deliberate thin COM adapter at Office boundary — off-limits pattern, monitor only |
| [`ExcelApplicationAdapter.cs`](src/GanttCreator.Office/ExcelApplicationAdapter.cs:26) | 6 | 755 | MONITOR | 5 nested subscription types; extract subscriptions only if it grows |
| [`ExcelGanttTableReader.cs`](src/GanttCreator.Office/ExcelGanttTableReader.cs:48) | 1 | 703 | MONITOR | Single cohesive bulk reader |
| [`StagingLifecycle.cs`](src/GanttCreator.Office/StagingLifecycle.cs:291) | 7 | 658 | MONITOR | Lifecycle + transfer-result family; related types |
| [`EditablePanelStagingComposer.cs`](src/GanttCreator.Office/EditablePanelStagingComposer.cs:135) | 3 | — | HEALTHY | Refusal + outcome + composer family |
| [`ChartScopedPorts.cs`](src/GanttCreator.Office/ChartScopedPorts.cs:23) | 3 | — | MONITOR | Three unrelated scoped wrappers in one file |
| [`ExcelRowHeightNormaliser.cs`](src/GanttCreator.Office/ExcelRowHeightNormaliser.cs:150) | 3 | — | HEALTHY | Refusal + outcome + normaliser family |
| [`ExcelSelectionIdentifier.cs`](src/GanttCreator.Office/ExcelSelectionIdentifier.cs:29) | 3 | — | MONITOR | Adapter + 2 nested subscription types |
| [`IChartSheetDuplicator.cs`](src/GanttCreator.Office/IChartSheetDuplicator.cs:67) | 3 | — | HEALTHY | Refusal + outcome + port family |
| [`IClipboardFormatReader.cs`](src/GanttCreator.Office/IClipboardFormatReader.cs:69) | 3 | — | HEALTHY | Snapshot + read + port family |
| [`IColumnPresentationPort.cs`](src/GanttCreator.Office/IColumnPresentationPort.cs:76) | 3 | — | HEALTHY | Refusal + outcome + port family |
| [`IColumnVisibilityPort.cs`](src/GanttCreator.Office/IColumnVisibilityPort.cs:85) | 3 | — | HEALTHY | Refusal + outcome + port family |
| [`IConfigCatalogueReader.cs`](src/GanttCreator.Office/IConfigCatalogueReader.cs:176) | 4 | — | HEALTHY | Refusal + observation + outcome + port family |
| [`IConfigCatalogueWriter.cs`](src/GanttCreator.Office/IConfigCatalogueWriter.cs:116) | 3 | — | HEALTHY | Refusal + outcome + port family |
| [`IConfigRepairer.cs`](src/GanttCreator.Office/IConfigRepairer.cs:59) | 3 | — | HEALTHY | Refusal + outcome + port family |
| [`IConfigIntegrityChecker.cs`](src/GanttCreator.Office/IConfigIntegrityChecker.cs:47) | 3 | — | HEALTHY | Refusal + outcome + port family |
| [`IConfigSheetVisibilityRepairer.cs`](src/GanttCreator.Office/IConfigSheetVisibilityRepairer.cs:33) | 3 | — | HEALTHY | Refusal + outcome + port family |
| [`IDateLabelPositionMutator.cs`](src/GanttCreator.Office/IDateLabelPositionMutator.cs:76) | 3 | — | HEALTHY | Refusal + outcome + port family |
| [`IDurationWritePort.cs`](src/GanttCreator.Office/IDurationWritePort.cs:68) | 3 | — | HEALTHY | Refusal + outcome + port family |
| [`IGanttChartIdentityRepairer.cs`](src/GanttCreator.Office/IGanttChartIdentityRepairer.cs:50) | 3 | — | HEALTHY | Refusal + outcome + port family |
| [`IGanttRefreshOrchestrator.cs`](src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:292) | 3 | — | HEALTHY | Refusal + outcome + port family (port-file convention) |
| [`IGanttRowIdentityRepairer.cs`](src/GanttCreator.Office/IGanttRowIdentityRepairer.cs:37) | 3 | — | HEALTHY | Refusal + outcome + port family |
| [`ILabelPositionMutator.cs`](src/GanttCreator.Office/ILabelPositionMutator.cs:79) | 3 | — | HEALTHY | Refusal + outcome + port family |
| [`IOutlineGroupPort.cs`](src/GanttCreator.Office/IOutlineGroupPort.cs:72) | 5 | — | MONITOR | Two ports (group + collapse) in one file |
| [`IOrphanChartSettingsPruner.cs`](src/GanttCreator.Office/IOrphanChartSettingsPruner.cs:53) | 3 | — | HEALTHY | Refusal + outcome + port family |
| [`IPanelGridMeasurementPort.cs`](src/GanttCreator.Office/IPanelGridMeasurementPort.cs:75) | 3 | — | HEALTHY | Refusal + outcome + port family |
| [`IPowerPointPastePort.cs`](src/GanttCreator.Office/IPowerPointPastePort.cs:98) | 4 | — | HEALTHY | Observation + delete outcome/result + port family |
| [`IPowerPointApplicationPort.cs`](src/GanttCreator.Office/IPowerPointApplicationPort.cs:145) | 5 | — | HEALTHY | Facts/observation/creation + port family |
| [`IRowBatchDeleter.cs`](src/GanttCreator.Office/IRowBatchDeleter.cs:60) | 3 | — | HEALTHY | Refusal + outcome + port family |
| [`ISceneBuildRequestFactory.cs`](src/GanttCreator.Office/ISceneBuildRequestFactory.cs:113) | 3 | — | HEALTHY | Refusal + outcome + port family |
| [`IStyleKeyMutator.cs`](src/GanttCreator.Office/IStyleKeyMutator.cs:83) | 3 | — | HEALTHY | Refusal + outcome + port family |
| [`IStyleKeyWritePort.cs`](src/GanttCreator.Office/IStyleKeyWritePort.cs:68) | 3 | — | HEALTHY | Refusal + outcome + port family |
| [`ITypeOptionsMaterialiser.cs`](src/GanttCreator.Office/ITypeOptionsMaterialiser.cs:39) | 3 | — | HEALTHY | Refusal + outcome + port family |
| [`IWorkbookRecovery.cs`](src/GanttCreator.Office/IWorkbookRecovery.cs:165) | 4 | — | HEALTHY | Refusal + inspection + outcome + port family |
| [`IWorksheetProtectionPort.cs`](src/GanttCreator.Office/IWorksheetProtectionPort.cs:79) | 6 | — | MONITOR | Port + 3 internal sentinel/observation static classes (line 146+) |
| [`PowerPointPasteStage.cs`](src/GanttCreator.Office/PowerPointPasteStage.cs:158) | 4 | — | HEALTHY | Refusal + result + classifier + stage family |
| [`SceneShapeRenderer.cs`](src/GanttCreator.Office/SceneShapeRenderer.cs:105) | 5 | — | HEALTHY | Kind + deferred + refusal + outcome + renderer family |
| [`ShapeDeltaCache.cs`](src/GanttCreator.Office/ShapeDeltaCache.cs:21) | 4 | — | HEALTHY | Cache + nested entry + snapshot/signatures family |
| [`ShapeReconcilePlan.cs`](src/GanttCreator.Office/ShapeReconcilePlan.cs:116) | 8 | — | HEALTHY | Plan/result record family for one reconciler |
| [`ShapeWriteOutcome.cs`](src/GanttCreator.Office/ShapeWriteOutcome.cs:128) | 4 | — | HEALTHY | Kind + geometry + refusal + outcome family |
| [`StagedShapeGrouper.cs`](src/GanttCreator.Office/StagedShapeGrouper.cs:114) | 3 | — | HEALTHY | Refusal + outcome + grouper family |
| [`WindowsClipboardFormatReader.cs`](src/GanttCreator.Office/WindowsClipboardFormatReader.cs:40) | 3 | — | MONITOR | Reader + nested [`NativeMethods`](src/GanttCreator.Office/WindowsClipboardFormatReader.cs:458) partial |
| [`WorkbookInitialiseOutcome.cs`](src/GanttCreator.Office/WorkbookInitialiseOutcome.cs:56) | 3 | — | HEALTHY | Refusal + outcome + path family |

### AddIn

| File | Types | LOC | Verdict | Reason |
|---|---:|---:|---|---|
| [`RibbonStateService.State.cs`](src/GanttCreator.AddIn/RibbonStateService.State.cs:9) | 4 | 2,522 | REFACTOR | C3 partial god type (with [`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:41)) |
| [`GanttRibbon.Callbacks.cs`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:7) | 1 | 2,237 | REFACTOR | God callbacks file; split by ribbon group behind same [`GanttRibbon`](src/GanttCreator.AddIn/GanttRibbon.cs:21) type |
| [`ThemeSettingsForm.Handlers.cs`](src/GanttCreator.AddIn/ThemeSettingsForm.Handlers.cs:5) | 4 | 1,727 | REFACTOR | Partial god dialog (with [`ThemeSettingsForm.cs`](src/GanttCreator.AddIn/ThemeSettingsForm.cs:59)) |
| [`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:41) | 2 | 1,700 | REFACTOR | C3 partial god type |
| [`ThemeSettingsForm.cs`](src/GanttCreator.AddIn/ThemeSettingsForm.cs:59) | 3 | 1,668 | REFACTOR | Partial god dialog; [`CustomStyleState`](src/GanttCreator.AddIn/ThemeSettingsForm.cs:22) belongs in Core-adjacent model file, not the form |
| [`ExportPngCommand.cs`](src/GanttCreator.AddIn/ExportPngCommand.cs:360) | 8 (+3 delegates) | 1,322 | REFACTOR | Tangled: continuations + progress view + refusal + command in one file |
| [`GanttRibbon.cs`](src/GanttCreator.AddIn/GanttRibbon.cs:21) | 1 | 982 | MONITOR | Framework-required discoverable type; file split is callbacks — monitor, do not move type |
| [`RibbonSnapshotFactory.cs`](src/GanttCreator.AddIn/RibbonSnapshotFactory.cs:56) | 8 | 721 | MONITOR | 5 context record structs appended at line 673+; extract contexts |
| [`CopyEditableCommand.cs`](src/GanttCreator.AddIn/CopyEditableCommand.cs:206) | 4 | — | MONITOR | Refusal/outcome/request/command family; watch growth (siblings already split) |
| [`EditableExportPreflight.cs`](src/GanttCreator.AddIn/EditableExportPreflight.cs:222) | 5 | — | HEALTHY | Refusal/preparation/outcome/request/preflight family |
| [`RefreshSheetCommand.cs`](src/GanttCreator.AddIn/RefreshSheetCommand.cs:28) | 3 | — | MONITOR | Command + nested [`RefreshMode`](src/GanttCreator.AddIn/RefreshSheetCommand.cs:218) + [`RefreshPolicy`](src/GanttCreator.AddIn/RefreshSheetCommand.cs:232) |
| [`SendToPowerPointCommand.cs`](src/GanttCreator.AddIn/SendToPowerPointCommand.cs:181) | 4 | — | MONITOR | Same shape as [`CopyEditableCommand.cs`](src/GanttCreator.AddIn/CopyEditableCommand.cs:206); shared preflight already extracted |

### Raster

| File | Types | LOC | Verdict | Reason |
|---|---:|---:|---|---|
| [`PinnedFontSource.cs`](src/GanttCreator.Raster/PinnedFontSource.cs:203) | 5 | — | MONITOR | Refusal + observation + resolution + exception + source family; exception could split if it grows |

## Explicit do-not-touch list (healthy multi-type files)

Do not split these by type count alone — the types are one builder/port family (request/result/refusal/outcome records that exist only for that builder/port), or a deliberate type-only catalogue:

- All Core builder families: [`SpanBarBuilder.cs`](src/GanttCreator.Core/Scene/SpanBarBuilder.cs:57), [`SplitterBuilder.cs`](src/GanttCreator.Core/Scene/SplitterBuilder.cs:97), [`MilestoneMarkerBuilder.cs`](src/GanttCreator.Core/Scene/MilestoneMarkerBuilder.cs:64), [`CriticalOverlayBuilder.cs`](src/GanttCreator.Core/Scene/CriticalOverlayBuilder.cs:97), [`DateLabelBuilder.cs`](src/GanttCreator.Core/Scene/DateLabelBuilder.cs:133), [`PanelBuilder.cs`](src/GanttCreator.Core/Scene/PanelBuilder.cs:142), [`LaneLayoutBuilder.cs`](src/GanttCreator.Core/Scene/LaneLayoutBuilder.cs:57) — each file's records are that builder's contract.
- Type-only catalogues: [`PasteEnums.cs`](src/GanttCreator.Core/Paste/PasteEnums.cs:6) (10 types), [`GanttCatalogueTokens.cs`](src/GanttCreator.Core/GanttCatalogueTokens.cs:11) (8 types), [`PasteRecords.cs`](src/GanttCreator.Core/Paste/PasteRecords.cs:6).
- Office port files (interface + its refusal/outcome): [`IConfigCatalogueReader.cs`](src/GanttCreator.Office/IConfigCatalogueReader.cs:176), [`IPowerPointApplicationPort.cs`](src/GanttCreator.Office/IPowerPointApplicationPort.cs:145), [`IGanttRefreshOrchestrator.cs`](src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:292) and the other HEALTHY `I*.cs` rows above — one port per file is the convention; the outcome record belongs with its port.
- [`SceneSnapshot.cs`](src/GanttCreator.Core/Scene/SceneSnapshot.cs:7) — private nested DTOs are the serialization document shape, not independent types.
- [`ShapeReconcilePlan.cs`](src/GanttCreator.Office/ShapeReconcilePlan.cs:116) — plan/result record family for one reconciler.
- Generated/framework files: [`RibbonGlyphCatalog.g.cs`](src/GanttCreator.AddIn/RibbonGlyphCatalog.g.cs:28), [`RibbonResources.Designer.cs`](src/GanttCreator.AddIn/RibbonResources.Designer.cs:24).
- Deliberate thin COM adapters at the Office boundary (per scope, not problems): [`PowerPointTransferAdapter.cs`](src/GanttCreator.Office/PowerPointTransferAdapter.cs:38) and the single-type Excel adapters — judge by responsibility, not LOC alone.
- **Disqualified moves:** any proposal that would move Office/COM types into [`src/GanttCreator.Core/`](src/GanttCreator.Core/GanttCatalogues.cs:1) or Core types behind Office dependencies would break the Core Office-free invariant ([`AGENTS.md`](AGENTS.md:1), [`docs/02-ARCHITECTURE.md`](docs/02-ARCHITECTURE.md:1)) and is disqualified. All C1–C5 directions stay within their current project.

## Suggested sequencing (smallest reversible first)

1. **C2 [`ActivityPasteParser.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:9)** — 1 caller, pure Core, move-only extractions. Pin with existing paste tests first.
2. **C1 steps 1–2 [`SceneBuilder.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346)** — pure moves of request/refusal records to own files; golden scene tests pin behaviour.
3. **C5 step 1 [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46)** — extract timings record types only.
4. **C3 first slice [`RibbonStateService`](src/GanttCreator.AddIn/RibbonStateService.cs:41)** — move [`AddEntityFamily`](src/GanttCreator.AddIn/RibbonStateService.State.cs:1490) to [`EntityAddMenuModel.cs`](src/GanttCreator.AddIn/EntityAddMenuModel.cs:15); facade unchanged.
5. **C1 step 3, C5 step 2, C3 remaining slices, C4** — larger, riskier; C4 last (COM ownership, live-Office gate).

Each step: one PR, move-only (no behaviour change bundled), targeted tests green, then `pwsh -NoProfile -File scripts/verify-quick.ps1`.

## Re-measure targets

- Re-run with a shell (outside this mode): per-file LOC + types/file for all `src/**/*.cs`; median/mean; files ≥3/≥5/≥8 types; hotspot loop (`git log --since=12.months --name-only -- src`, commits × LOC, top 15); co-change script (≥5 commits, ≥50% of rarer, skip >30-file commits).
- Targets after C1–C5: no single `src` file >1,500 LOC except partial groups being actively decomposed; [`SceneBuilder.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346) <1,200 LOC after record extraction; [`ActivityPasteParser.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:9) <600 LOC; [`RibbonStateService`](src/GanttCreator.AddIn/RibbonStateService.cs:41) group <3,000 LOC; [`ExcelShapeWriter`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) group <2,500 LOC with batch/ownership extracted.
- Test-file outlier note: tests were measured only by search (300+ results, truncated). No test file is ranked against production files. One multi-class test file was observed: [`LabelCommandsTests.cs`](tests/GanttCreator.AddIn.Tests/LabelCommandsTests.cs:13) holds 3 test classes ([`SetDescriptionLabelCommandTests`](tests/GanttCreator.AddIn.Tests/LabelCommandsTests.cs:13), [`SetDateLabelCommandTests`](tests/GanttCreator.AddIn.Tests/LabelCommandsTests.cs:109), [`SetDateLabelPlacementCommandTests`](tests/GanttCreator.AddIn.Tests/LabelCommandsTests.cs:170)) — noted only, per scope. No extreme test outlier was confirmed by LOC (LOC for tests: **Not run**).

## Outcome / Changed / Proof / Office / Risk / Deferred / Next

- **Outcome:** Survey complete; 5 ranked candidates carded; every ≥3-type and top-LOC production file verdicted in the full table.
- **Changed:** only [`plans/file-health-refactor-survey.md`](plans/file-health-refactor-survey.md:1) created. No code edited.
- **Proof:** LOC/types/fan-in numbers are from `list_files`/`search_files`/`read_file` outputs observed this session (method above). Hotspots, co-change, full-distribution statistics, and tests: **Not run** (no shell tool in this mode).
- **Office:** Not run — no live-Office gate was executed; C4 in particular requires it before implementation.
- **Risk:** Ranking rests on size/type/fan-in signals without churn/co-change; re-run those with a shell before committing to C3–C5 sequencing.
- **Deferred:** C3–C5 implementation slices; [`ThemeSettingsForm`](src/GanttCreator.AddIn/ThemeSettingsForm.cs:59), [`ExcelConfigCatalogueWriter.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48), [`ExcelWorkbookInitialiser.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:70), [`ExcelGanttRowInserter.cs`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:14) refactors (REFACTOR in table, below top-5 cut).
- **Next:** Approve C1/C2 first slices, or re-run measurement with shell access to add churn/co-change evidence.

## Validation (second pass)

VERDICT: Ship with fixes to the survey ranking. Do not ship the survey top-5 order unchanged.
SCOPE: All claims in this file. Re-measurement covers the src tree only. Tests cover targeted Core tests only.
COUNTS: 0 blockers in the survey method, 3 high ranking errors, 4 medium count errors, 5 low count errors.

TOP RISK: Churn promotes three Office god files the survey left below the cut, and demotes two partial groups whose extra files barely change.

### Method

- Shell output went to the TEMP folder outside the repo. No source file changed.
- LOC means Python splitlines count. The survey read_file total is one higher per file. Example: [`RibbonStateService.State.cs`](src/GanttCreator.AddIn/RibbonStateService.State.cs:9) is 2,521 by splitlines and 2,522 in the survey.
- Types use the survey regex for class, record, struct, interface and enum declarations. Nested types count. Delegates do not count.
- Clean set excludes obj folders, one generated glyph file and one designer file. Raw count was 451 files. Clean count is 425 files.
- Hotspots use no-merge commits from the last 12 months. Score is commits times current LOC. Only files that still exist count.
- Co-change skips commits touching over 30 files. It reports cross-folder pairs with at least 5 shared commits and at least 50 percent of the rarer file.
- Referencers count distinct src files containing the type name as a whole word. Doc comments count. The count is approximate by design.
- Targeted test baseline ran. Result was 94 passed, 0 failed for SceneBuilder and ActivityPasteParser filters in [`GanttCreator.Core.Tests.csproj`](tests/GanttCreator.Core.Tests/GanttCreator.Core.Tests.csproj). Full suite was Not run.

### Distribution re-measured

| Project | Files | Types | Mean types | Mean LOC | Median LOC | At least 3 types | At least 5 types | At least 8 types |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| [`GanttCreator.Core`](src/GanttCreator.Core/GanttCatalogues.cs:22) | 167 | 396 | 2.37 | 203.7 | 135 | 58 | 24 | 5 |
| [`GanttCreator.Office`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) | 158 | 316 | 2.00 | 304.6 | 162.5 | 46 | 8 | 2 |
| [`GanttCreator.AddIn`](src/GanttCreator.AddIn/RibbonStateService.cs:41) | 79 | 124 | 1.57 | 349.2 | 136 | 9 | 3 | 2 |
| [`GanttCreator.Raster`](src/GanttCreator.Raster/SceneRasterRenderer.cs:45) | 21 | 29 | 1.38 | 129.5 | 85 | 1 | 1 | 0 |
| All clean src files | 425 | 865 | 2.04 | 264.6 | 138 | 114 | 36 | 9 |

### Per-claim verdicts

| Claim | Verdict | Evidence |
|---|---|---|
| Core about 165 files | CONFIRMED | Clean count is 167. |
| Office about 143 files | CORRECTED | Clean count is 158. The survey undercounts by 15. |
| AddIn about 74 files, 126 types, mean 1.7 | CORRECTED | Clean count is 79 files and 124 types. Mean is 1.57. |
| Raster 21 files, 29 types, mean 1.4 | CONFIRMED | Clean count is 21 files and 29 types. Mean is 1.38. |
| Norm is 1 to 2 types per file | CONFIRMED | All-files mean is 2.04. Median LOC is 138. Most files stay small. |
| AddIn files with at least 3 types equals 12 | WRONG | Clean count is 9. The nine are listed in the survey table plus two top-LOC rows. |
| Largest file is [`RibbonStateService.State.cs`](src/GanttCreator.AddIn/RibbonStateService.State.cs:9) at 2,522 LOC | CONFIRMED | Splitlines count is 2,521. Rank is first either way. |
| Next largest are [`GanttRibbon.Callbacks.cs`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:7), [`ExcelConfigCatalogueWriter.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48), [`SceneBuilder.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346), [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46) | CONFIRMED | Splitlines ranks match the survey order for the top five. |
| Partial group [`RibbonStateService`](src/GanttCreator.AddIn/RibbonStateService.cs:41) totals 4,222 LOC in 2 files | CONFIRMED | Splitlines total is 4,220. Difference is one per file. |
| Partial group [`ExcelShapeWriter`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) totals 3,692 LOC in 10 files | CONFIRMED | Splitlines total is 3,682. Difference is one per file. |
| Partial group [`ThemeSettingsForm`](src/GanttCreator.AddIn/ThemeSettingsForm.cs:59) totals 3,395 LOC in 2 files | CONFIRMED | Splitlines total is 3,393. |
| Partial group [`GanttRibbon`](src/GanttCreator.AddIn/GanttRibbon.cs:21) totals 3,219 LOC in 2 files | CONFIRMED | Splitlines total is 3,217. |
| Full table has 122 rows | CORRECTED | Survey rows sum to 122. Eight clean files are missing. Validated rows sum to 130. |
| REFACTOR 14, MONITOR 26, HEALTHY 82 | CORRECTED | Validated counts are REFACTOR 10, MONITOR 33, HEALTHY 87. See the recount below. |
| Hotspots and co-change were Not run | CONFIRMED as a gap | This pass ran both. Results follow. |
| Test baseline was Not run | CORRECTED in part | Targeted Core tests pass 94 of 94. Full suite remains Not run. |

### Largest files re-measured (top 20, splitlines)

| LOC | File |
|---:|---|
| 2,521 | [`RibbonStateService.State.cs`](src/GanttCreator.AddIn/RibbonStateService.State.cs:9) |
| 2,236 | [`GanttRibbon.Callbacks.cs`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:7) |
| 2,036 | [`ExcelConfigCatalogueWriter.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48) |
| 1,963 | [`SceneBuilder.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346) |
| 1,950 | [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46) |
| 1,893 | [`ExcelGanttRowInserter.cs`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:14) |
| 1,871 | [`ExcelWorkbookInitialiser.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:70) |
| 1,864 | [`ExcelWorkbookRecovery.cs`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:24) |
| 1,726 | [`ThemeSettingsForm.Handlers.cs`](src/GanttCreator.AddIn/ThemeSettingsForm.Handlers.cs:5) |
| 1,699 | [`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:41) |
| 1,667 | [`ThemeSettingsForm.cs`](src/GanttCreator.AddIn/ThemeSettingsForm.cs:59) |
| 1,446 | [`ExcelParentChildMutator.cs`](src/GanttCreator.Office/ExcelParentChildMutator.cs:56) |
| 1,344 | [`GanttRowValidator.cs`](src/GanttCreator.Core/GanttRowValidator.cs:32) |
| 1,321 | [`ExportPngCommand.cs`](src/GanttCreator.AddIn/ExportPngCommand.cs:360) |
| 1,308 | [`ExcelConfigCatalogueReader.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs) |
| 1,227 | [`ExcelSceneBuildRequestFactory.cs`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:40) |
| 1,100 | [`ActivityPasteParser.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:9) |
| 1,018 | [`LabelPlanner.cs`](src/GanttCreator.Core/Scene/LabelPlanner.cs:218) |
| 1,007 | [`GanttCatalogues.cs`](src/GanttCreator.Core/GanttCatalogues.cs:22) |
| 985 | [`FrameBandsBuilder.cs`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:74) |

The survey missed four top-20 files. They are [`ExcelWorkbookRecovery.cs`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:24), [`ExcelParentChildMutator.cs`](src/GanttCreator.Office/ExcelParentChildMutator.cs:56), [`ExcelConfigCatalogueReader.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs) and [`GanttCatalogues.cs`](src/GanttCreator.Core/GanttCatalogues.cs:22).

### Hotspots (last 12 months, commits times LOC)

| Score | Commits | LOC | File |
|---:|---:|---:|---|
| 191,987 | 113 | 1,699 | [`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:41) |
| 117,000 | 60 | 1,950 | [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46) |
| 115,817 | 59 | 1,963 | [`SceneBuilder.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346) |
| 78,582 | 42 | 1,871 | [`ExcelWorkbookInitialiser.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:70) |
| 78,480 | 80 | 981 | [`GanttRibbon.cs`](src/GanttCreator.AddIn/GanttRibbon.cs:21) |
| 68,148 | 36 | 1,893 | [`ExcelGanttRowInserter.cs`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:14) |
| 67,188 | 33 | 2,036 | [`ExcelConfigCatalogueWriter.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48) |
| 51,677 | 31 | 1,667 | [`ThemeSettingsForm.cs`](src/GanttCreator.AddIn/ThemeSettingsForm.cs:59) |
| 50,307 | 41 | 1,227 | [`ExcelSceneBuildRequestFactory.cs`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:40) |
| 47,040 | 35 | 1,344 | [`GanttRowValidator.cs`](src/GanttCreator.Core/GanttRowValidator.cs:32) |
| 46,600 | 25 | 1,864 | [`ExcelWorkbookRecovery.cs`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:24) |
| 40,280 | 40 | 1,007 | [`GanttCatalogues.cs`](src/GanttCreator.Core/GanttCatalogues.cs:22) |
| 35,802 | 51 | 702 | [`RefreshSheetCommand.cs`](src/GanttCreator.AddIn/RefreshSheetCommand.cs:28) |
| 35,316 | 27 | 1,308 | [`ExcelConfigCatalogueReader.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs) |
| 29,550 | 30 | 985 | [`FrameBandsBuilder.cs`](src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:74) |

Key churn facts for adjudication:

- [`ActivityPasteParser.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:9) has 6 commits. It is not a hotspot.
- [`RibbonStateService.State.cs`](src/GanttCreator.AddIn/RibbonStateService.State.cs:9) has 6 commits. The main file has 113 commits.
- [`GanttRibbon.Callbacks.cs`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:7) has 6 commits. The main file has 80 commits.
- [`ThemeSettingsForm.Handlers.cs`](src/GanttCreator.AddIn/ThemeSettingsForm.Handlers.cs:5) has 1 commit. The main file has 31 commits.
- The [`ExcelShapeWriter`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) group has 57 commits in total. The main file has 40. Each other part has 1 to 3 commits.
- [`ExportPngCommand.cs`](src/GanttCreator.AddIn/ExportPngCommand.cs:360) has 11 commits. It is not a hotspot.

### Co-change pairs (cross-folder, at least 5 commits, at least 50 percent)

728 commits touch 30 or fewer files. The filter finds 34 pairs. The strongest pairs are:

| Shared commits | Share of rarer file | Pair |
|---:|---:|---|
| 54 | 72 percent | [`GanttRibbon.cs`](src/GanttCreator.AddIn/GanttRibbon.cs:21) with Ribbon XML |
| 45 | 90 percent | [`RibbonControlIds.cs`](src/GanttCreator.AddIn/RibbonControlIds.cs) with Ribbon XML |
| 40 | 53 percent | Ribbon XML with [`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:41) |
| 13 | 50 percent | [`GanttCatalogues.cs`](src/GanttCreator.Core/GanttCatalogues.cs:22) with [`ExcelConfigCatalogueReader.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs) |
| 11 | 79 percent | [`ConfigIntegrity.cs`](src/GanttCreator.Core/ConfigIntegrity/ConfigIntegrity.cs:150) with [`ExcelConfigIntegrityChecker.cs`](src/GanttCreator.Office/ExcelConfigIntegrityChecker.cs) |
| 11 | 100 percent | [`ThemeSettingsForm.cs`](src/GanttCreator.AddIn/ThemeSettingsForm.cs:59) with [`ThemeEditRequest.cs`](src/GanttCreator.Core/ThemeEditRequest.cs:160) |
| 10 | 77 percent | [`RefreshSheetCommand.cs`](src/GanttCreator.AddIn/RefreshSheetCommand.cs:28) with [`IGanttRefreshOrchestrator.cs`](src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:292) |
| 10 | 67 percent | [`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:41) with [`ExcelApplicationAdapter.cs`](src/GanttCreator.Office/ExcelApplicationAdapter.cs:26) |
| 8 | 73 percent | [`ThemeEditRequest.cs`](src/GanttCreator.Core/ThemeEditRequest.cs:160) with [`ExcelConfigCatalogueWriter.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48) |

Reading: most pairs are intended port and adapter pairs, or ribbon definition pairs. They do not prove a tangled cluster by themselves. Two pairs matter for ranking. First, [`ThemeSettingsForm.cs`](src/GanttCreator.AddIn/ThemeSettingsForm.cs:59) always changes with [`ThemeEditRequest.cs`](src/GanttCreator.Core/ThemeEditRequest.cs:160). That is a request flow, not a split candidate. Second, [`GanttCatalogues.cs`](src/GanttCreator.Core/GanttCatalogues.cs:22) changes with its Office reader half the time. That confirms one catalogue decision lives in Core and is projected in Office. It does not justify splitting the catalogue.

No co-change pair links [`SceneBuilder.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346), [`ActivityPasteParser.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:9) or [`ExcelShapeWriter.cs`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) parts at the 50 percent threshold. The survey made no co-change claim. That restraint was correct.

### Referencer counts (distinct src files, whole-word)

| Type | Files | Hits | Reading |
|---|---:|---:|---|
| [`RibbonStateService`](src/GanttCreator.AddIn/RibbonStateService.cs:41) | 33 | 255 | Highest fan-in. Survey said about 30 files. Confirmed. |
| [`GanttCatalogues`](src/GanttCreator.Core/GanttCatalogues.cs:22) | 36 | 316 | Highest hit count. It is a constants catalogue. Do not split it. |
| [`RefreshSheetCommand`](src/GanttCreator.AddIn/RefreshSheetCommand.cs:28) | 27 | 46 | High fan-in. Survey MONITOR verdict stands. |
| [`ExcelShapeWriter`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) | 30 | 37 | Many files name it once. Hits per file are low. |
| [`GanttRowValidator`](src/GanttCreator.Core/GanttRowValidator.cs:32) | 16 | 20 | Wide use. Internal split behind [`GanttRowValidator.Validate()`](src/GanttCreator.Core/GanttRowValidator.cs:40) is safe. |
| [`SceneBuilder`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346) | 11 | 18 | Survey said about 13 files. Close enough. Confirmed in substance. |
| [`ExcelConfigCatalogueReader`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs) | 13 | 14 | Wide use. Read before any refactor. |
| [`ExcelWorkbookInitialiser`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:70) | 10 | 12 | Moderate use. One port entry point. |
| [`ExcelConfigCatalogueWriter`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48) | 8 | 8 | Low use. Split behind its port is safe. |
| [`ExcelGanttRowInserter`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:14) | 6 | 6 | Low use. Internal split is safe. |
| [`ExcelParentChildMutator`](src/GanttCreator.Office/ExcelParentChildMutator.cs:56) | 6 | 6 | Low use. Cohesive pipeline. Monitor only. |
| [`GanttRefreshOrchestrator`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46) | 5 | 8 | Low fan-in. Internal split is safe. |
| [`ExcelWorkbookRecovery`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:24) | 4 | 4 | Low use. Split behind [`IWorkbookRecovery`](src/GanttCreator.Office/IWorkbookRecovery.cs:165) is safe. |
| [`ActivityPasteParser`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:9) | 2 | 4 | One production caller plus its own file. Confirmed. |
| [`ExportPngCommand`](src/GanttCreator.AddIn/ExportPngCommand.cs:360) | 2 | 2 | Very low use. Low churn. Demote. |

### Per-candidate adjudication

Score means signals times pain divided by effort. Effort 1 means at most 2 pull requests. Effort 2 means at most 5 pull requests. Effort 3 means more than 5 pull requests. A score under 2 means no change is worth its cost now.

#### C1 [`SceneBuilder.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346) — AGREE, rank 1

- Evidence: 1,963 LOC, 7 types, hotspot rank 3, 11 referencing files.
- Reading: The request, refusal and result types form one builder family. The family is healthy. The file size is not. The survey direction is correct. Move records first. Split phases second. Stay in Core.
- Boundary check: [`AGENTS.md`](AGENTS.md:1) requires Core to stay Office-free. The direction respects that rule.
- Score: 3 times 3 divided by 2 equals 4.5. Confirmed.

#### C2 [`ActivityPasteParser.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:9) — DISAGREE on rank, AGREE on direction

- Evidence: 1,100 LOC, 6 commits in 12 months, 2 referencing files.
- Reading: The nested candidate and role types are private helpers. They are not unrelated types. The parser phases are real, but low churn means the cost today is low.
- Score: 2 times 1 divided by 1 equals 2.0. It passes the threshold. It does not merit rank 2.
- Sequencing: Still a good first quick win. Cheap and safe. Rank and sequence are different things.

#### C3 [`RibbonStateService`](src/GanttCreator.AddIn/RibbonStateService.cs:41) — AGREE, RE-RANK to 3, focus the main file

- Evidence: Group is 4,220 LOC. Main file has 113 commits and hotspot rank 1. State file has 6 commits. Referencers are 33 files.
- Reading: The survey grouped both files. Churn says the pain sits in [`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:41). The State file is quiet. Extract from the main file first. Keep the [`RibbonStateService.Instance`](src/GanttCreator.AddIn/RibbonStateService.cs:41) facade unchanged.
- Boundary check: All moves stay in AddIn. No Core boundary issue arises.
- Score: 3 times 3 divided by 3 equals 3.0. Confirmed.

#### C4 [`ExcelShapeWriter`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) — DISAGREE, demote to MONITOR

- Evidence: Group is 3,682 LOC in 10 files. Each part is 232 to 473 LOC. Nine parts have 1 to 3 commits each. No co-change pair passes the filter.
- Reading: The part names are cohesive seams. Appearance, geometry, text, host, identity, creation, ownership, placement and update each own one concern. The survey calls this sprawl. Churn calls it stable decomposition. The main file carries batch and template state. That state is cohesive with the writer.
- Boundary check: The survey direction respects [`IShapeWritePort`](src/GanttCreator.Office/IShapeWritePort.cs:114). The direction is safe. The cost is the problem.
- Score: 2 times 2 divided by 3 equals 1.3. Under 2. No change is worth its cost now. Extract batch state only if a future change touches it anyway.

#### C5 [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46) — AGREE, promote to rank 2

- Evidence: 1,950 LOC, 60 commits, hotspot rank 2, 5 referencing files.
- Reading: The fixed pipeline order is a product rule stated in [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46). Timings and pre-mutation writes are separable without touching order. The survey direction is correct.
- Boundary check: [`IGanttRefreshOrchestrator`](src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:292) stays unchanged. All work stays in Office.
- Score: 3 times 3 divided by 2 equals 4.5. Promoted by churn evidence the survey lacked.

### Promoted and demoted suspects

| File | Survey verdict | Validated verdict | Evidence |
|---|---|---|---|
| [`ExcelWorkbookInitialiser.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:70) | REFACTOR below cut | REFACTOR rank 4 | 1,871 LOC, 42 commits, hotspot rank 4. Header lists six mutation steps in one type. Score 3 times 2 divided by 2 equals 3.0. |
| [`ExcelGanttRowInserter.cs`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:14) | REFACTOR below cut | REFACTOR rank 5 | 1,893 LOC, 36 commits, hotspot rank 6. Score 3 times 2 divided by 2 equals 3.0. |
| [`ExcelConfigCatalogueWriter.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48) | REFACTOR below cut | REFACTOR rank 6 | 2,036 LOC, 33 commits, hotspot rank 7. Score 3 times 2 divided by 2 equals 3.0. Tie with ranks 4 and 5. Hotspot breaks the tie. |
| [`GanttRowValidator.cs`](src/GanttCreator.Core/GanttRowValidator.cs:32) | REFACTOR below cut | REFACTOR rank 7 | 1,344 LOC, 35 commits, hotspot rank 10, 16 referencing files. Score 3 times 2 divided by 2 equals 3.0. Tie group. Pure Core work is lower risk than Office work. |
| [`ExcelWorkbookRecovery.cs`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:24) | Not in table | REFACTOR rank 9 | 1,864 LOC, 25 commits, hotspot rank 11. [`ExcelWorkbookRecovery.Inspect()`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:84) and [`ExcelWorkbookRecovery.Recover()`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:24) are two responsibilities in one adapter. Score 2 times 2 divided by 2 equals 2.0. |
| [`ExcelParentChildMutator.cs`](src/GanttCreator.Office/ExcelParentChildMutator.cs:56) | Not in table | MONITOR | 1,446 LOC, 15 commits. One shared pipeline serves five actions. Splitting by action would scatter the guard-first discipline. Score 1 times 1 divided by 2 equals 0.5. Under 2. |
| [`ExcelConfigCatalogueReader.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs) | Not in table | MONITOR | 1,308 LOC, 27 commits, 13 referencing files. Not read in this pass beyond the header facts. Read before any refactor decision. |
| [`GanttCatalogues.cs`](src/GanttCreator.Core/GanttCatalogues.cs:22) | Not in table | HEALTHY, do not touch | 1,007 LOC, 40 commits, 36 referencing files. [`AGENTS.md`](AGENTS.md:1) requires one code-owned catalogue. Splitting it risks a second list. Score under 2. |
| [`ThemeSettingsForm.cs`](src/GanttCreator.AddIn/ThemeSettingsForm.cs:59) group | REFACTOR | MONITOR | 3,393 LOC in 2 files. Handlers file has 1 commit. WinForms partial layout is framework-driven. Score 2 times 2 divided by 3 equals 1.3. Under 2. |
| [`GanttRibbon.Callbacks.cs`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:7) | REFACTOR | MONITOR | 2,236 LOC, 6 commits. The type must stay discoverable by Excel-DNA. File split by ribbon group is possible later. Score 1 times 2 divided by 2 equals 1.0. Under 2. |
| [`ExportPngCommand.cs`](src/GanttCreator.AddIn/ExportPngCommand.cs:360) | REFACTOR | MONITOR | 1,321 LOC, 11 commits, 2 referencing files. Continuation types are one strategy family for the export callback. Score 2 times 1 divided by 2 equals 1.0. Under 2. This was a false positive. |
| [`ExcelShapeWriter.cs`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) group | REFACTOR | MONITOR | See C4. Score 1.3. Under 2. This was a false positive at group level. |

### REFACTOR row check

Survey REFACTOR rows: 14 rows, 11 unique candidates. Two candidates appear twice because each has two files.

- False positives: [`ExcelShapeWriter.cs`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) group, [`ThemeSettingsForm.cs`](src/GanttCreator.AddIn/ThemeSettingsForm.cs:59) group, [`GanttRibbon.Callbacks.cs`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:7), [`ExportPngCommand.cs`](src/GanttCreator.AddIn/ExportPngCommand.cs:360). Five rows demote to MONITOR.
- Confirmed REFACTOR: [`SceneBuilder.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346), [`ActivityPasteParser.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:9), [`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:41), [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46), [`ExcelConfigCatalogueWriter.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48), [`ExcelGanttRowInserter.cs`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:14), [`ExcelWorkbookInitialiser.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:70), [`GanttRowValidator.cs`](src/GanttCreator.Core/GanttRowValidator.cs:32).
- Missed god file: [`ExcelWorkbookRecovery.cs`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:24). It enters as REFACTOR.
- Missed large files now verdicted: [`ExcelParentChildMutator.cs`](src/GanttCreator.Office/ExcelParentChildMutator.cs:56) as MONITOR, [`ExcelConfigCatalogueReader.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs) as MONITOR, [`GanttCatalogues.cs`](src/GanttCreator.Core/GanttCatalogues.cs:22) as HEALTHY.
- Missed at-least-3-type files now verdicted HEALTHY: [`ITextMetrics.cs`](src/GanttCreator.Core/Scene/ITextMetrics.cs) home file, [`IExcelApplicationAdapter.cs`](src/GanttCreator.Office/IExcelApplicationAdapter.cs), [`IParentChildMutator.cs`](src/GanttCreator.Office/IParentChildMutator.cs), [`IPlotAnchorRepairer.cs`](src/GanttCreator.Office/IPlotAnchorRepairer.cs). Each is a port family file. The survey do-not-touch rule covers them.
- Type count corrections of plus or minus one affect [`StagingLifecycle.cs`](src/GanttCreator.Office/StagingLifecycle.cs:291), [`SceneSnapshot.cs`](src/GanttCreator.Core/Scene/SceneSnapshot.cs:7), [`IWorksheetProtectionPort.cs`](src/GanttCreator.Office/IWorksheetProtectionPort.cs:79), [`ChartFrameGeometry.cs`](src/GanttCreator.Core/Scene/ChartFrameGeometry.cs:22) and [`ShapeReconcilePlan.cs`](src/GanttCreator.Office/ShapeReconcilePlan.cs:116). No verdict changes from these corrections.

### Do-not-touch check

- Confirmed: Core builder families, type-only catalogues, Office port files, [`SceneSnapshot.cs`](src/GanttCreator.Core/Scene/SceneSnapshot.cs:7), [`ShapeReconcilePlan.cs`](src/GanttCreator.Office/ShapeReconcilePlan.cs:116), generated files, thin COM adapters. The survey list is correct.
- Add: [`GanttCatalogues.cs`](src/GanttCreator.Core/GanttCatalogues.cs:22). One catalogue is an invariant in [`AGENTS.md`](AGENTS.md:1). High churn does not override that rule.
- Add: the [`ExcelShapeWriter`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) partial seams. Do not collapse them into one file. Do not decompose them without a touching change.
- Add: [`ExcelParentChildMutator.cs`](src/GanttCreator.Office/ExcelParentChildMutator.cs:56) pipeline. One guard-first pipeline is the design. Splitting by action breaks the discipline.
- Correction: the survey suggests a form state type belongs in a Core-adjacent model file. [`AGENTS.md`](AGENTS.md:1) forbids Office types in Core. A pure model could move to Core. A form-bound state type must stay in AddIn. Default to AddIn until a reader proves the type is pure.

### Sequencing check

Survey sequence was C2, then C1 records, then C5 timings, then C3, then C4 last.

- C2 first: still valid as a quick win. It is not rank 2 by score.
- C1 records second: valid. Golden tests pin behaviour. Targeted baseline passes.
- C5 timings third: valid and now higher value. Hotspot rank 2 supports doing it early.
- C3 fourth: valid. Start with the main file. The State file is quiet and can wait.
- C4 last: superseded. C4 is now MONITOR. Do not sequence it as a refactor. Touch batch state only inside a future change.
- New entries between C5 and C3: [`ExcelWorkbookInitialiser.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:70), [`ExcelGanttRowInserter.cs`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:14), [`ExcelConfigCatalogueWriter.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48) and [`GanttRowValidator.cs`](src/GanttCreator.Core/GanttRowValidator.cs:32). Each needs a live-Office gate except the Core validator. [`GanttRowValidator.cs`](src/GanttCreator.Core/GanttRowValidator.cs:32) can go before the Office three.

### Final validated ranking

| Rank | File | Direction | Effort | Score |
|---:|---|---|---|---:|
| 1 | [`SceneBuilder.cs`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346) | Move request and refusal records to own files. Then split phases behind [`SceneBuilder.TryBuild()`](src/GanttCreator.Core/Scene/SceneBuilder.cs:346). Stay in Core. | 2 | 4.5 |
| 2 | [`GanttRefreshOrchestrator.cs`](src/GanttCreator.Office/GanttRefreshOrchestrator.cs:46) | Extract timings types first. Then extract pre-mutation writes. Keep [`IGanttRefreshOrchestrator`](src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:292) and step order unchanged. | 2 | 4.5 |
| 3 | [`RibbonStateService.cs`](src/GanttCreator.AddIn/RibbonStateService.cs:41) | Extract responsibilities from the main file one per pull request. Keep the Instance facade. Leave the quiet State file for later. | 3 | 3.0 |
| 4 | [`ExcelWorkbookInitialiser.cs`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:70) | Split sheet, table, config and anchor steps behind [`IWorkbookInitialiser`](src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:70). Office only. Live gate required. | 2 | 3.0 |
| 5 | [`ExcelGanttRowInserter.cs`](src/GanttCreator.Office/ExcelGanttRowInserter.cs:14) | Split parent decision, insert and regroup phases behind the existing port. Office only. Live gate required. | 2 | 3.0 |
| 6 | [`ExcelConfigCatalogueWriter.cs`](src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:48) | Split per catalogue table behind [`IConfigCatalogueWriter`](src/GanttCreator.Office/IConfigCatalogueWriter.cs:116). Office only. Live gate required. | 2 | 3.0 |
| 7 | [`GanttRowValidator.cs`](src/GanttCreator.Core/GanttRowValidator.cs:32) | Extract field pass and cross-row pass behind [`GanttRowValidator.Validate()`](src/GanttCreator.Core/GanttRowValidator.cs:40). Stay in Core. | 2 | 3.0 |
| 8 | [`ActivityPasteParser.cs`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:9) | Extract delimiter, header and role phases behind [`ActivityPasteParser.Parse()`](src/GanttCreator.Core/Paste/ActivityPasteParser.cs:24). Stay in Core. Do first as a quick win. | 1 | 2.0 |
| 9 | [`ExcelWorkbookRecovery.cs`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:24) | Extract column-visibility reapply and table creation helpers behind [`IWorkbookRecovery`](src/GanttCreator.Office/IWorkbookRecovery.cs:165). Office only. Live gate required. | 2 | 2.0 |
| 10 | [`RibbonStateService.State.cs`](src/GanttCreator.AddIn/RibbonStateService.State.cs:9) | Move the add-entity family enum to its consumer. Rest waits until churn rises. | 1 | 2.0 |

Ranks 4 to 7 tie at 3.0. Hotspot order breaks the tie. Rank 4 is 78,582. Rank 5 is 68,148. Rank 6 is 67,188. Rank 7 is 47,040.

### Validated counts

| Verdict | Survey | Validated | Change |
|---|---:|---:|---|
| REFACTOR | 14 | 10 | Five rows demote to MONITOR. One new row enters as REFACTOR. |
| MONITOR | 26 | 33 | Five demoted rows plus two new rows. |
| HEALTHY | 82 | 87 | Five new rows. |
| Total rows | 122 | 130 | Eight missing files now have verdicts. |

New rows are [`ExcelWorkbookRecovery.cs`](src/GanttCreator.Office/ExcelWorkbookRecovery.cs:24), [`ExcelParentChildMutator.cs`](src/GanttCreator.Office/ExcelParentChildMutator.cs:56), [`ExcelConfigCatalogueReader.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs), [`GanttCatalogues.cs`](src/GanttCreator.Core/GanttCatalogues.cs:22), [`ITextMetrics.cs`](src/GanttCreator.Core/Scene/ITextMetrics.cs), [`IExcelApplicationAdapter.cs`](src/GanttCreator.Office/IExcelApplicationAdapter.cs), [`IParentChildMutator.cs`](src/GanttCreator.Office/IParentChildMutator.cs) and [`IPlotAnchorRepairer.cs`](src/GanttCreator.Office/IPlotAnchorRepairer.cs).

### Explicit HEALTHY and do-not-touch confirmations

- [`GanttCatalogues.cs`](src/GanttCreator.Core/GanttCatalogues.cs:22) is HEALTHY. Do not touch it. [`AGENTS.md`](AGENTS.md:1) requires one code-owned catalogue.
- [`PasteEnums.cs`](src/GanttCreator.Core/Paste/PasteEnums.cs:6) is HEALTHY. Ten types in 208 LOC is a type-only catalogue.
- [`GanttCatalogueTokens.cs`](src/GanttCreator.Core/GanttCatalogueTokens.cs:11) is HEALTHY. Eight types in 524 LOC is a token catalogue.
- [`SceneSnapshot.cs`](src/GanttCreator.Core/Scene/SceneSnapshot.cs:7) is HEALTHY. Nested DTOs are the document shape.
- [`ShapeReconcilePlan.cs`](src/GanttCreator.Office/ShapeReconcilePlan.cs:116) is HEALTHY. Nine types in 320 LOC is one plan family.
- All Office port files with a refusal and outcome pair are HEALTHY. The four new port rows follow the same rule.
- [`ExcelParentChildMutator.cs`](src/GanttCreator.Office/ExcelParentChildMutator.cs:56) is MONITOR, not HEALTHY. Size warrants watching. Pipeline cohesion forbids splitting now.
- [`ExcelShapeWriter.cs`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) parts are MONITOR as a group. Per-file size is healthy. Type size warrants watching.

### Candidates under the score threshold

- [`ExcelShapeWriter.cs`](src/GanttCreator.Office/ExcelShapeWriter.cs:74) group: 1.3. No change is worth its cost now.
- [`ThemeSettingsForm.cs`](src/GanttCreator.AddIn/ThemeSettingsForm.cs:59) group: 1.3. No change is worth its cost now.
- [`GanttRibbon.Callbacks.cs`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:7): 1.0. No change is worth its cost now.
- [`ExportPngCommand.cs`](src/GanttCreator.AddIn/ExportPngCommand.cs:360): 1.0. No change is worth its cost now.
- [`ExcelParentChildMutator.cs`](src/GanttCreator.Office/ExcelParentChildMutator.cs:56): 0.5. No change is worth its cost now.

NEXT: Code mode takes rank 8 first as a quick win, then ranks 1 and 2. Architect mode owns any boundary question. This mode re-reviews after the first slice lands.
