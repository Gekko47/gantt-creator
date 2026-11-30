# Multi-chart sheets — implementation gap register (2026-11-30)

Reviewed against [`plans/multi-chart-sheet-identity-plan.md`](multi-chart-sheet-identity-plan.md),
[`docs/adr/0078-multi-chart-sheets.md`](../docs/adr/0078-multi-chart-sheets.md), and
[`docs/work-items/R11.3-multi-chart-sheets.md`](../docs/work-items/R11.3-multi-chart-sheets.md).
Scope: the mutation and read paths one charter faces at run time, not the whole repository.
Evidence is file + line from this tree; no command output is claimed beyond the suites named at
the end.

## What already matches the plan (no action)

- D1/D2/D3: `tblGanttData*` scheme, optional sheet-scoped `ChartId`, add-in-assigned table names.
- D4 locator and the "no active chart refuses" rule.
- D6: `tblGanttChartSettings` is a contract table, not hashed.
- D7: delta cache, protection arming/ownership, and highlight names are chart-keyed.
- D8: one coalesced refresh per duplicate; no confirmation dialog.
- D9: `ChartIdAmbiguous` + Fix repair.
- D10: scheduler captures the chart (`GanttRefreshScheduler._pendingChart`), resolves the changed
  chart, and drops a pass whose chart was deleted.
- D11: recovery is per chart; orphan settings are reported and pruned on confirmation.
- D12: schema 32 is additive and does not fabricate the settings table.

## Gaps, ranked by harm

### G1 — Per-chart settings can never be written (D5, R11.3c). Must-fix.
`IConfigCatalogueWriter.WriteChartSettings` is called only by
[`ExcelOrphanChartSettingsPruner`](../src/GanttCreator.Office/ExcelOrphanChartSettingsPruner.cs).
Every settings command still calls `WriteSettings`, which writes the global `tblGanttSettings`
rows. Result: editing a duplicated chart's title/scale/margin changes chart 1 too, and a chart
override can never exist except by hand. This is the plan's core R11.3c outcome and the risk
table's first row ("A chart-setting command still writes the global row").
**Fix:** every settings write resolves the active chart; the default chart keeps the global
write, a non-default chart goes through `WriteChartSettings` with null values for clears. The
ribbon settings service is the single choke point (`RibbonStateService.TryWriteSettings` and the
dialog writes).

### G2 — Duplicate runs outside the release window (plan §5 rule 2). Must-fix.
[`DuplicateChartCommand.RunForExcel`](../src/GanttCreator.AddIn/DuplicateChartCommand.cs) calls
the duplicator directly; it never opens `RefreshSheetCommand.OpenProtectionWindow()`. The
duplicator's guard refuses a protected active sheet, so the command only works when the chart
lock is off. The plan explicitly requires the ADR-0055 window.
**Fix:** open the chart-scoped window in `RunForExcel` before `Run`, exactly as an automatic
pass does, and add a command fact that the window opener is invoked.

### G3 — Duplicate does not ensure the empty chart-settings table (plan §5 rule 5). Must-fix with G1.
The duplicated workbook inspected on 2026-11-29 has no `tblGanttChartSettings`; the plan says the
duplicate creates it on first use. With G1 fixed, the first scoped write creates it; until then
the step is missing and the writer's lazy path is untested from the command.
**Fix:** after a successful copy, when the source chart is non-default, call the scoped writer
with an empty map (the same "no rows for this chart" write the pruner uses). Test: duplicate
then read the catalogue and assert the table exists and is empty.

### G4 — Ten adapters still take the first contract table (D4, plan §4.5). Must-fix.
Verified `chart: null` / uncharted `TryLocateTable` in:
`ExcelStyleKeyWriter`, `ExcelDurationWriter`, `ExcelRowHeightNormaliser`,
`ExcelOutlineGroupWriter` (refresh-pass writes); `ExcelColumnPresentationRestorer`,
`ExcelColumnVisibilityPort`, `ExcelPanelGridMeasurement`, `ExcelTypeOptionsMaterialiser`,
`ExcelGanttRowIdentityRepairer`, the row-insert path; and `ExcelSheetChangeAnalyzer`'s
`ShouldAutoRefresh` verdict. On chart 2's pass they read or write chart 1. Two of the original
eleven (parent/child and date-label mutators) and the shape writer are already fixed.
**Fix:** pass the chart from the orchestrator/command into each adapter, following
`ExcelWorksheetProtectionPort.FindGanttWorksheet(sheets, chart)`; a null chart keeps the
first-match overload so single-chart behaviour is unchanged.

### G5 — The generic protection window is chart 1's window. Must-fix with G4.
`RefreshSheetCommand.OpenProtectionWindow()` opens the window with `chart: null`. Add Row,
Collapse/Expand Groups and the Type heal therefore release and re-protect chart 1 while the user
edits chart 2; a protected chart 2 refuses those writes. (Move/Promote/Remove already resolve the
active chart for their mutator but still open this generic window.)
**Fix:** add a chart parameter to `OpenProtectionWindow` and pass the active chart from each
command.

### G6 — The approved duplicate status-bar sentence is missing. Should-fix.
Plan §11: the copy inherits rows, "stated in the status bar, no dialog".
`DuplicateChartCommand` reports nothing on success.
**Fix:** one `RibbonStatusBar`/`WriteStatusBar` sentence on success, cleared by the normal status
policy.

### G7 — The duplicator does not write `PlotAnchor` (plan §5 rule 4). Should-fix.
The code writes only `ChartId`; the probe observed the anchor travelling. It works, but the plan
step is unimplemented and no test asserts the copy's anchor after a non-probe duplicate.
**Fix:** assert the copy's `PlotAnchor` points at the copy in the live duplicate test; write it
only if the assertion fails (one code path, no double write).

### G8 — Probe F1 evidence is wrong about the copy's protection. Should-fix (docs).
The plan/ADR record "a protected sheet copies and the copy arrives unprotected". The live test of
2026-11-30 protects the source, duplicates it, and the adapter now releases the copy; the probe
never measured the copy's state independently. The duplicator's original doc comment repeated the
false claim.
**Fix:** amend ADR-0078's evidence row and the plan §6 result to record that the copy keeps the
source's protection, and that the adapter releases it.

### G9 — `.roo`/`.cline` and entity-guide drift. Should-fix (docs).
Plan §8 requires the entity guide's chart-identity paragraph; the `.cline` skill was regenerated
and the `.roo` mirror refreshed, but the entity-guide paragraph was not verified in this review.
**Fix:** check `docs/07-GANTT-ENTITY-GUIDE.md` for the chart-identity paragraph; add it, run
`sync-cline-skills.ps1`, commit with the `.cline` view.

## Fix log

- **G7 + G8 + G9 — fixed (2026-11-30, thirteenth increment).** The live duplicate test asserts the
  copy's sheet-scoped `PlotAnchor` refers to the copy's own anchor cell; ADR-0078 F1 and plan §6
  record that a copy keeps the source's protection until the duplicator releases it; the entity
  guide gains the "One chart per table" paragraph and the `.cline` views were regenerated.
  Work item:
  [`docs/work-items/R11.3-multi-chart-sheets.md`](../docs/work-items/R11.3-multi-chart-sheets.md).
- **G4 — fixed (2026-11-30, twelfth increment).** The five write/measure ports take an optional
  chart; the orchestrator, the row-insert path, Add Row, Collapse/Expand groups and the ribbon's
  column-visibility and plot measurement pass it, and the change analyzer resolves a duplicated
  sheet's chart before answering. Fact:
  `A_pass_handed_a_chart_threads_it_into_every_reader_writer_port`. Work item:
  [`docs/work-items/R11.3-multi-chart-sheets.md`](../docs/work-items/R11.3-multi-chart-sheets.md).
- **G2 + G5 + G6 — fixed (2026-11-30, eleventh increment).** `OpenProtectionWindow` takes the
  chart being edited and every caller passes the one it resolved; the duplicate command opens
  the window for its source chart inside a `using` scope before the copy and states the copy in
  the status bar on success. Facts: five duplicate-command facts. Work item:
  [`docs/work-items/R11.3-multi-chart-sheets.md`](../docs/work-items/R11.3-multi-chart-sheets.md).
- **G1 + G3 — fixed (2026-11-30, tenth increment).** `GanttWorkbookSettings` classifies the
  three workbook-global preferences; `RibbonStateService.WriteSettingsForActiveChart` writes
  presentation keys as the active chart's override and keeps the default chart on the global
  rows; the chart-title and hidden-column writes use it; `DuplicateChartCommand` takes a writer
  and prepares the copy's empty table. Facts: `GanttWorkbookSettingsTests`,
  `PerChartSettingsWriteTests`, three duplicate-command facts and the live
  `A_duplicate_prepares_the_copys_empty_settings_table`. Work item:
  [`docs/work-items/R11.3-multi-chart-sheets.md`](../docs/work-items/R11.3-multi-chart-sheets.md).

## Fix order (one commit per group, gates after each)

1. **G1 + G3** — per-chart settings write path (service choke point, duplicate lazy table,
   positive tests for override/clear/default).
2. **G2 + G6** — duplicate window and status sentence.
3. **G5 + G4** — chart-scoped protection window, then the adapters in the plan's §4.5 order.
4. **G7** — anchor assertion (write only if needed).
5. **G8 + G9** — evidence and docs corrections, `.cline` regeneration.

Every step runs the targeted suites, then `verify-quick.ps1`, commit, and `verify.ps1` on the
clean tree. The uncommitted row-command fix already staged in the working tree (chart forwarded
to the eight edit commands; `verify-quick` PASS 330.4 s) is committed first, as it belongs to G4.
