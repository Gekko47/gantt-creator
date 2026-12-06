# ADR-0078 — More than one Gantt chart sheet, with one shared configuration

- **Status:** Accepted (owner-approved 2026-11-28; the copy-mechanics evidence matrix is required before
  R11.3e's design freeze)
- **Date:** 2026-11-28
- **Work item:** [R11.3](../work-items/R11.3-multi-chart-sheets.md)
- **Plan:** [multi-chart-sheet-identity-plan.md](../../plans/multi-chart-sheet-identity-plan.md)
- **Related:** ADR-0007 (catalogues), ADR-0008 (destructive-command policy), ADR-0011 (safe repair),
  ADR-0019 (shape ownership), ADR-0029 (schema versions), ADR-0055 (add-in-owned protection),
  ADR-0058 (active-sheet gating), ADR-0065 (zero visible columns), ADR-0066 (probe-before-decision
  precedent), ADR-0073 (additive settings repair); R5.17 §12, R5.17e, R5.17f

## Context

The product has shipped under one invariant: **exactly one visible worksheet plus one
`xlSheetVeryHidden` `_GanttCreatorConfig`**. That invariant was never about the number one for its own
sake. It protected three things:

1. one catalogue authority (types, styles, metrics, label options, settings);
2. one chart identity, so every adapter could answer "which table is the Gantt table" by name;
3. one place where protection, caching and row-state live.

A second chart sheet is a natural request — a programme and its sub-programme, an as-planned and an
as-built view, or a summary and a detailed chart — and the repository has been preparing for it
deliberately. The plot anchor is already sheet-scoped so a second chart needs no name migration
([`GanttWorkbookContract.PlotAnchorDefinedName`](../../src/GanttCreator.Core/GanttWorkbookContract.cs));
the initialiser already applies Excel's `" (n)"` suffix to a colliding label
([`ExcelWorkbookInitialiser.ResolveAvailableLabel`](../../src/GanttCreator.Office/ExcelWorkbookInitialiser.cs));
the data-table identity comparison already has one owner, described in its own remarks as "the seam the
single-chart locator (R5.17e) grows from"
([`GanttChartContract`](../../src/GanttCreator.Core/GanttChartContract.cs)); and the ribbon already
gates chart commands on the active sheet (ADR-0058). R5.17 §12 recorded the verdict that more than one
chart is **possible but is a product-contract and schema change**, and R5.17e deliberately left the
locator type unwritten until a second chart existed.

Nine facts in the current code decide the shape of the answer. Each was read, not assumed:

| Fact | Evidence |
|---|---|
| Table lookup is exact-name and first-match across the workbook | [`ExcelTableAdapterBase.TryLocateTable`](../../src/GanttCreator.Office/ExcelTableAdapterBase.cs); [`GanttChartContract.IsDataTableName`](../../src/GanttCreator.Core/GanttChartContract.cs) |
| Sheet identity is the exact `Gantt Data` label, so `Gantt Data (2)` is treated as damage | [`GanttWorkbookContract.IsGanttSheetLabel`](../../src/GanttCreator.Core/GanttWorkbookContract.cs); [`ExcelConfigIntegrityChecker`](../../src/GanttCreator.Office/ExcelConfigIntegrityChecker.cs) |
| Chart settings are one workbook-scoped row set | [`GanttCatalogues.Settings`](../../src/GanttCreator.Core/GanttCatalogues.cs) |
| Settings writes merge into that one table | [`ExcelConfigCatalogueWriter.WriteSettings`](../../src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs) |
| A non-contract table on the configuration sheet is reported as foreign | [`ExcelConfigIntegrityChecker.FindForeignConfigTables`](../../src/GanttCreator.Office/ExcelConfigIntegrityChecker.cs); [`GanttCatalogues.ContractTableNames`](../../src/GanttCreator.Core/GanttCatalogues.cs) |
| The shape-delta cache holds one signature map and one layout fingerprint | [`ShapeDeltaCache`](../../src/GanttCreator.Office/ShapeDeltaCache.cs); [`GanttRefreshOrchestrator`](../../src/GanttCreator.Office/GanttRefreshOrchestrator.cs) |
| Protection arming, ownership and the release window are session-global | [`RefreshSheetCommand`](../../src/GanttCreator.AddIn/RefreshSheetCommand.cs) |
| Row-warning highlights persist in a workbook-scoped name keyed only by row and column | [`ExcelRowWarningHighlighter`](../../src/GanttCreator.Office/ExcelRowWarningHighlighter.cs) |
| Recovery refuses more than one labelled sheet | [`ExcelWorkbookRecovery`](../../src/GanttCreator.Office/ExcelWorkbookRecovery.cs) |

Two consequences follow. First, a naive copy produces a workbook that the add-in does not recognise and
cannot repair. Second, **the configuration sheet cannot be mirrored**: duplicate table names are not
allowed in a workbook — Microsoft Support, "Rename an Excel table", retrieved 2026-11-28: "Use unique
table names — Duplicate names aren't allowed … if you enter 'Sales' but already have another name called
'SALES' in the same workbook, you'll be prompted to choose a unique name" — so a second configuration
sheet would force Excel to rename `tblGanttTypes`,
`tblGanttStyles`, `tblGanttMetrics`, `tblGanttSettings` and `tblGanttConfig`; it would also be a second
helper sheet and a second catalogue hash, which [`ConfigSheetLocator`](../../src/GanttCreator.Core/ConfigSheetLocator.cs)
classifies `Ambiguous` — a state no repair path owns.

The question this ADR answers is therefore not "can a sheet be copied" but "what is a chart, how is it
identified, and what stays shared".

## Decision

**D1 — A chart is a data table, not a label.** A worksheet is a chart sheet when it carries a table
named by the contract scheme (`tblGanttData`, `tblGanttData_2`, …). The `Gantt Data` label becomes
cosmetic. This is the only rule that survives a user rename and a copied sheet.

**D2 — Identity is an optional sheet-scoped defined name.** `GanttCreator.ChartId` holds `C-` plus 32
lowercase hex. **Absence means the default chart**, so no existing workbook is rewritten on open and
the first chart needs no id at all.

**D3 — The add-in assigns table names; it never inherits one.** The default chart keeps `tblGanttData`;
a duplicate takes the lowest free `tblGanttData_N`. Whatever name Excel gives a copied table is
overwritten before any pass runs.

**D4 — One locator owns resolution.** `IGanttChartLocator` answers the active chart, all charts, and the
chart for a sheet. A command with no active chart refuses; a command with one active chart among several
proceeds on that chart only. **"Active" means the sheet the user is on carries the chart — there is no
"only chart in the workbook" fallback**, because that fallback let a command on a blank sheet edit a
chart the user was not looking at (owner report 2026-11-30).

**D5 — Per-chart settings are overrides, read and written through one scoped API.** A new table
`tblGanttChartSettings` holds `ChartId, Key, Value`; resolution is chart override ?? global
`tblGanttSettings`, applied once in the configuration read. Writes use a scoped operation, and the
**default chart keeps writing the global rows** (owner default, 2026-11-28), so nothing changes for an
existing workbook until it duplicates. "Clear override" is a first-class write, not a copy of the
default.

**D6 — One configuration sheet, and the new table is not a catalogue.** `tblGanttChartSettings` joins
`GanttCatalogues.ContractTableNames` and the writer's structural path, because a table outside that list
is reported as foreign; it is not hashed and not part of the catalogue contract.

**D7 — Session state is keyed by chart.** The shape-delta cache, protection arming and protection
ownership are keyed by `ChartId`; the workbook-scoped highlight name gains the chart id for non-default
charts and keeps its current name for the default chart.

Arming at open is per chart: a workbook opened on a non-chart sheet arms a chart when the user
first enters it, not every chart at open, and ownership is recorded for exactly the chart whose
sheet was released and re-protected (R5.26).

**D8 — Duplicate means copy the sheet and normalise it.** Rows are copied unchanged and keep their `Id`
values, because uniqueness is enforced per table
([`GanttRowValidator`](../../src/GanttCreator.Core/GanttRowValidator.cs)) and a copy that rescrambles
ids would be a different chart, not a copy. The command assigns the table name, writes `ChartId` and
`PlotAnchor`, ensures the chart-settings table exists, and schedules exactly one coalesced refresh for
the **new** chart. No confirmation: it creates a sheet and destroys nothing.

**D9 — Native "Move or Copy" is supported, not just tolerated.** A copy that keeps the source's
`ChartId` is refused as `ChartIdAmbiguous` **and** repaired by Fix, which assigns a fresh `ChartId` and
the next free table name after proving the sheet is a chart. No reachable state is left without an
owner.

**D10 — The refresh captures its chart at event time.** The scheduler stores the chart resolved from the
changed sheet and passes it to the debounced pass. A pass whose chart no longer exists is dropped, never
retargeted to whatever is active when the timer fires.

**D11 — Recovery and integrity are per chart, and orphaned state is reported.** "Labelled" becomes
label-or-`ChartId`. `TargetAmbiguous` remains only for several charts with no active chart. Chart
settings rows and highlight names whose chart is gone raise `OrphanChartSettings`, reported and pruned
only on confirmation (ADR-0008).

**D12 — Schema 32 is additive and does not fabricate a table.** A stored version mismatch arrives as
`CatalogueHashMismatch`; `AdditiveSchemaUpgrade.TryPlan` already succeeds with an empty missing-key list
when the stored keys equal the approved keys, and `UpgradeAdditiveSchema` stamps the version without
rewriting a catalogue. It creates no table, so **an absent `tblGanttChartSettings` is valid** (no
overrides) and the first duplicate creates it. The finding text stops counting settings rows when the
change is table-only.

## Consequences

- **The always-on contract changes when the behaviour changes, not before.** `AGENTS.md`,
  `docs/02-ARCHITECTURE.md` and `docs/07-GANTT-ENTITY-GUIDE.md` are amended in R11.3b, the first slice
  that makes two charts possible. Until then the product is single-chart and the contract must keep
  saying so. The cross-phase compatibility matrix row "one visible Gantt sheet" changes with R11.3e.
- **`Gantt Data (2)` becomes a legitimate name**, and the exact-label test stops being identity. The
  `DataTableOnUnexpectedSheet` finding survives for a table on a sheet with neither label nor `ChartId`.
- **A duplicate is cheap for the user and expensive for the code.** The command is small; the locator
  threading touches the 28 comparison sites across 20 adapters R5.17e measured, and an architecture
  test becomes the control that keeps a new direct walk from creeping back.
- **Schema 32 is a version stamp, not a migration.** A version-31 workbook reports a confirmation-free
  additive repair; no catalogue is rewritten, and no table is created until a duplicate needs it.
- **Native copies gain a repair owner** instead of leaving a refusal the user cannot clear.
- **The configuration sheet stays single and is never part of a copy.** Two helper sheets remain
  unrepresentable, not merely discouraged.
- **The four host behaviours are now measured, not assumed** (2026-11-28): a protected chart sheet
  copies and **the copy comes back still protected** — the R11.3a probe recorded the source's state,
  not the copy's, and the live duplicate test of 2026-11-30 measured `ProtectContents = true` on the
  copy, whose locked shapes then refuse `Shape.Left` with `0x80070057` until the duplicator releases
  it; Excel renames the copied table with a bare digit, the sheet-scoped plot anchor travels and
  retargets at the copy, and a VeryHidden sheet cannot be copied
  at all. See Evidence.

## Alternatives considered

- **Mirror the configuration sheet per chart.** Rejected: workbook-unique catalogue table names,
  a second helper sheet, and `ConfigSheetState.Ambiguous` with no repair owner.
- **Use the sheet name as identity.** Rejected: user-renamable, and the exact-label test is precisely
  what refuses a legitimate copy today.
- **Store the chart id in a configuration table row.** Rejected: the chart must be identifiable before
  the configuration is read, because recovery runs when the configuration is missing or renamed.
- **Give the first chart a stored id.** Rejected by owner default: it would rewrite every existing
  workbook for no behavioural gain.
- **Make every chart write override rows.** Rejected by owner default: the default chart keeps writing
  the global rows, so an existing workbook is untouched until it duplicates.
- **Auto-prune orphaned chart settings.** Rejected: destructive, and ADR-0008 requires a confirmation.
- **Decide the copy strategy from documentation alone.** Rejected: the four host behaviours are not
  documented in the references reachable here. ADR-0066's pattern — record a matrix, then decide — is
  the repository's own precedent.

## Evidence

**Verified code facts** are the nine rows in Context, each with a file and line.

**Probe matrix — recorded 2026-11-28** by `ChartSheetCopyProbeIntegrationTests` on the reference host,
one passing `Category=OfficeIntegration` run (`sourceProtected=true` in the record):

| # | Fact | Recorded answer | Design affected |
|---|---|---|---|
| F1 | Copying a protected chart sheet: throws or succeeds, and the copy's protection state | **Copied**; the copy reports `ProtectContents = true` and refuses `Shape.Left` until released (re-measured 2026-11-30; the 2026-11-28 entry recorded the source, not the copy) | D8: the duplicator releases the copy before returning; the refresh's arming pass protects it again |
| F2 | The copied table's name, and whether the copy is refused | **Renamed to `tblGanttData8`** — a bare digit, not the `_N` scheme; the copy itself is not refused | D3 confirmed: the command assigns the next `_N` name and never inherits Excel's |
| F3 | Whether `GanttCreator.PlotAnchor` and `GanttCreator.ChartId` exist on the copy as sheet-scoped names | **Anchor travels**, `='Gantt Data (2)'!$T$3`, correctly retargeted at the copy; **no `ChartId`** (none was written) | D2: the command writes the new `ChartId`; the anchor may be re-asserted, never re-pointed |
| F4 | A copied VeryHidden sheet's visibility | **Copy refused**, `0x800A03EC` | D6 and non-goal 2 confirmed and strengthened: a mirrored configuration sheet is not merely forbidden, it is impossible |

Bonus observations from the same run: the copied sheet carries no shapes after Initialise alone (the
refresh renders), and the copied table has no body row, so the Type column's data validation has no
cell to report on. Both are consequences of the empty scratch workbook, not of the copy.

The command strategy is a four-branch decision table keyed on F1 and F2, written in the plan's §6. The
matrix must be in the work item before R11.3e's design is frozen.

**Reference check — Microsoft Learn, retrieved 2026-11-28.** The `Worksheet.Copy` reference documents
placement (`Before`/`After`), the new-workbook default, that the copy retains `Name` and `CodeName`, and
that a hidden `After` sheet with nothing visible following it copies after the last visible sheet.
"Manage Excel worksheets with the JavaScript API" documents that a copied worksheet's name takes the UI's
numbered suffix (for example `MySheet (2)`) — the same rule `ResolveAvailableLabel` applies, and the
reason `Gantt Data (2)` must be a legal chart name. Neither reference says **anything** about list
objects, worksheet-scoped defined names, data validation or worksheet protection. That silence is why
F1–F4 are recorded as unknowns rather than resolved from documentation, and why the probe precedes the
design freeze.
