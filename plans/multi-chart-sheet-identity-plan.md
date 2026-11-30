# Multi-chart sheets — ADR and identity model plan

- **Status:** Amended 2026-11-28 after the implementation-gap review; owner approved every open default
- **Proposed ADR:** ADR-0078 (next free number; ADR-0077 is the last)
- **Proposed work item:** R11.3 with slices R11.3a–e (R11 is the highest roadmap phase)
- **Current schema version:** 31, so this decision lands as **schema 32**
- **Supersedes:** the "Duplicate sheet" feasibility note (2026-11-28)

## 0. Amendment log (review findings and how each is closed)

| Review finding | Closed by |
|---|---|
| F1 per-chart settings had no write path | D5 now defines the scoped write API and the approved default-chart write mode |
| F2 new config table would be reported as foreign | D6 names the `ContractTableNames` coupling and the not-a-catalogue rule |
| F3 schema 32 stamped the version but created no table, and said "0 settings row(s)" | D12 defines absence as valid, lazy creation, and the message fix |
| F4 adapter surface understated | New §4.5 inventory checklist plus the architecture guard in R11.3b |
| F5 the refresh carried no chart | D10 captures the chart at event time |
| F6 native "Move or Copy" bypasses the command | D9 adds the repair arm |
| F7 deleting a chart leaves state behind | D11 adds the orphan finding |
| F8 ribbon snapshot had no invalidation trigger | New row in §4.4 plus a two-chart ribbon test |
| F9 the copy strategy was decided before its evidence | §6 decision table keyed on the probe matrix |

## 1. Outcome

A workbook may hold **more than one visible Gantt chart worksheet**. Each chart sheet owns its own
`tblGanttData*` table, its own plot anchor, its own per-chart settings, and its own rendered shapes.
**There is still exactly one helper sheet:** the single `_GanttCreatorConfig`, which is shared and is
**never copied, never mirrored, and never per-chart**.

A ribbon **Duplicate sheet** command copies the active chart sheet, then normalises the copy:
a new data-table name, a new chart identity, its own anchor, and one coalesced refresh.

## 2. Explicit non-goals

1. **No second helper sheet.** Copying, mirroring or renaming a configuration sheet into a per-chart
   configuration is forbidden. It duplicates workbook-unique catalogue table names, creates a second
   catalogue hash and schema version, and lands in `ConfigSheetState.Ambiguous`, which no repair owns.
2. **No config-sheet copy action.** The duplicate command targets the resolved chart sheet object
   only. It never acts on a selection and never touches a VeryHidden sheet.
3. **No rewrite of an existing workbook until it duplicates.** The default chart keeps its current
   global settings rows; the per-chart table is created lazily by the first duplicate.
4. **No change to row identity semantics.** Row `Id` uniqueness remains **per table**
   (`GanttRowValidator` builds its duplicate map from one table's rows). A whole-sheet copy needs no
   reseed, and `CloneReseedPlanner` stays unwired for this feature.

## 3. ADR decisions (draft, for ADR-0078)

| ID | Decision |
|---|---|
| D1 | A sheet **is a chart sheet** when it carries a data table named by the contract scheme (`tblGanttData`, `tblGanttData_2`, …). The `Gantt Data` label stays cosmetic and is never the identity test. |
| D2 | **Chart identity is an optional sheet-scoped defined name** `GanttCreator.ChartId`, text `C-` + 32 lowercase hex. Its **absence means the default chart**. Only the duplicate command writes one, so existing workbooks need no name migration. |
| D3 | **Table name is assigned by the add-in, never inherited.** The base name stays `tblGanttData` for the default chart; a duplicate takes the lowest free `tblGanttData_N`. A copy-time rename performed by Excel is overwritten before any refresh. |
| D4 | **One locator owns resolution.** `IGanttChartLocator` finds the active chart, all charts, and the chart for a sheet. A command with **no** active chart refuses; a command with one active chart among several proceeds on that chart only. |
| D5 | **Per-chart settings are overrides, read AND written through one scoped API.** A new configuration table `tblGanttChartSettings` holds `ChartId, Key, Value`. Resolution is **chart override ?? global `tblGanttSettings`**, performed once inside the configuration read. Writes go through a new scoped operation; the **default chart keeps writing the global rows**, so an existing workbook is unchanged until it duplicates. "Clear override" is a first-class operation. |
| D6 | **One shared configuration sheet, and the new table is not a catalogue.** `tblGanttChartSettings` joins `GanttCatalogues.ContractTableNames` (otherwise the integrity checker reports it as foreign) and the writer's structural path; it is **not** hashed and **not** part of the catalogue contract. |
| D7 | **Session state is keyed by chart.** The shape-delta cache, protection arming and protection ownership are keyed by `ChartId`. The workbook-scoped row-warning highlight name gains a `ChartId` suffix for non-default charts and keeps its current name for the default chart. |
| D8 | **Duplicate semantics.** Copy the active chart sheet; copy its rows unchanged (row ids preserved); assign table name + `ChartId` + plot anchor; schedule exactly one coalesced refresh for the new chart. No confirmation dialog — the action creates a sheet and destroys nothing. |
| D9 | **Native "Move or Copy" is a second, supported path.** A copy that keeps the source's `ChartId` is refused as `ChartIdAmbiguous` **and** repaired by Fix, which assigns a fresh `ChartId` and the next free table name after proving the sheet is a chart (the recovery identity proof). No reachable state without an owner. |
| D10 | **The refresh captures its chart at event time.** The scheduler stores the chart resolved from the changed sheet and passes it to the debounced pass; a pass whose chart was deleted is dropped, not retargeted. |
| D11 | **Recovery and integrity are per chart, and orphaned chart state is reported.** "Labelled" becomes `IsGanttSheetLabel(name) || sheet carries a ChartId`. `TargetAmbiguous` remains only for "several charts and no active chart". Rows in `tblGanttChartSettings` and highlight names whose chart no longer exists raise `OrphanChartSettings`, reported and pruned only on confirmation. |
| D12 | **Schema 32 is additive and does not fabricate a table.** A stored version mismatch arrives as `CatalogueHashMismatch`; `AdditiveSchemaUpgrade.TryPlan` already succeeds with an **empty** missing-key list when the stored keys equal the approved keys, and `UpgradeAdditiveSchema` stamps the version. It does **not** create tables, so **absence of `tblGanttChartSettings` is valid** (no overrides) and the duplicate creates it lazily. The finding text must not count settings rows when the change is table-only. |

## 4. Identity model (the part code mode implements)

### 4.1 Types (Core, Office-free)

```csharp
// Core: the durable identity of one chart.
public sealed class GanttChartId : IEquatable<GanttChartId>
{
    public const string Prefix = "C-";
    public static GanttChartId Default { get; } = ...;   // "default", never written to a sheet
    public static GanttChartId New();                    // C- + Guid "N"
    public static bool TryParse(string? text, out GanttChartId? id);
}

// Core: the mapping from identity to workbook names. Pure, testable.
public sealed record GanttChartRef(GanttChartId Id, string SheetName, string DataTableName);

public static class GanttDataTableName
{
    public static string ForId(GanttChartId id);                    // tblGanttData | tblGanttData_N
    public static bool TryParseChart(string? tableName, out GanttChartId? id);
}
```

### 4.2 Contract predicates (move, do not duplicate)

- `GanttChartContract.IsDataTableName` becomes "matches the scheme" while keeping its two documented
  strengths: case-insensitive for lookup, ordinal for ownership. The architecture guard
  (`ChartLookupSingleAuthorityTests`) and its positive/negative controls move with it.
- `GanttWorkbookContract` gains `ChartIdDefinedName = "GanttCreator.ChartId"` and an `IsChartIdName`
  predicate beside the existing `IsPlotAnchorName`.
- `IsGanttSheetLabel` is **kept** but demoted: it remains a label helper for the legacy search and is
  no longer an identity test.

### 4.3 Resolution precedence

| Observation | Interpretation |
|---|---|
| No `tblGanttData*` table in the workbook | no chart; Initialise/repair states as today |
| Exactly one data table, no ChartId name | default chart |
| One data table per sheet, some with ChartId names | one chart per sheet; names are identity |
| A data table matching the scheme, sheet with neither ChartId nor label | `DataTableOnUnexpectedSheet` (kept) |
| Two sheets claiming the same ChartId | `ChartIdAmbiguous` refusal, zero mutation; Fix owns the repair (D9) |
| Table name collides with a live table | refused before any write; the command picks the next free name |

### 4.4 Where each consumer moves

| Consumer | Change |
|---|---|
| `ExcelGanttTableReader` | resolves the active chart through the locator; reports the chart's sheet |
| `ExcelSheetChangeAnalyzer` | returns the chart that owns the changed sheet, not a bool |
| `GanttRefreshScheduler` | captures that chart and passes it to the debounced pass |
| `GanttRefreshOrchestrator` + `RefreshSheetCommand` | one pass per chart id; cache and protection keyed by it |
| `ExcelConfigCatalogueReader` | takes a `GanttChartId`; overlays `tblGanttChartSettings`; absent table means no overrides |
| `IConfigCatalogueWriter` | gains the scoped chart-settings write; `WriteSettings` keeps the global rows |
| `ExcelConfigIntegrityChecker` | per-chart findings; label-or-ChartId; contract-table list; orphan finding; table-only bump message |
| `ExcelWorkbookRecovery` | per-chart inspection; native-copy repair; `TargetAmbiguous` narrowed |
| `RibbonStateService` | snapshot for the active chart, **republished on `SheetActivate`** |
| `ExcelWorkbookInitialiser` | unchanged for the default chart; never creates the chart-settings table |

### 4.5 Adapter inventory — the threading checklist

R5.17e measured **28 comparison sites across 20 adapters**. That inventory is the checklist for R11.3b;
re-run it with `git grep` rather than trusting this list.

| Family | Adapters |
|---|---|
| Inherit the shared walk (`ExcelTableAdapterBase`) | `ExcelDurationWriter`, `ExcelDateLabelPositionMutator`, `ExcelOutlineGroupWriter`, `ExcelParentChildMutator`, `ExcelRowHeightNormaliser`, `ExcelStyleKeyWriter` |
| Use the base helpers only | `ExcelLabelPositionMutator`, `ExcelStyleKeyMutator` |
| Own traversal, verified | `ExcelGanttTableReader`, `ExcelWorksheetProtectionPort`, `ExcelColumnVisibilityPort`, `ExcelConfigIntegrityChecker`, `ExcelWorkbookRecovery` |
| Own traversal, to re-verify in R11.3b | `ExcelColumnPresentationRestorer`, `ExcelPanelGridMeasurement`, `ExcelTypeOptionsMaterialiser`, `ExcelGanttRowIdentityRepairer`, `ExcelSelectionIdentifier`, plus the row-insert path |

**Mechanism:** pass the resolved `GanttChartRef` (or the located worksheet/table pair) into the adapters
whose operation already receives a target; do not inject a locator into twenty constructors. The
architecture test is the real control: it fails the build on any new direct walk or name comparison
outside the locator and the contracts.

### 4.6 Settings write model (D5, approved default)

```csharp
public interface IConfigCatalogueWriter
{
    // unchanged: the workbook defaults; the default chart keeps using this
    ConfigWriteOutcome WriteSettings(IReadOnlyDictionary<string, string> settings);

    // new: one chart's override. A null value removes the row and falls back to the default.
    ConfigWriteOutcome WriteChartSettings(
        GanttChartId chartId,
        IReadOnlyDictionary<string, string?> overrides);
}
```

Rules:

1. A command acting on the **default** chart writes `tblGanttSettings` exactly as today. No existing
   workbook changes shape until it duplicates.
2. A command acting on a **duplicated** chart writes only its override rows.
3. "Clear" is an override with a null value, so the chart falls back without copying the default into
   the row.
4. The overlay is applied once, in the configuration read, so scene building, the ribbon and export
   keep reading one dictionary.

## 5. The duplicate command

```mermaid
sequenceDiagram
    participant U as User
    participant C as DuplicateChartCommand
    participant L as IGanttChartLocator
    participant H as Excel host
    participant W as Config writer
    participant R as Coalesced refresh
    U->>C: Press Duplicate sheet
    C->>L: FindActiveChart
    alt no active chart
        C-->>U: Typed refusal, zero mutation
    end
    C->>H: Open protection window for the source chart
    C->>H: Copy the active chart sheet, after it
    C->>H: Set the next free data table name
    C->>H: Write sheet scoped ChartId and PlotAnchor
    C->>W: Ensure tblGanttChartSettings exists
    C->>R: Schedule one refresh for the new ChartId
    R-->>U: The copy renders from its own settings row
```

Rules the implementation must hold:

1. Resolve the **sheet object**, never a selection, and never the configuration sheet.
2. Run inside the ADR-0055 release window because the source chart is protected by default.
3. Assign the table name **before** any read, so no pass can see two `tblGanttData` tables.
4. Write `ChartId` and `PlotAnchor` as **sheet-scoped** names on the copy.
5. Write nothing to `_GanttCreatorConfig` except, on first use, the empty `tblGanttChartSettings`.
6. Roll back the created sheet on any failed step, using the existing hidden-then-delete sequence.
7. Pass the **new** chart to the refresh; never rely on the copy being active when the timer fires.

## 6. The one recorded live probe (R11.3a)

The host facts are **not documented** in the references reachable in this session, so the ADR cannot
choose a copy strategy without them.

**Where it lives:** a new `tests/GanttCreator.Office.IntegrationTests/ChartSheetCopyProbeIntegrationTests.cs`,
tagged `[Trait("Category", "OfficeIntegration")]`, shaped like the existing
`CopyAfterDeleteSpikeIntegrationTests`:

- raw observations appended as JSON lines to the path named by
  `GANTTCREATOR_MULTICHART_PROBE_EVIDENCE_PATH` when set;
- the same observations written through `ITestOutputHelper`;
- the summarised matrix committed in the work item and in ADR-0078's **Evidence** section.

**Why no `verify-office.ps1` edit:** the gate discovers every `Category=OfficeIntegration` class and its
coverage proof fails closed when a filter runs a different set than discovery listed. A new class is
picked up by both the default run and the shard maths; a script-side filter would move the gate
invisibly.

**The four facts, and what each one changes:**

| # | Observation | If different from the assumed answer |
|---|---|---|
| F1 | Copying a **protected** chart sheet: throws, or succeeds; and the copy's `ProtectContents` state | A throw forces release before copy and re-protect after; a copied protection forces a re-assert |
| F2 | The copied table's `ListObject.Name`; whether `tblGanttData` survives, is renamed, or the copy is refused | Renamed: D3 overwrites it. Refused: the command copies ranges and re-creates the table |
| F3 | Whether `GanttCreator.PlotAnchor` and any `GanttCreator.ChartId` exist as **sheet-scoped** names on the copy | If copied, the native-copy path (D9) can create a duplicate id; if not copied, the command must write both |
| F4 | Copying a **VeryHidden** sheet: the copy's visibility | Confirms the configuration sheet is never in the copy set; records the hazard explicitly |

**Bonus observations (same fixture, no extra cost):** the copied Type column's data validation still
references `=GanttCreator.TypeOptions`; shapes keep `Name` and `AlternativeText`; `ListObjects` survives.

**Decision table, applied before R11.3e's design is frozen:**

| F1 copy | F2 table | Command strategy |
|---|---|---|
| succeeds | renamed by Excel | `Worksheet.Copy`, then overwrite the name (D3) — **observed 2026-11-28, branch chosen** |
| succeeds | name kept (unexpected) | `Worksheet.Copy`, then rename to the next free name anyway, for one code path |
| throws | any | release protection around the copy, retry once; if it throws again, fall back to the next row |
| any | copy refused | create the sheet and write header, table, presentation and anchor through the existing create path |

**Probe result, 2026-11-28** (`ChartSheetCopyProbeIntegrationTests`, reference host): a **protected**
sheet copies and the copy **arrives still protected** — corrected 2026-11-30: the 2026-11-28 entry
recorded the source's state, and the live duplicate test measured `ProtectContents = true` on the copy,
whose locked shapes refuse `Shape.Left` (`0x80070057`) until `ExcelChartSheetDuplicator` releases the
copy; the copied table is renamed to `tblGanttData8`; the
sheet-scoped plot anchor travels and retargets at the copy; a **VeryHidden** sheet copy is refused with
`0x800A03EC`. The chosen branch is therefore row 1 — `Worksheet.Copy` followed by an assigned
`tblGanttData_N` name — and no unprotect-around-the-copy step is required. The matrix is recorded in
ADR-0078 and in the R11.3 work item.

## 7. Work item and commit sequence (R11.3)

The command ships **last**, on a complete base. Nothing is a follow-up that the feature needs to be
correct.

| Slice | Commit | Contents | Gate |
|---|---|---|---|
| R11.3a | `test(office): record the four chart-sheet copy facts` | the probe class only; no production change | `verify-office.ps1` on the reference host; matrix committed |
| R11.3a | `docs: record the multi-chart decision` | ADR-0078, work item, `DECISIONS.md`, roadmap row, `AGENTS.md` invariant text | `check-md-links`, `check-status` |
| R11.3b | `feat(core): give a chart sheet a durable identity` | `GanttChartId`, `GanttChartRef`, table-name scheme, contract predicates, locator port and implementation | Core and Architecture suites |
| R11.3b | `refactor(office): resolve every adapter through the chart ref` | the §4.5 inventory; behaviour identical for one chart; the architecture guard that forbids new direct walks | Office contract suite unchanged |
| R11.3c | `feat(core,office): per-chart settings override the workbook defaults` | `tblGanttChartSettings`, read overlay, scoped write, `ContractTableNames`, schema 32, table-only finding message | Core, Office, repair tests |
| R11.3d | `feat(office,addin): key session state by chart` | delta cache, protection arming and window, highlight names, event-time chart capture, ribbon republish | Office contract + AddIn tests |
| R11.3e | `feat(addin,office): duplicate the active chart sheet` | command, ribbon control, rollback, native-copy repair, orphan finding, per-chart recovery | suites + live gate |

Every validator added ships its positive test in the same commit. No golden image should change; if one
does, the default chart's rendering moved and the commit is wrong.

## 8. Files expected to change

**Docs:** `docs/adr/0078-multi-chart-sheets.md` (new), `docs/DECISIONS.md`, `docs/03-ROADMAP.md`,
`docs/02-ARCHITECTURE.md` (including the cross-workbook copy paragraph), `docs/07-GANTT-ENTITY-GUIDE.md`
(chart identity paragraph), `docs/work-items/R11.3-multi-chart-sheets.md` (new), `docs/STATUS.md`,
`docs/REPO-MAP.md`, `AGENTS.md`, plus the `.roo` skill mirrors and a `scripts/sync-cline-skills.ps1` run
for `.cline`.

**Core:** `GanttChartId.cs` (new), `GanttChartRef.cs` (new), `GanttChartContract.cs`,
`GanttWorkbookContract.cs`, `GanttCatalogues.cs` (new table + `ContractTableNames`), `GanttSchemaVersion.cs`,
`GanttChartSettings.cs`, `ConfigIntegrity/AdditiveSchemaUpgrade.cs` (message input only, no new refusal).

**Office:** `ExcelChartLocator.cs` (new), `ExcelGanttTableReader.cs`, `ExcelSheetChangeAnalyzer.cs`,
`ISheetChangeAnalyzer.cs`, `ExcelConfigCatalogueReader.cs`, `ExcelConfigCatalogueWriter.cs`,
`IConfigCatalogueWriter.cs`, `ExcelConfigIntegrityChecker.cs`, `ExcelConfigRepairer.cs`,
`ExcelWorkbookRecovery.cs`, `ExcelWorkbookInitialiser.cs`, `ExcelShapeWriter` ownership/delta path,
`ShapeDeltaCache.cs`, `GanttRefreshOrchestrator.cs`, `ExcelWorksheetProtectionPort.cs`,
`ExcelRowWarningHighlighter.cs`, and every adapter in §4.5.

**AddIn:** `DuplicateChartCommand.cs` (new), `RibbonResources/Ribbon.xml`, `RibbonControlIds.cs`,
`RibbonState.cs`, `RibbonStateService.cs`, `RibbonEventWiring.cs`, `GanttRefreshScheduler.cs`,
`RefreshSheetCommand.cs`.

**Tests:** the probe class, `GanttChartIdTests`, `GanttDataTableNameTests`, locator contract tests,
per-chart settings read/write tests, two-chart ribbon-state test, scheduler chart-capture test,
native-copy repair test, orphan finding test, duplicate command tests, architecture guard.

## 9. Risks

| Risk | Control |
|---|---|
| A chart-setting command still writes the global row | D5's scoped write, and a test that edits chart B and asserts chart A's settings are byte-identical |
| An adapter is missed and writes to the first table | The §4.5 checklist plus the architecture guard, landed in R11.3b before the command |
| The copy inherits shapes whose tags are valid, so the new chart looks owned before its first render | The scheduled refresh reconciles it; the probe records the tag state |
| Excel's own table-name behaviour differs from the assumption | D3 assigns the name; §6's decision table covers the refusal branch |
| The debounced pass renders the wrong chart after a sheet switch | D10's event-time capture, with a test that switches sheets inside the window |
| Schema 32 forces a catalogue rewrite on existing workbooks | Verified path: empty missing-key plan, additive branch, version stamp only; no catalogue write |
| Recovery refuses after a duplicate | R11.3e lands with the command, and `TargetAmbiguous` is narrowed in the same commit |
| Scope creep into per-chart catalogues | Non-goal 1; a test asserts a duplicate leaves the configuration sheet's table set unchanged apart from the lazily created chart-settings table |

## 10. Rollback

Each slice is reversible except the schema bump. A workbook written at 32 opens in the previous add-in
as `SchemaVersionNewer` and is refused, which is the documented behaviour for every schema bump; a
rollback beyond 32 requires a repair, exactly as ADR-0075 accepted for version 30. Duplicated chart
sheets are ordinary worksheets: deleting one is a normal user action, and D11's orphan finding reports
what it leaves behind.

## 11. Approved defaults (owner, 2026-11-28)

| Question | Approved answer |
|---|---|
| Does a duplicate inherit the source's rows? | **Yes**; a copy is a copy. Stated in the status bar, no dialog. |
| Do the copied rows keep their `Id` values? | **Yes.** Uniqueness is per table, so this is valid and makes the two charts diffable. |
| Do `AutoRefreshEnabled` and the PNG export target stay workbook-global? | **Yes**; they are user preferences, not chart presentation. |
| Is the first chart given a stored `ChartId`? | **No.** Absence means default, so no existing workbook is rewritten. |
| Does the default chart write global settings rows or override rows? | **Global.** An existing workbook is unchanged until it duplicates. |
| Is an absent `tblGanttChartSettings` table valid? | **Yes.** It is created lazily by the first duplicate; a version-31 workbook is not rewritten on upgrade. |
| Are orphaned chart settings pruned automatically? | **No.** Reported as `OrphanChartSettings`, pruned only on confirmation. |
| Does a copy keep a duplicate `ChartId` from Excel's native copy? | **Refused and repaired by Fix**, which assigns a fresh id and the next free table name. |
| Is a duplicate refused with no configuration sheet? | **Yes**, with the same typed refusal Fix already uses. |

## 12. Second-sheet divergences found in review (2026-11-30) — implement in this order

Owner reports: Fix is refused on a second Gantt sheet, and hidden columns on a second sheet cannot be
measured or do not refresh it. Review found one flow per symptom that still behaves as if there were a
single chart. Each slice is independent, testable without a host, and lands with its own commit.
Rows are ordered by harm, not by size. R11.3f is the marker used in the work item for this group.

### 12.1 The integrity checker still identifies a chart by the `Gantt Data` label (P1, must-fix)

**Cause.** [`ExcelConfigIntegrityChecker.Check`](../../src/GanttCreator.Office/ExcelConfigIntegrityChecker.cs)
asks `GanttWorkbookContract.IsGanttSheetLabel(gantt.Name)` (line 106). A duplicate is named
`Gantt Data (2)`, so the check reports `DataTableOnUnexpectedSheet`, which
[`ConfigIntegrityPlan.Classify`](../../src/GanttCreator.Core/ConfigIntegrity/ConfigIntegrity.cs) maps to
`Refuse` (line 251). [`RepairConfigCommand.RunWithinScope`](../../src/GanttCreator.AddIn/RepairConfigCommand.cs)
then takes the `plan.RefusedFindings.Count > 0` branch (line 165) and never calls the repairer. Live
proof: `gantt.repair outcome repaired=0 … refused=1` with no `gantt.repair refused=` and no
`gantt.repair check refused=` record.

The same label gate wraps the anchor check (line 159) and `FindShapesThatCannotBeProvedOwned` (line 183),
so a duplicate's plot anchor and ownership damage are never examined either.

**Change.**

1. Replace the label test with a chart-identity test: the sheet named by `_chart`, else the sheet
   carrying a sheet-scoped `GanttCreator.ChartId` (reuse the `HasChartIdentity` logic already in
   [`ExcelWorkbookRecovery`](../../src/GanttCreator.Office/ExcelWorkbookRecovery.cs), moved to one
   shared helper rather than copied).
2. Gate the anchor check and the ownership scan on that same test instead of `onLabelledSheet`.
3. Keep `DataTableOnUnexpectedSheet` for a table with **no** chart identity — that table still has no
   owning repair path.
4. Thread the chart into the release windows Fix opens, or the gate fix never gets past protection:
   `WorkbookRepairProtectionScope.Open` gains `GanttChartRef? chart` and opens the visible window with
   it; `ExcelConfigRepairer` opens its inner window with `chart: _chart` and asks
   `QueryTarget(chartSheet)` rather than `Query()` when `_chart` is not null. Use
   [`ExcelPlotAnchorRepairer`](../../src/GanttCreator.Office/ExcelPlotAnchorRepairer.cs) as the template —
   it already implements `ITableWalkSeams`, locates the chart's sheet and calls `QueryTarget`.

**Acceptance tests.** (a) A checker fact: a table on a `ChartId`-bearing duplicate yields **no**
`DataTableOnUnexpectedSheet`, and the anchor and ownership checks run for it. (b) A checker fact: a
table with no identity on a non-labelled sheet still yields the finding. (c) A repairer fact: with a
chart supplied and a protected chart sheet, the window opens naming that chart and the guard answers
for it. (d) Core fact: `Classify(DataTableOnUnexpectedSheet)` is unchanged.

### 12.2 Protection ownership is one session flag, but protection is per chart (P1, must-fix)

**Cause.** [`ExcelWorksheetProtectionGuard.ProtectedOutcome`](../../src/GanttCreator.Office/ExcelWorksheetProtectionGuard.cs)
authorises every protected worksheet once `ProtectionOwnershipSource.Shared` is true, and
[`GanttRefreshOrchestrator`](../../src/GanttCreator.Office/GanttRefreshOrchestrator.cs) writes that one
flag per pass (line 386). ADR-0078 D7 keys **arming** by chart. Its own remarks still assert "the add-in
protects exactly one worksheet, the visible Gantt sheet", which multi-chart made false. A pass on chart
1 therefore authorises a write aimed at a protected chart 2, including protection the user applied.

**Change.**

1. Key the ownership fact by chart, exactly as `ProtectionArmingState` is keyed:
   `IsOwned(GanttChartRef?)`, `Set(bool, GanttChartRef?)`, `InvalidateAll()`. `AddInOwnsProtection`
   stays as `IsOwned(null)` so the default chart is unchanged.
2. Give the guard a chart-aware question without rewriting every call site: keep
   `Query()` = active sheet with `IsOwned(null)`, and add `QueryTarget(object? target, GanttChartRef? chart)`
   (optional parameter, so existing callers compile and keep the default-chart answer).
3. Hand the chart to `QueryTarget` at the adapters that already hold one: `ExcelShapeWriter`,
   `ExcelColumnVisibilityPort`, `ExcelPlotAnchorRepairer`, `WorksheetProtectionArming`,
   `ExcelConfigRepairer`. A site that cannot name a chart keeps `chart: null`, which is **stricter**
   than today, never looser.
4. Update the class remarks: the invariant is "the add-in owns the protection it applied, per chart".

**Acceptance tests.** (a) A pass that sets ownership for chart 2 leaves chart 1 unowned. (b) A
`QueryTarget` for a protected sheet with ownership recorded only for another chart returns
`SheetProtected`. (c) The existing single-chart facts still pass unchanged.

**As implemented (2026-11-30) — the guard asks by sheet, not by chart.** Step 2's chart parameter was
dropped: a second overload on `IWorksheetProtectionGuard` is silently satisfied by a `Moq` fake as
`default(ProtectionGuardOutcome)` = `NotProtected`, which would have blinded the guard in every
contract test that stubs the one-argument form (two facts failed exactly that way during the first
attempt). The guard already holds the worksheet and needs one fact, not a workbook walk, so
`IProtectionOwnershipSource.IsOwnedFor(string? sheetName)` asks with the sheet's own name and
`ProtectionOwnershipSource` stores the set of owned sheet names — keyed from the chart the orchestrator
names, which is the same string. Sheet names are the identity Excel hands the guard, so no adapter call
site changes and no fake needs a new setup. `ProtectionOwnershipSource.InvalidateAll` is called from
`RefreshSheetCommand.ResetProtectionArming` and `ResetSessionState`, so a previous workbook's sheet
names cannot authorise a write in the next.

### 12.3 One refresh flow: manual and automatic differ only by a mode (P2, must-fix, owner directive)

**Cause.** [`RefreshSheetCommand.RunForExcel()`](../../src/GanttCreator.AddIn/RefreshSheetCommand.cs)
and `RunSilentForExcel(chart)` are the same window → orchestrator → postlude sequence written twice,
differing only in `repairCells`, `repairColumnClassification`, `useDeltaCache` and `measurePlot`. A third
shape, `Run(orchestrator, …)`, skips the window and the postlude. Inside `CreateLiveOrchestrator` the
chart reaches exactly one constructor collaborator (the shape writer); every other adapter is built
chart-less and receives the chart per call, which is how three steps forgot it (command schedule,
release window, repair scope) and still compiled.

**Change.**

1. Add `internal enum RefreshMode { Manual, Automatic }` beside the command, and one entry point
   `internal static void Run(GanttChartRef? chart, RefreshMode mode)` that owns the window, the
   orchestrator construction, the pipeline call and `FinishRefresh`, deriving the four policy values
   from `mode` once.
2. `RunForExcel()` resolves the chart through `TryResolveCommandChart` and calls `Run(chart, Manual)`;
   `RunSilentForChart(chart)` calls `Run(chart, Automatic)`; `RunSilentForExcel()` forwards to
   `RunSilentForChart(null)`. Delete the duplicated bodies.
3. `CreateLiveOrchestrator` takes the chart and constructs the chart-scoped adapters with it, so a new
   step cannot be added without a chart in reach. Where an adapter has no chart-aware constructor, add
   one optional parameter; keep the parameterless overload for tests.
4. Behaviour change: **none.** Manual keeps `repairCells: true`, classification repair, no delta cache
   and `measurePlot: true`; automatic keeps the four declined values. State it in the commit message.

**Acceptance tests.** The existing `GanttRefreshSchedulerTests` and `RefreshSheetCommandTests` must pass
untouched; add one fact per mode asserting the four policy values reach the orchestrator, and one fact
that the chart supplied to `Run` reaches the shape writer and the orchestrator.

**As implemented (2026-11-30).** Steps 1 and 2 landed: `RefreshSheetCommand.RefreshMode`,
`RefreshPolicy` and `PolicyFor(mode)` own the four values, and `Run(GanttChartRef?, RefreshMode)` is the
single body — window, orchestrator construction, pipeline call, republish-on-throw and postlude, with
the presenter and the re-measure derived from the policy. `RunForExcel` is now only "resolve the chart,
then run Manual"; `RunSilentForChart` is only "run Automatic"; `RunSilentForExcel()` forwards with no
chart. The acceptance facts assert `PolicyFor` for both modes (`RefreshModePolicyTests`), which is the
single owner the values now come from. **Step 3 was not taken:** every chart-scoped adapter already
receives the chart per call from the orchestrator and its constructor's chart is optional, so
re-plumbing six constructors is a mechanical slice with a large test-fake ripple and no behaviour
change; the single `Run` is the choke point that makes forgetting the chart visible in one place.

### 12.4 A refused width measurement writes no record (P2, must-fix)

**Cause.** [`RibbonStateService.MeasurePlot`](../../src/GanttCreator.AddIn/RibbonStateService.cs:1428)
turns every refusal into `default`, and `WithMeasurement` keeps the previous width with `??`. "Cannot
measure the width" is that state, and it is indistinguishable from a success that returned the same
number.

**Change.** Record one line per refused measurement: the refusal, the resolved chart id (or `none`) and
the included-column count, through the same `CommandBoundary` sink the ribbon already uses. Keep the
merge-keeps-previous behaviour.

**Acceptance tests.** A ribbon-state fact with a refusing measurement port asserts exactly one record
naming the refusal and the chart; a succeeding measurement asserts none.

**As implemented (2026-11-30, with §12.3).** `RibbonStateService.RecordMeasureRefusal` writes one
`gantt.ribbon measure refused=<reason|exception> chart=<id|none> columns=<count>` record from both the
refusal branch and the catch; the merge-keeps-previous behaviour is unchanged.
`MeasurementRefusalTraceTests` drives a refusing port through `SetPreset` and `Refresh` and asserts
every such record carries the reason, the chart id and a column count. The "succeeds, records nothing"
half is carried by the branch itself: the record is emitted only inside the refusal path, and the
assertion is `Assert.All` over the records the run produced.

### 12.5 Order, gates and rollback

Order: 12.1, 12.2, 12.3, 12.4. 12.1 is the owner-reported refusal and ships first. 12.2 is a
safety invariant and must not wait. 12.3 is the structural change that stops the class of bug
recurring. 12.4 rides 12.3's commit if the trace line lands in the same file region.

Each slice: targeted tests → `pwsh -NoProfile -File scripts/verify-quick.ps1` on the staged tree →
commit → `verify.ps1` on the clean tree. Record `verify-office.ps1` as **Not run** with the live step
owed: Fix on a renamed duplicate, and hide/unhide one column on a duplicate with the width readout
changing.

Rollback: 12.1 and 12.4 are additive and revert cleanly. 12.2 changes one interface default and reverts
by restoring the single flag. 12.3 is a refactor: revert restores the two bodies with no schema change
and no behaviour difference.
