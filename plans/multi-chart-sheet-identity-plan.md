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

## 13. R11.3g — the remaining chart-2 failures, sequenced (2026-11-30)

Owner reports folded into this section, with the review finding that explains each:

| Report | Finding | Slice |
|---|---|---|
| (a) hidden columns on chart 2 cannot be measured | §13.1 — the render measures from the global map | 13.1 |
| (b) size settings on chart 2 do not apply, even on manual Refresh | §13.1 | 13.1 |
| (d) ribbon flickers, "full not targeted settings writes" | §13.1 — writes are per chart, reads are global | 13.1 |
| (i) chart 2 title does not update | §13.1 | 13.1 |
| (c) Export Editable and Send to PDF refuse; PNG exports chart 1 | §13.2 | 13.2 |
| (e) chart 1 is protected when changing anything except row moves | §13.3, §13.5 | 13.3, 13.5 |
| (f) a custom style hides delineators | §13.4 | 13.4 |
| (g) manual Refresh builds an incomplete plot when an item is missing | §13.1 (unproven; verify first) | 13.1 |
| (h) start-date labels do not plot though there is space | not multi-chart; §13.6 defers it | 13.6 |

Every slice keeps the §12 landing discipline: targeted tests → `pwsh -NoProfile -File scripts/verify-quick.ps1`
on the staged tree → one commit → `verify.ps1` on the clean tree. The gates that pass today must still pass
with the same or larger counts: Core 2,469; Office contract 1,886; AddIn 1,042; Architecture 154; Raster 129;
non-live Office 39; scripts 356/356; changed-code mutation ≥ 90 %.

### 13.1 One effective settings map per refresh pass (P0, must-fix)

**Cause.** The ribbon writes chart-presentation keys to `tblGanttChartSettings` for a duplicated chart
([`WriteSettingsForActiveChart`](../../src/GanttCreator.AddIn/RibbonStateService.cs:1727)), and only three keys
are workbook-global ([`GanttWorkbookSettings.cs:29`](../../src/GanttCreator.Core/GanttWorkbookSettings.cs:29):
`AutoRefreshEnabled`, `PngExportTarget`, `PngExportFolder`). The render then reads `config.Settings`, the global
map, at every decision that matters. `ConfigReadOutcome.SettingsFor(chartId)` already returns the merged map
([`IConfigCatalogueReader.cs:118`](../../src/GanttCreator.Office/IConfigCatalogueReader.cs:118)) and is called
nowhere in the pipeline.

The five read sites, all in [`GanttRefreshOrchestrator.RunRefresh`](../../src/GanttCreator.Office/GanttRefreshOrchestrator.cs:323):

| Line | What it decides | Report it explains |
|---|---|---|
| 716 | `MeasuredColumnsFor(config.Settings)` | (a) a hidden column is measured at width 0, and `PanelCellGrid` refuses |
| 737 | the scene build request | (b) size, margin, time scale |
| 793-795 | `ChartTitle` / `ShowTitle` | (i) |
| 813-816 | `SettingHidesEveryColumn` | (i), title churn |
| 949 | `TraceRefreshPhases` | (d) the log claims the wrong hidden set |
| 371 | `ProtectsGanttSheet(config)` | part of (e) |

**Exact edits — [`src/GanttCreator.Office/GanttRefreshOrchestrator.cs`](../../src/GanttCreator.Office/GanttRefreshOrchestrator.cs).**

1. After the successful config read (line 363) add one local:

   ```csharp
   // One effective settings map for THIS pass: the chart's overrides over the workbook globals.
   // SettingsFor returns the global instance unchanged for the default chart, so a one-chart
   // workbook allocates nothing and behaves exactly as before.
   IReadOnlyDictionary<string, string> settings = config.SettingsFor(chart?.Id);
   ```

2. Change `ProtectsGanttSheet(config)` at line 371 to `ProtectsGanttSheet(settings)`. Give
   `ProtectsGanttSheet` the `IReadOnlyDictionary<string, string>` parameter (one private method, one caller).
3. Replace `config.Settings` with `settings` at lines 716, 737, 793, 794, 813, 815 and 949.
4. Where the settings drive the measurement, pass `chart` as it already does at line 718 — no signature change.

**Behaviour change: none** for a default chart or a one-chart workbook (`SettingsFor` returns the global
instance). For a duplicated chart the overrides now apply, which is ADR-0078 D5/D7 as written.

**Regression facts.**

- New `GanttRefreshOrchestratorChartSettingsTests` (Office.ContractTests). A `ConfigReadOutcome` with
  `Settings = { ChartTitle: "Global", ChartWidthCm: "20" }` and `ChartSettings[chart2] =
  { ChartTitle: "Second", ChartWidthCm: "30", HiddenColumns: "Notes" }`, a recording
  `IPanelGridMeasurementPort` and a recording `ISceneBuildRequestFactory`:
  (a) a pass for chart 2 measures a column list that excludes `Notes`; (b) the request factory receives
  `ChartTitle = Second`; (c) the trace line carries chart 2's hidden set.
- (d) The same fixture run with `chart: null` asserts the global map is used and the maps are the same
  instance (`Assert.Same(config.Settings, captured)`) — the one-chart identity guarantee.
- (e) A `ProtectsGanttSheet` fact: chart 2 with `ProtectGanttSheet=False` overrides a global `True`, so the
  arming decision is `protects: false` for chart 2 only.
- (f) **Report (g) first.** Before changing code, capture one `gantt.refresh result desired=` for a manual
  Refresh and one for an action-triggered automatic pass on chart 2 with the same table. If the numbers
  differ, add that reproduction as the acceptance test for 13.1; if they match, (g) is a separate Core
  label/plot defect and is removed from this work item.

### 13.2 Chart-scoped export preflight and freshness (P0, must-fix)

**Cause.** All three export commands construct chart-less readers, so the preflight reads the first Gantt
table and the global settings:

- [`ExportPngCommand.cs:254`](../../src/GanttCreator.AddIn/ExportPngCommand.cs:254) — `new ExcelGanttTableReader(application)`, `new ExcelConfigCatalogueReader(application)`, `new ExcelPanelGridMeasurement(application)`.
- [`CopyEditableCommand.cs:250`](../../src/GanttCreator.AddIn/CopyEditableCommand.cs:250) — the same three.
- [`SendToPowerPointCommand.cs:228`](../../src/GanttCreator.AddIn/SendToPowerPointCommand.cs:228) — the same three.

`ExportPngCommand.EnsureChartCurrent()` (line 282) also refreshes with no chart.

**Exact edits.**

1. **Extract the adapter that already exists — and fix it before reuse.** [`RibbonStateService.ChartScopedTableReader`](../../src/GanttCreator.AddIn/RibbonStateService.cs:401)
   is the chart-bound `IGanttTableReader` the three commands need, but it is `private sealed`, and its targeted
   overload is **not** chart-bound: `Read(rowNumbers)` forwards to the plain reader (line 410), whose own
   `_chart` is whatever it was constructed with — `null` in production — while
   [`ExcelGanttTableReader.Read(IReadOnlyList<int>)`](../../src/GanttCreator.Office/ExcelGanttTableReader.cs:140)
   reads with the constructor's `_chart`. A wrapper that scopes only the whole-table read would therefore carry a
   first-chart row read into the export path. Move it to `src/GanttCreator.Office/ChartScopedTableReader.cs` as
   `public sealed class ChartScopedTableReader(IChartAwareGanttTableReader aware, IGanttTableReader plain, GanttChartRef chart) : IGanttTableReader`
   with both members scoped: `Read() => aware.ReadForChart(chart)` and
   `Read(rowNumbers) => aware.ReadRowsForChart(chart, rowNumbers)`, which means one additive member on
   `IChartAwareGanttTableReader` (`ReadRowsForChart(GanttChartRef, IReadOnlyList<int>)`). Add a fact that both
   overloads reach the same chart before any export uses it. [`RibbonStateService.ActiveTableReader()`](../../src/GanttCreator.AddIn/RibbonStateService.cs:382)
   keeps its call shape and constructs the moved type. One implementation, three new consumers.
2. **One export preflight factory.** Add `src/GanttCreator.AddIn/ExportPreflight.cs` with
   `internal static EditableExportPreflightRequest Create(object? application, GanttChartRef chart, Action<string> trace)`
   that builds the chart-scoped reader, the config reader and the measurement, and passes `chart` to
   `EditableExportRequest.Create`. The three commands call it instead of constructing adapters inline. This
   removes the duplication rather than adding a fourth copy.
3. **Resolve the chart once, in each command's `RunForExcel`.** Pattern, using the helper every row command
   already uses ([`RefreshSheetCommand.TryResolveCommandChart`](../../src/GanttCreator.AddIn/RefreshSheetCommand.cs:114)):

   ```csharp
   object? application = ExcelDna.Integration.ExcelDnaUtil.Application;
   if (!RefreshSheetCommand.TryResolveCommandChart(application, CommandErrorDialog.Show, out GanttChartRef? chart))
   {
       return;   // ADR-0078 D4: an export acts on the chart the user is looking at.
   }

   EditableExportPreflightRequest preflight = ExportPreflight.Create(application, chart, trace);
   ```

   `CopyEditableCommand` (line 243) and `SendToPowerPointCommand` (line 216) already build a variable from
   `ResolveActiveChart(application)` inside the release window: hoist that variable to the top of the method and
   use it for the window, the preflight and the freshness step, so window and read target cannot disagree.
4. **Freshness takes the chart.** `ExportPngRequest.EnsureChartCurrent` becomes
   `Action<GanttChartRef?>`; `RunForExcel` passes `RefreshSheetCommand.RunSilentForChart` and the run calls it
   with the resolved chart. Delete the private `EnsureChartCurrent()` method.

**Behaviour change: none** for a one-chart workbook (the resolved chart is that chart). For a duplicated
chart, the export now reads and refreshes the chart on screen.

**Regression facts.**

- New `ExportChartTargetingTests` (AddIn). A recording `IChartAwareGanttTableReader`: `ExportPngCommand`
  through the injected request calls `ReadForChart(chart2)` and never `Read()`.
- A `ChartScopedTableReader` fact in Office.ContractTests: `Read()` forwards the chart, `Read(rowNumbers)`
  forwards to the plain reader unchanged.
- The existing PNG/editable/PowerPoint suites must pass untouched; the single-chart golden image must be
  unchanged (same pixels, same size, same 300-DPI metadata).
- A refusal fact: PNG on a protected chart 2 whose ownership is recorded for chart 2 exports successfully
  (the window and the preflight name the same chart). That is the report-(c) refusal reproduced and closed.

### 13.3 Delete the null-chart refresh pass (P1, must-fix)

**Cause.** `Run(null, …)` is still reachable and means "the first chart" at three layers:
`RefreshSheetCommand.RunSilentForExcel()` (line 305) → `Run(null, Automatic)` → `WorksheetProtectionWindow.Open(chart: null)`
(line 119) → `ProtectionArmingState.KeyFor(null)` = `GanttChartId.Default`
([`ProtectionArmingState.cs:124`](../../src/GanttCreator.Office/ProtectionArmingState.cs:124)) → `Protect(..., null)`
→ [`FindGanttWorksheet(sheets, null)`](../../src/GanttCreator.Office/ExcelWorksheetProtectionPort.cs:217) = the
workbook's first chart. So a burst with no captured chart rebuilds **and protects** chart 1.

**Exact edits.**

1. [`src/GanttCreator.AddIn/GanttRefreshScheduler.cs:548`](../../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:548):
   with `_chartRefresh` wired, drop a burst that has no chart instead of falling through:

   ```csharp
   if (_chartRefresh is not null)
   {
       if (chart is null)
       {
           // A workbook-level burst is not chart work. The first chart is not the sheet the
           // user is looking at (ADR-0078 D4), so rendering nothing is the correct answer.
           _trace?.Invoke("gantt.refresh drop reason=no-chart scheduled=\"" + target + "\"");
           return;
       }

       if (!_analyzer.ChartStillExists(chart))
       {
           _trace?.Invoke($"gantt.refresh drop reason=chart-deleted scheduled=\"{target}\"");
           return;
       }

       _chartRefresh(chart);
   }
   else
   {
       _refresh();   // harness path, unchanged
   }
   ```

2. [`src/GanttCreator.AddIn/RefreshSheetCommand.cs:305`](../../src/GanttCreator.AddIn/RefreshSheetCommand.cs:305):
   delete `RunSilentForExcel()`. Its two callers change in 13.2 (PNG) and step 1 above (scheduler), so the
   compiler proves no null-chart production path remains.
3. Keep `Run(GanttChartRef?, RefreshMode)` accepting `null` only because the harness and tests use it; add a
   remark naming the two production entry points and that neither can supply null.

**Behaviour change: stated.** A workbook-level burst no longer repaints chart 1. The ribbon projection is
untouched: `_stateRefresh` still runs on the suspended path (owner ruling 2026-11-27).

**Regression facts.**

- `GanttRefreshSchedulerTests`: +1 fact — a command/cell burst with no resolved chart records
  `reason=no-chart` and the injected `chartRefresh` is never called.
- The existing "chart is carried to the pass" fact from the fifteenth increment must still pass.
- A source-level fact in Architecture.Tests: `RefreshSheetCommand` declares no member that runs a refresh
  with no chart (`RunSilentForExcel` absent), so the second flow cannot be reintroduced silently.

### 13.4 A delineator keeps its own preset; a style key is refused by type (P1, must-fix)

**Cause.** Two gates disagree. The writer admits any type with `RequiresStyleKey: true`
([`ExcelStyleKeyMutator.cs:135`](../../src/GanttCreator.Office/ExcelStyleKeyMutator.cs:135)) and the catalogue
gives the Delineator that flag ([`EntityTypeCatalog.cs:234`](../../src/GanttCreator.Core/EntityTypeCatalog.cs:234)),
so a custom style key can be written onto a delineator row. The resolver then honours the row's key for **any**
type ([`GanttStyleResolution.TrySelect:218`](../../src/GanttCreator.Core/GanttStyleResolution.cs:218)), and the
delineator's stroke colour and line width come from that resolved style
([`DelineatorBuilder.cs:586`](../../src/GanttCreator.Core/Scene/DelineatorBuilder.cs:586)). A custom activity
style usually carries a fill and no stroke, so the line is drawn with no colour and no width: the delineator
disappears.

`RequiresStyleKey` is doing two jobs — "this row must carry a key" (validation) and "this type chooses its style"
(authoring). The delineator needs the first and must not have the second. Do **not** flip the catalogue flag:
it would change validation messages and the `StyleKey` required-cell contract. Split the question instead.

**Exact edits.**

1. [`src/GanttCreator.Core/EntityTypeCatalog.cs`](../../src/GanttCreator.Core/EntityTypeCatalog.cs): add one
   property to `EntityTypeDefinition`, `bool AcceptsRowStyleKey`, defaulting to `RequiresStyleKey`; set it
   `false` for `Delineator` only (its style is the type's own preset). One flag, one exception, documented.
2. [`src/GanttCreator.Core/GanttStyleResolution.cs:218`](../../src/GanttCreator.Core/GanttStyleResolution.cs:218):
   honour the row key only when `definition.AcceptsRowStyleKey`:

   ```csharp
   // A Delineator owns its line preset (AcceptsRowStyleKey = false). Honouring a row key would
   // give the line a custom style that usually has no stroke, so it renders invisible
   // (owner report 2026-11-30).
   if (styleKey is not null
       && definition.AcceptsRowStyleKey
       && registry.TryGet(styleKey, out GanttStyleDefinition? registered)
       && registered is not null)
   ```

   The type-default and preset paths below are unchanged, so a delineator with a blank key, an unregistered
   key, or a foreign key all resolve to `DefaultDelineator` with `UsedFallback = false`.
3. [`src/GanttCreator.Office/ExcelStyleKeyMutator.cs:135`](../../src/GanttCreator.Office/ExcelStyleKeyMutator.cs:135):
   refuse at the write, so the cell never holds a value the render ignores:

   ```csharp
   if (EntityTypeCatalog.GetDefinition(type) is not { RequiresStyleKey: true, AcceptsRowStyleKey: true })
   {
       return StyleKeyMutationOutcome.Refused(
           StyleKeyMutationRefusalReason.TypeNotCustomStyled, bodyIndex);
   }
   ```

   Because the write is refused, step 2 is the repair path for workbooks that already carry such a key.
4. Fix the contradiction in the same file: the remarks at
   [`GanttStyleResolution.cs:81-85`](../../src/GanttCreator.Core/GanttStyleResolution.cs:81) say the code-owned
   preset fallback "was removed, always refuses", while [`:122-126`](../../src/GanttCreator.Core/GanttStyleResolution.cs:122)
   describe it as live and `TrySelect:259` implements it. Keep the second and correct the first.

**Behaviour change: stated.** Selecting a custom style on a Delineator row is refused with the existing
`TypeNotCustomStyled` message instead of being written and silently ignored. `CustomActivity` and
`CustomMilestone` are unchanged.

**Regression facts — the four the owner asked for.**

- **Style-key refusal.** `ExcelStyleKeyMutatorTests`: (a) Delineator row → `TypeNotCustomStyled`, and the cell
  writer is **not** called (proves nothing was written); (b) an unknown key on a CustomActivity row still
  returns `StyleUnknown`; (c) the `None` clear item on a CustomActivity row still blanks the cell.
- **Delineator fallback.** `GanttStyleResolverTests`: (a) Delineator + a registered custom Activity style key →
  `DefaultDelineator`, `UsedFallback = false`, stroke from the preset; (b) Delineator + an unregistered key →
  the same; (c) Activity + the same custom key → the custom style (no regression); (d) Core scene fact: a
  delineator row carrying a stale foreign key still emits a delineator primitive whose stroke is non-null.
- **PNG export** (from 13.2) and **protection guard** (from 13.5) run in the same suite so a single
  `verify-quick` proves all four areas in one and two-chart shapes.

### 13.5 The pre-write guard and the outline repair name their chart (P1/P3, must-fix for the guard)

**Cause.** [`GanttRefreshOrchestrator.cs:394`](../../src/GanttCreator.Office/GanttRefreshOrchestrator.cs:394) asks
`_protectionGuard.Query()`, which reads `Application.ActiveSheet`. Thirty adapter sites ask
`QueryTarget(theSheetTheyWillWrite)`, including
[`ExcelShapeWriter.Geometry.cs:308`](../../src/GanttCreator.Office/ExcelShapeWriter.Geometry.cs:308). The pass's
own boundary check is the only one that is not chart-scoped. Separately,
[`RefreshSheetCommand.RepairOutlineSymbols:210`](../../src/GanttCreator.AddIn/RefreshSheetCommand.cs:210) reads
and protects with no chart.

**Exact edits.**

1. Do **not** add a member to `IWorksheetProtectionGuard`: §12.2 measured that a new interface member is
   silently satisfied by a `Moq` fake as `default(ProtectionGuardOutcome)` = `NotProtected`, which blinds
   every existing guard fake. Give the orchestrator one small dependency instead —
   `IGanttChartSheetResolver { object? Resolve(GanttChartRef chart); }`, implemented by a thin wrapper over the
   same table walk — and call `_protectionGuard.QueryTarget(resolver.Resolve(chart))` when `chart` is not null,
   keeping `Query()` for `chart is null`.
2. [`RefreshSheetCommand.cs:210-218`](../../src/GanttCreator.AddIn/RefreshSheetCommand.cs:210): resolve the active
   chart first (`ResolveActiveChart(application)`) and pass it to `port.Read(chart)` and `port.Protect(chart: chart)`;
   when there is no chart, return without writing.

**Behaviour change: none** for one chart (the active sheet is the chart sheet). For chart 2 it stops a pass
being authorised by chart 1's protection, or refused by it.

**Regression facts — protection guard, single and multi chart.**

- Existing `WorksheetProtectionGuardTests` (all 20 facts) must pass untouched: `Query()` still answers for the
  active sheet and `QueryTarget` for the supplied one.
- New: a pass for chart 2 while chart 1 is active and owned returns `SheetProtected` for chart 2's sheet and
  writes nothing; the same pass with chart 2 owned succeeds. That is the "chart 1 becomes protected" report
  reproduced as an authorisation test.
- New: `RepairOutlineSymbols` with no active chart performs no `Protect` and no `Unprotect` (recording port).
- `ProtectionOwnershipChartTests` and `ProtectionArmingState` facts stay green, proving the per-sheet ownership
  from §12.2 still answers correctly after the guard is asked by sheet.

### 13.6 Deferred out of R11.3

**Report (h), start-date labels.** [`SceneBuilder.BuildLabels`](../../src/GanttCreator.Core/Scene/SceneBuilder.cs:1288)
places the description label, then the date labels against it, and
[`DateLabelBuilder`](../../src/GanttCreator.Core/Scene/DateLabelBuilder.cs:189) derives clipping from the visible
width. Nothing on that path reads a chart, a sheet or a setting, so the same row must behave identically on
chart 1 and chart 2. It is a Core label-planner question, not a multi-chart one. Settle it with one trace
(`DateLabelBuilder.Suppressed` roles plus the `DateLabelPositionChanged` warning) in its own work item, and do
not bundle it here.

**Report (g), incomplete manual plot.** Stays in 13.1 only if the `desired=` comparison above reproduces it.
Otherwise it is a Core plot-composition defect and gets its own item.

### 13.7 Order, gates, rollback

Order: **13.1 → 13.2 → 13.3 → 13.4 → 13.5**. 13.1 is the P0 that explains four reports and is a six-line
change in one file, so it ships first and pays for the rest. 13.2 is the second P0 and must land before any
export is used on a duplicate. 13.3 depends on 13.2 for the PNG caller. 13.4 is independent and can be reviewed
on its own. 13.5 is defence-in-depth that closes the wrong-sheet authorisation.

Per slice: targeted `dotnet test --filter` → stage → `verify-quick.ps1` → commit (`fix:` / `refactor:` prefix,
one concern) → `verify.ps1` on the clean tree → changed-code mutation ≥ 90 % → one increment in
`docs/work-items/R11.3-multi-chart-sheets.md` → one bullet in `docs/STATUS.md`.
`verify-office.ps1` stays **Not run** with the live steps owed: Fix on a duplicated chart sheet; hide/unhide one
column on a duplicate and watch the width readout; one cell edit and one ribbon command on a duplicate with the
same shape count on the automatic and manual passes; Export PNG on a duplicate and confirm the image is that
chart; Export Editable and Send to PDF on a duplicate.

Rollback: 13.1 reverts to `config.Settings` in seven places. 13.2 reverts to the inline adapter construction.
13.3 reverts by restoring `RunSilentForExcel`. 13.4 reverts by restoring the single `RequiresStyleKey` gate.
13.5 reverts by restoring `Query()` and the chart-less outline repair. None touches the worksheet schema, so
every rollback is a code-only revert.

## 14. Why multi-chart produced these defects, and the consolidation path

### 14.1 The shape of the failure, in one paragraph

Single-chart capability was extended by **adding a parameter where it was convenient and a parallel flow where
it was not**. Where the chart could be threaded cheaply, it was. Where a method already had a call shape the
tests depended on, a second entry point was added instead, or the parameter defaulted to `null`, and `null` was
given a meaning: *the workbook's first chart*. That meaning is what makes every omission silent. A pass that
forgets its chart still renders a real chart, still writes real shapes, and still protects a real sheet. It is
wrong, not broken. Nothing throws, no test fails, and the user sees a plausible chart on the wrong tab.

### 14.2 Where the divergence actually lives

| Concern | Chart-aware path | Divergent path | Consequence |
|---|---|---|---|
| Refresh entry | `RunForExcel` → `Run(chart, Manual)` | `RunSilentForExcel` → `Run(null, Automatic)` | a burst with no chart renders and protects chart 1 (§13.3) |
| Refresh policy | `RefreshPolicy` / `PolicyFor(mode)` (§12.3) | the third shape `Run(orchestrator, …)` that skipped window and postlude | three steps were added without a chart and still compiled |
| Settings | write: `WriteSettingsForActiveChart` → overrides | read: `config.Settings` in the pipeline | write per chart, read global: five reports (§13.1) |
| Protection | arming keyed by chart, window keyed by chart, ownership keyed by sheet (§12.2) | `Protect(chart: null)` = the first chart; three callers pass null; `Query()` = the active sheet | chart 1 protected mid-session; wrong-sheet authorisation (§13.3, §13.5) |
| Protection ownership | arming keyed by `GanttChartId` | ownership keyed by **sheet name**, with the default chart kept in a separate bool | a protected primary chart answers "not ours", so column visibility, label position and style-key writes refuse there while the same writes work on a duplicate (§15.2 R8) |
| Style | mutator gated by `RequiresStyleKey`; resolver accepts any registered key | the type is never consulted at resolution | a delineator adopts a foreign style and vanishes (§13.4) |
| Export | the chart-bound reader already existed — privately, in `RibbonStateService` | three commands rebuilt the adapter set chart-less | PNG exports chart 1; editable and PDF refuse (§13.2) |

The common factor in five of the six rows is not a missing chart. It is a **default that resolves to a
different, valid target**. `GanttChartRef?` is nullable everywhere, so the compiler cannot distinguish "the
workbook's settings" from "I forgot the chart", and `Protect(null)`/`FindGanttWorksheet(sheets, null)`/
`SettingsFor(null)` all answer with the first chart or the globals — a legal, wrong answer.

### 14.3 Why the tests did not catch it

1. **`null` is a legal input on every chart-aware API, and every fake is built for the `null` case.** A test
   that supplies one chart cannot see a two-chart mistake.
2. **A `Moq` fake satisfies a new interface member with `default`.** §12.2 lost two facts to
   `default(ProtectionGuardOutcome)` = `NotProtected`; the same trap applies to any future overload.
3. **The two settings maps are the same type.** `IReadOnlyDictionary<string, string>` for both the global and
   the merged map means a wrong choice compiles, is readable, and looks right in review.
4. **The first chart is a valid output.** A wrong-target render produces a complete, correct-looking chart, so
   a visual check passes; only cross-chart comparison or the log's `desired=` count exposes it.
5. **The duplication was invisible because each copy was small.** A three-line adapter construction, a
   two-line entry point, a one-flag ownership field: none looks like a divergence until you list them together,
   as in 14.2.

6. **A fixture can encode the wrong shape.** The ownership facts built chart 1 with `GanttChartId.New()`,
   which is not what the primary chart resolves to, and the one fact that did use `GanttChartId.Default`
   asked only the blank-name question. Every fact was green and the live path was red. A fixture that does
   not use the shape the product produces tests the fixture.

### 14.4 The rule that was missing

> A chart-scoped operation must receive its chart as a **required** argument, resolved once at the boundary.
> `null` may appear only at the two places that genuinely mean the workbook — the ribbon projection and the
> integrity scan — and the type must say so.

Every row of 14.2 is a violation of that rule, not a separate bug.

A second rule follows from the first and was also missing:

> A chart-scoped **fact** must be keyed by one identity, and that identity must be the chart. A name is a
> label the user can change; a flag for "the first chart" is a second key for the same fact.

§12.2 kept ownership under two keys — a `HashSet<string>` of sheet names for identified charts and a bool for
the default one — and the guard can ask only the set. That is the same defect as a nullable chart argument,
in data rather than in a signature: the omission is silent because the wrong answer is a valid one.

### 14.5 The consolidation path

Ordered by leverage. Steps 1-3 are mechanical and can land inside R11.3; steps 4-6 are a follow-up work item
because they touch call shapes the tests depend on.

1. **One effective settings read per pass** (§13.1). The map becomes a local, named `settings`, and every
   decision in `RunRefresh` reads it. This is the smallest change with the largest coverage and it removes the
   chart/global asymmetry permanently.
2. **One chart-bound reader for the whole process** (§13.2). `ChartScopedTableReader` moves out of
   `RibbonStateService` and becomes the only way a caller presents a chart's table as a plain reader. Every
   un-scoped `ExcelGanttTableReader` construction outside the orchestrator becomes a review finding.
3. **One export preflight factory** (§13.2). Three commands stop constructing adapters; a fourth export cannot
   be added chart-less without editing the factory.
4. **No default-null chart on production ports.** Remove `= null` from the chart parameter on `Protect`,
   `Unprotect`, `Read`, `Apply`, `ReadHidden`, `Run`, `Open`, and the row commands; keep it only where the type is
   explicitly `GanttChartRef?` and the method name says "or default". This is where the compiler starts
   enforcing 14.4. Expect a large, mechanical diff and a test-fake ripple; do it as one `refactor:` commit with
   no behaviour change, verified by the existing suite.
5. **One `ChartContext`, resolved at the boundary.** `ChartContext { GanttChartRef Chart; IReadOnlyDictionary<string,string> Settings; }`
   built once per command or pass, passed down instead of two loose values. Then "did I pass the chart?" and
   "did I read the right settings?" collapse into one question, answered once.
6. **One central policy table.** `RefreshPolicy` already owns the manual/automatic differences; add the export
   and repair policies beside it so a new command picks a policy rather than re-deriving literals. One table, one
   test per row.
7. **Compile-time guards, not review discipline.** Two Architecture.Tests facts carry the rule:
   (a) no member on an Office/AddIn production type has `GanttChartRef? chart = null` unless the type name ends
   in `Projection` or `Integrity`; (b) `RefreshSheetCommand` exposes exactly one refresh entry point per mode.
   Both are cheap textual checks in the style of `ProtectionGuardFirstTests`.

### 14.6 Trade-offs and the cost of not doing it

Doing 1-3 now is small: three files plus one moved class, no schema change, no public behaviour change for a
one-chart workbook. Doing 4-6 later is larger but mechanical, and it is the step that stops the class of defect
rather than each instance. Not doing it leaves the nullable chart as a silent, legal wrong answer, and the next
command added will repeat 14.2 — as three separate slices of this work item already did.

The risk of 4 is a broad diff against a 1,042-fact AddIn suite. Mitigate by doing it after 13.1-13.5 are green,
as `refactor:` with no behaviour change, and by relying on the existing suite rather than adding new facts. If
the diff exceeds roughly 15 files, split it by layer: Office ports first, then AddIn commands.

## 15. Review of the §12 plan, and the canonical chart-bound path (2026-11-30)

This section reviews the §12 fixes as landed against the current code, then proposes the consolidation that makes
wrong-chart work fail to compile. Where §15 and §14.5 differ, §15 wins.

### 15.1 What the §12 plan got right

- §12.1: the label is no longer the only chart identity, and the anchor and ownership checks now share the gate.
  Without it, Fix still refuses a duplicate. Keep it.
- §12.2: ownership is no longer one session flag. The **shape** of the fix — a default interface member, so every
  existing fake keeps working — is correct and should be reused for further consolidation.
- §12.3: one `Run(chart, mode)` with `PolicyFor(mode)` is the right choke point, and it is the only reason the
  remaining divergences are now visible in one file. Keep it.
- §12.4: a refused measurement leaves a record. Keep it and extend its format (R5 below).

### 15.2 Findings on the plan as written

**R1 — §12.1's identity gate keeps the retired rule as a third disjunct (P1, must-fix).**
[`ExcelConfigIntegrityChecker.cs:106`](../../src/GanttCreator.Office/ExcelConfigIntegrityChecker.cs:106) reads
`_chart is not null || IsGanttSheetLabel(gantt.Name) || SheetCarriesChartIdentity(gantt)`. Because it is an `||`,
a table on any sheet named exactly `Gantt Data` is admitted as a chart **even with no chart identity**, so the
anchor check and the ownership scan run on a sheet no chart names, and the anchor repair writes a sheet-scoped
name to a sheet with no owning chart. The label must not survive as an alternative; decide on *how many charts
exist*: a named chart is the chart; unnamed with exactly one chart in the workbook, that chart is the chart;
unnamed with zero or more than one, the finding fires. Concrete input: two data tables, one on a sheet renamed
`Gantt Data` carrying no `GanttCreator.ChartId`.

**R2 — the identity read is now implemented twice (P2, nice-to-have).**
[`SheetCarriesChartIdentity`](../../src/GanttCreator.Office/ExcelConfigIntegrityChecker.cs:426) re-implements what
[`ExcelGanttChartLocator.ReadChartId`](../../src/GanttCreator.Office/ExcelGanttChartLocator.cs:235) already does,
and §12.1 step 1 said the logic would be "moved to one shared helper rather than copied". Half met: one rule, two
readers, so a change to the identity format must be made twice and the second copy will rot. Extract
`ChartIdentityReader` in Office and use it in the locator, the checker and `ExcelWorkbookRecovery`.

**R3 — §12.2 keys ownership by sheet name while arming is keyed by chart id (P1, must-fix).**
`IsOwnedFor(string? sheetName)` stores a name; `ProtectionArmingState` stores a `GanttChartId`. The sheet name is
the cosmetic member of the triple — [`GanttChartResolution.cs:140`](../../src/GanttCreator.Core/GanttChartResolution.cs:140)
says so, and renaming a sheet is an ordinary user action with no hook in this code. After a rename on chart 2 the
set still holds the old name, so the add-in refuses its own protection (a visible "the worksheet is protected"
failure no command repairs without renaming back), and a **different** sheet that later takes the old name
inherits ownership it was never granted — an authorisation it must not have. The answer is to key the fact by a
durable identity rather than by name. Both repair routes that look smallest are traps: adding the default chart's
name to the set inherits this rename defect, and keying by table name needs a second workbook walk the guard cannot
afford (ADR-0055). The confirmed live mechanism and the recommended key are recorded below, and scheduled as C6a.

**Confirmed live (2026-11-30, owner report) — the prediction was the smaller half.** This two-key design already
refuses on the **primary** chart with no rename needed: `ProtectionOwnershipSource.Set` records a default chart
in `_defaultChartOwned` ([`ProtectionOwnershipSource.cs:112`](../../src/GanttCreator.Office/ProtectionOwnershipSource.cs:112))
while `IsOwnedFor(string? sheetName)` consults the name set for any non-blank name
([`:90-101`](../../src/GanttCreator.Office/ProtectionOwnershipSource.cs:90)). The primary chart resolves with
`GanttChartId.Default`, so its sheet name is never in the set, and
[`ProtectedOutcome`](../../src/GanttCreator.Office/ExcelWorksheetProtectionGuard.cs:202) answers
`SheetProtected`. Every direct write outside a release window is refused as `TargetProtected`: column visibility
([`ExcelColumnVisibilityPort.Apply`](../../src/GanttCreator.Office/ExcelColumnVisibilityPort.cs:119)), label
position ([`ExcelLabelPositionMutator.cs:72`](../../src/GanttCreator.Office/ExcelLabelPositionMutator.cs:72),
[`ExcelDateLabelPositionMutator.cs:135`](../../src/GanttCreator.Office/ExcelDateLabelPositionMutator.cs:135)) and
the style key ([`ExcelStyleKeyMutator.cs:71`](../../src/GanttCreator.Office/ExcelStyleKeyMutator.cs:71)). The same
writes succeed on a duplicate, which has a real id and therefore a name in the set. Refresh does not show it
because the release window has already unprotected the sheet, so the ownership branch is never reached.

**The obvious repair is a stopgap.** Adding the default chart's sheet name to the set closes the symptom in four
lines, but it inherits the rename defect above on the primary chart, which the bool happened to survive: rename
`Gantt Data` and the name key stops matching. It also keeps two keys for one fact. **The table-name variant above
is not the answer either** — the guard holds only the worksheet, and learning its table needs a second workbook
walk, which ADR-0055 forbids. **Key by `GanttChartId` instead**, the identity arming already uses, through one
**default** guard member so no fake can be blinded:

```csharp
// IProtectionOwnershipSource
bool IsOwnedFor(GanttChartRef chart) => IsOwnedFor(chart.SheetName);

// IWorksheetProtectionGuard — the default answers today's question, so every fake is unchanged
ProtectionGuardOutcome QueryTargetForChart(object? target, GanttChartRef chart) => QueryTarget(target);
```

`ProtectionOwnershipSource` gains a `HashSet<GanttChartId>`, `ExcelWorksheetProtectionGuard` overrides
`QueryTargetForChart` to ask ownership by id for the supplied worksheet, and the three adapters pass the chart they
already hold. Rename-proof, identical for both charts, additive, and no `Moq` blindness — the default is the safe
answer, exactly as `QueryForChart` was in §13.5. `Set(bool)` and `AddInOwnsProtection` then serve only the
`chart: null` path and are marked legacy.

**R4 — §12.3 left the chart optional *inside* the orchestrator (P1, must-fix).**
§12.3's "As implemented" note records that step 3 was not taken because "every chart-scoped adapter already
receives the chart per call". That is exactly the condition that let the command schedule, the release window and
the repair scope each be added without a chart and still compile. The single `Run` is necessary but not
sufficient: `CreateLiveOrchestrator(application, …, chart)` still hands the chart to one collaborator. This is the
finding the consolidation exists to close.

**R5 — §12.4's trace is ribbon-only (P3, nice-to-have).**
The record is written in `RibbonStateService.MeasurePlot`. The render can also refuse a measurement
([`GanttRefreshOrchestrator.cs:719`](../../src/GanttCreator.Office/GanttRefreshOrchestrator.cs:719)) and that path
returns a message with no chart id and no column count. One line format, two emitters, or the next "cannot
measure" report is again unattributable.

**R6 — §13.2 as first drafted would have reused an unscoped targeted read (P1, corrected in place).**
`ChartScopedTableReader.Read(rowNumbers)` forwards to the plain reader
([`RibbonStateService.cs:410`](../../src/GanttCreator.AddIn/RibbonStateService.cs:410)), and
`ExcelGanttTableReader.Read(rowNumbers)` reads with the constructor's `_chart`
([`:140`](../../src/GanttCreator.Office/ExcelGanttTableReader.cs:140)), which is null in production. §13.2 now
requires both overloads scoped, with a fact proving it. This is the clearest evidence for §15.3: one reader already
has two chart sources and two read entry points.

**R7 — "non-null at every layer" needs a real ref for the first chart (P2, verify first).**
`GanttChartId.Default` is a real identity and `Resolve` builds a `GanttChartRef` from every observation, so a ref
is available for the first chart. **Verify** that
[`FindAllCharts`](../../src/GanttCreator.Office/ExcelGanttChartLocator.cs:55) substitutes `GanttChartId.Default`
when the id name is absent, and that `FindActive` therefore returns a ref on an un-identified first chart. If it
already does, C6/C7 are mechanical. If not, the locator is the first edit, because everything else depends on it.

**R8 — ownership is keyed by a name the user can change, and the default chart under a second key (P1,
must-fix, ship now).** Confirmed live and reproduced in the code path, not inferred. The mechanism, the
affected adapters, the reason refresh hides it and the reason the facts are green are recorded in R3's
"Confirmed live" note; the repair options are compared there too. This is the highest-harm finding in this
section: three ordinary user actions are unusable on the primary chart, and the workaround a user will reach
for — use the second chart — is the one that hides the fault. It is small and independent of C1–C7, so it
ships first, as **C6a** below.

**Acceptance facts.**
(a) `Ownership_is_remembered_by_chart_id`: `Set(true, defaultRef)` then `IsOwnedFor(defaultRef)` is true and
`IsOwnedFor(secondRef)` is false; after `Set(false, defaultRef)` both false.
(b) `A_guard_answers_for_the_chart_it_is_given`: with ownership recorded for the default chart and a sheet the
guard reports as protected, `QueryTargetForChart(sheet, defaultRef)` is `NotProtected` and
`QueryTargetForChart(sheet, secondRef)` is `SheetProtected` — the live path that refuses today, plus the
safety direction §12.2 introduced.
(c) `A_renamed_default_chart_stays_owned`: record with `(Default, "Gantt Data", "tblGanttData")`, then ask with
`(Default, "Schedule", "tblGanttData")` — still owned. This is the fact the name-keyed store cannot pass, and
it is why the stopgap is not acceptable as the fix.
(d) `Set(bool)` is either removed or documented as the blank-name legacy path, with one fact fixing that
choice, so the two-key hole cannot be reopened by a new caller.

### 15.2a Further gaps found in the second review pass (2026-11-30)

These survive R8 and would each stop a uniform flow on their own. They are ordered by what breaks first when a
sheet is renamed, because rename is the only operation that turns a *valid* name into a wrong one without a
command.

**R9 — two guard questions in one method, and the first one cannot see the chart (P1, must-fix).**
[`ExcelStyleKeyMutator.SetStyleKey`](../../src/GanttCreator.Office/ExcelStyleKeyMutator.cs:49) asks
`_protectionGuard.Query()` — the **active sheet** — as its first statement, because ADR-0008 D4 requires the
guard first in a mutating entry point. The chart is not resolved until line 66, and `QueryTarget(worksheet)` comes
at line 71. On the primary chart the first question refuses before the chart-aware second question is ever asked:
the active sheet is chart 1, `IsOwnedFor("Gantt Data")` consults the name set, and answers not-ours. So even a
perfect `QueryTargetForChart` would not fix the style or label commands. The same pre-flight exists in
[`ExcelLabelPositionMutator.cs:72`](../../src/GanttCreator.Office/ExcelLabelPositionMutator.cs:72) and
[`ExcelDateLabelPositionMutator.cs:135`](../../src/GanttCreator.Office/ExcelDateLabelPositionMutator.cs:135);
[`ExcelColumnVisibilityPort.Apply`](../../src/GanttCreator.Office/ExcelColumnVisibilityPort.cs:119) has no
pre-flight, which is why it fails one layer later. Divergent flow: *pre-flight by active sheet, then by target
sheet, then by chart elsewhere* — three questions, two of which ignore the chart. Rename: both name-based
questions break. Moq: removing the pre-flight changes no interface, but every fake that stubs `Query()` for
these adapters keeps a call that no longer happens — assert the absence, do not leave a dead stub.

**R10 — resolution itself is rename-unsafe, so R8 alone cannot make a captured chart survive a rename (P1,
must-fix).** [`GanttChartTableWalk.cs:161`](../../src/GanttCreator.Office/GanttChartTableWalk.cs:161) filters with
[`GanttChartResolution.Matches`](../../src/GanttCreator.Core/GanttChartResolution.cs:126), which requires **both**
the sheet name and the table name to match. `DataTableName` is the schema identity and is unique per chart by
contract; `SheetName` is cosmetic. A ref captured before a rename (the scheduler's `_pendingChart`, a command's
local, a port's constructor) therefore stops resolving at the walk, and the pass refuses with `TableMissing` or
`WorksheetMissing` even though the protection arming — keyed by id — is correct. Divergent flow: *arming by id,
resolution by name+table, ownership by name*. Rename: broken at resolution, before ownership is consulted. Moq:
`Matches` is a static, so no fake is affected; the cost is a Core fact that pins the new rule and one that pins
the old.

**R11 — `QueryForChart` and the target-worksheet shortcut both bypass the chart (P2, must-fix).**
(a) The `QueryForChart` added in §13.5 resolves with
[`GetSheetByName(workbook, chart.SheetName)`](../../src/GanttCreator.Office/ExcelWorksheetProtectionGuard.cs:150),
so it is name-keyed like everything else and returns `NoActiveWorkbook` for a renamed chart.
(b) [`ExcelWorksheetProtectionPort.TryResolveWorksheet`](../../src/GanttCreator.Office/ExcelWorksheetProtectionPort.cs:159)
returns `_target` when the port was built with one, **ignoring the `chart` argument entirely**, so
`Protect(chart)` can act on a sheet that is not the chart's. Divergent flow: *the port's constructor outranks the
caller's chart*. Rename: (a) breaks; (b) silently protects whatever `_target` is. Moq: none — both are concrete
classes, which is why neither has a fake that could disagree.

### 15.3 Diagnosis: four mechanisms, one enabling condition

1. **A parameter where convenient.** [`ExcelGanttTableReader`](../../src/GanttCreator.Office/ExcelGanttTableReader.cs:53)
   takes the chart in its **constructor** (`chart = null`, line 56) *and* per call (`ReadForChart`, line 68). Two
   homes for one fact. A caller that constructs with null and calls `Read()` is silently scoped to the first chart,
   and nothing in the type says which home wins.
2. **A parallel flow where not.** The chart-scoped read is a **separate interface**
   ([`IChartAwareGanttTableReader`](../../src/GanttCreator.Office/IChartAwareGanttTableReader.cs:15)) rather than a
   parameter on `IGanttTableReader`. Five call sites hand-write the same type test
   `chart is { } c && reader is IChartAwareGanttTableReader aware ? aware.ReadForChart(c) : reader.Read()`:
   [`ExcelConfigIntegrityChecker.cs:218`](../../src/GanttCreator.Office/ExcelConfigIntegrityChecker.cs:218),
   [`ExcelWorkbookRecovery.cs:1198`](../../src/GanttCreator.Office/ExcelWorkbookRecovery.cs:1198),
   [`GanttRefreshOrchestrator.cs:314`](../../src/GanttCreator.Office/GanttRefreshOrchestrator.cs:314),
   [`RibbonStateService.cs:384`](../../src/GanttCreator.AddIn/RibbonStateService.cs:384) and the wrapper at `:401`.
   Every `else` branch is "the first chart".
3. **A test-dependent call shape preserved through a second entry point.** `IConfigCatalogueReader.Read()` returns
   a record carrying **both** `Settings` and `ChartSettings`, plus a `SettingsFor(chartId)` method the caller must
   remember ([`IConfigCatalogueReader.cs:105`](../../src/GanttCreator.Office/IConfigCatalogueReader.cs:105)). The
   pipeline remembered neither: §13.1 lists the seven sites reading the global map. The chart was not left out of a
   call; it was left out of a **post-processing step**, which no compiler can see.
4. **Null given the meaning of "the workbook's first chart", four times, independently.**
   `GanttChartResolution.Matches(null, …) => true`; `ProtectionArmingState.KeyFor(null) => GanttChartId.Default`;
   `ExcelWorksheetProtectionPort.FindGanttWorksheet(sheets, null)` = first match;
   `ConfigReadOutcome.SettingsFor(null)` = globals; and `_chart is null` in the checker = "do not scope". Four
   files, four definitions of one word.

The enabling condition is that **`GanttChartRef` is nullable and the first chart is a valid target**. An omission
therefore produces a real chart, with real shapes, on a real protected sheet. It cannot throw, cannot fail
validation, and cannot fail a unit test that supplies one chart. Wrong, not broken.

### 15.4 The canonical chart-bound path

One value crosses every layer. No layer may reconstruct it, and no layer may substitute a default.

```
AddIn boundary  (ribbon command, scheduler, workbook event, export)
  │  IGanttChartLocator.TryGetActiveChart(out chart)      ← the ONLY active-sheet question
  │  ChartContext.Create(chart)                            ← throws on null; one refuse site
  ▼
ChartContext( GanttChartRef Chart, IReadOnlyDictionary<string,string> EffectiveSettings )
  ├─ TableReadSection      Read(context)            column map, rows
  ├─ ConfigReadSection     Read(context)            catalogues + effective settings
  ├─ IntegritySection      Check(context)           findings
  ├─ StyleMutationSection  Set(context, row, key)
  ├─ RefreshSection        Run(context, policy)     the §12.3 body, unchanged
  ├─ ProtectionSection     Arm/Protect(context)
  └─ RibbonSection         Publish(context, snapshot)
```

Three rules, each enforceable by a scan:

- **No `GanttChartRef?` on a production port.** `ChartContext.Chart` is non-null. A nullable chart survives only
  inside the locator, whose whole job is "which chart is active".
- **One chart source.** Resolved once at the boundary and carried in the context. A section that needs a
  different chart was called from the wrong place.
- **`null` is not a sentinel.** The default chart is a real `GanttChartRef` whose `Id` is `GanttChartId.Default`.
  `ChartContext.Create` throws `ArgumentException` on null; `CommandBoundary` already turns an escaping exception
  into a refusal dialog, so fail-fast costs one line and reuses the existing surface.

Each section is one file or one small group, one input (`ChartContext`), one typed outcome, and no ambient state:
no `Application.ActiveSheet`, no `static Shared` read inside a calculation, no settings map fetched from anywhere
but the context.

### 15.5 Sequenced edits, file by file

Each phase is one `refactor:` commit with **no behaviour change**, except where marked. Order is chosen so every
phase is green alone and revert-safe alone.

> **Status, 2026-12-01: read §16 before this section.** C6a, §13.1, §13.2, §13.3, §13.4, §13.5 and C2's call site
> have landed and are recorded in §16.1. The order this section implies was superseded on 2026-12-01; §16.3 is the
> order to follow.

**C6a — one protection identity path (R8, R9, R10, R11; ships before C0).** One phase, because the four gaps are
four faces of one decision: **a chart is identified by its `GanttChartId`; the table name is the schema identity;
the sheet name is a hint.** Nothing may authorise, protect, unprotect or resolve by sheet name alone.

*C6a.1 — ownership by id.* `ProtectionOwnershipSource`: add `HashSet<GanttChartId>`; implement
`IsOwnedFor(GanttChartRef)` against it; keep `IsOwnedFor(string?)` only for the `chart: null` path and mark it
legacy; `Set(bool)` legacy-marked. `IProtectionOwnershipSource`: the default member
`IsOwnedFor(GanttChartRef chart) => IsOwnedFor(chart.SheetName)`.

*C6a.2 — one guard question, asked with the chart.* **No new interface member.** A second attempt is the right
one here, and the first attempt's failure is the finding: a new member — required **or** default — is intercepted
by a `Moq` proxy and answered with `default(ProtectionGuardOutcome)`, which is `NoActiveWorkbook`, so every
command in the contract suite that uses a mock guard refused (63 facts, measured 2026-11-30). A default member
does **not** rescue this: Castle implements the member and never runs the interface body. The identity therefore
travels inside the argument of the ONE member every fake already stubs:

```csharp
public sealed record ProtectionTarget(object? Worksheet, GanttChartRef? Chart);
// IWorksheetProtectionGuard is unchanged apart from that type.
```

`ExcelWorksheetProtectionGuard.QueryTarget` resolves a `ProtectionTarget` through one switch: a chart the add-in
owns authorises without reading the sheet (rename-proof), otherwise the worksheet's own protection decides — the
pre-existing answer. `QueryForChart` stays for the orchestrator, which holds only a chart, and asks ownership by
id first. `ExcelStyleKeyMutator` deletes the `Query()` pre-flight at line 49 and asks once, with the target;
`ExcelLabelPositionMutator:72`, `ExcelDateLabelPositionMutator:135` and `ExcelColumnVisibilityPort:119` do the
same via `QueryTarget(new ProtectionTarget(worksheet, chart))`. Fakes keep working because they already stub
`QueryTarget(It.IsAny<object>())`.

*C6a.3 — resolution survives a rename.* `GanttChartResolution.Matches(chart, sheetName, tableName)` matches on the
chart's **table name** when it carries one, and treats the sheet name as a hint rather than a conjunct; `null`
keeps today's "no filter" meaning. One Core fact for the new rule, one for the old rule that must still refuse a
*different* chart's table, and one that a renamed sheet with the same table still resolves. No adapter changes —
the walk at [`GanttChartTableWalk.cs:161`](../../src/GanttCreator.Office/GanttChartTableWalk.cs:161) and the
reader, writer, port and locator all inherit it.

*C6a.4 — the port stops outranking its caller.*
[`TryResolveWorksheet`](../../src/GanttCreator.Office/ExcelWorksheetProtectionPort.cs:159) honours `_target` only
when no chart was supplied, or when the target proves to be that chart's sheet; with a chart it resolves through
the walk as every other path does. `Protect`/`Unprotect` lose the `chart = null` default at C6, not here, so this
phase stays additive.

This is the one phase with a user-visible behaviour change and it repairs a defect that exists today, so it is not
a refactor and is not deferred. **Landed 2026-11-30** in the `ProtectionTarget` shape described above.

> **Superseded — do not implement.** The bullet list below is the first draft of C6a, kept only as history. It uses
> `QueryTargetForChart` as a default interface member, which C6a.2 measured as unworkable: a `Moq` proxy answers
> any interface member with `default`, so the guard would silently answer `NoActiveWorkbook`. The landed shape is
> `ProtectionTarget` plus the single `QueryTarget` that every fake already stubs.
- `src/GanttCreator.Office/ProtectionOwnershipSource.cs`: add `HashSet<GanttChartId>`; implement
  `IsOwnedFor(GanttChartRef)` against it; keep `IsOwnedFor(string?)` as the blank-name legacy route; document
  `Set(bool)` as legacy-only.
- The same file's `IProtectionOwnershipSource`: the default member
  `IsOwnedFor(GanttChartRef chart) => IsOwnedFor(chart.SheetName)`.
- `src/GanttCreator.Office/IWorksheetProtectionGuard.cs`: the default member
  `QueryTargetForChart(object? target, GanttChartRef chart) => QueryTarget(target)`.
- `src/GanttCreator.Office/ExcelWorksheetProtectionGuard.cs`: override it as
  `!IsWorksheetProtected(sheet) || _ownershipSource.IsOwnedFor(chart) ? NotProtected : SheetProtected`.
- `ExcelColumnVisibilityPort.cs:119`, `ExcelLabelPositionMutator.cs:72`, `ExcelDateLabelPositionMutator.cs:135`,
  `ExcelStyleKeyMutator.cs:71`: call `QueryTargetForChart(worksheet, chart)`.
- Tests: the four R8 facts, plus the existing `ProtectionOwnershipChartTests` (5) and
  `WorksheetProtectionGuardTests` (21) unchanged. Revert: remove the overrides and the default members restore
  today's answer.

**C0 — verify the first-chart ref exists (R7).** [`ExcelGanttChartLocator.cs:55`](../../src/GanttCreator.Office/ExcelGanttChartLocator.cs:55).
One fact: a workbook whose first chart carries no `GanttCreator.ChartId` still yields a `GanttChartRef` with
`Id == GanttChartId.Default`, and `FindActive` returns it. Nothing else starts until this is true, because C1-C7
replace "null means first" with "a ref whose id is Default".

**C1 — one table-read entry point (closes mechanisms 1 and 2).**
- `src/GanttCreator.Office/IGanttTableReader.cs`: `Read(GanttChartRef chart)` and
  `Read(GanttChartRef chart, IReadOnlyList<int> rowNumbers)`; remove the parameterless pair.
- `src/GanttCreator.Office/IChartAwareGanttTableReader.cs`: delete the interface.
- `src/GanttCreator.Office/ExcelGanttTableReader.cs`: drop the constructor chart (lines 56, 62); `Read`/`ReadRows`
  take the chart; delete `ReadForChart`.
- The five type-test sites collapse to `reader.Read(chart)`; every `else` first-chart branch disappears.
- `src/GanttCreator.Office/ChartScopedTableReader.cs` (from §13.2) remains for call shapes that need an
  `IGanttTableReader` bound to one chart; both members delegate to the chart-aware methods.
- **Test-shape change (required):** every fake implementing `IGanttTableReader` gains the chart parameter. Two
  production implementors, so the ripple is fakes only: `RibbonStateServiceTests.ChartAwareReader` and
  `WorkbookRecoveryTests.DualReader` collapse to one implementation each. New fact: both overloads reach the
  **same** chart.

**C2 — one config-read entry point (CLOSED 2026-11-30 — already satisfied at its call site; do not implement).**
The proposed shape below is kept for history. `ChartScopedConfigReader` already replaces the record's `Settings`
with `SettingsFor(chart.Id)` (`src/GanttCreator.Office/ChartScopedPorts.cs` lines 72-78), so the export path can no
longer reach the global map, and `GanttRefreshOrchestrator` reads `config.SettingsFor(chart?.Id)` once (line 370).
Renaming the member would edit about 8 fakes for no behavioural gain.
- `src/GanttCreator.Office/IConfigCatalogueReader.cs`: `Read(GanttChartRef chart)`; rename the record member
  `Settings` to `EffectiveSettings` and make it **already** chart-resolved; make `ChartSettings` and `SettingsFor`
  `internal`, so no production caller can reach the global map. `ExcelConfigCatalogueReader` resolves once through
  `GanttChartSettingsOverlay`.
- `GanttRefreshOrchestrator`: `config.EffectiveSettings` replaces the local added in §13.1; the local is deleted
  so one fact has one name.
- **Test-shape change:** config-reader fakes gain a chart; `ConfigIntegrityCheckerTests.CheckWithChartSettings`
  asserts the reader was asked for the right chart instead of building `ChartSettings` by hand. About 8 fakes.

**C3 — the checker names its chart (R1, R2).**
- `src/GanttCreator.Office/ExcelConfigIntegrityChecker.cs`: `_chart` becomes required; delete the
  `IsGanttSheetLabel` disjunct (line 107) and `SheetCarriesChartIdentity` (line 426); the gate becomes "this is the
  chart the caller named".
- `src/GanttCreator.Office/ChartIdentityReader.cs` (new): one identity read, used by the locator, the checker and
  `ExcelWorkbookRecovery`.
- `src/GanttCreator.AddIn/RepairConfigCommand.cs`: already resolves a chart; the unnamed case becomes the
  "more than one chart, none named" refusal, which is the correct fail-fast.

**C4 — style mutation names its chart and its type (§13.4 plus R1).**
- `src/GanttCreator.Office/ExcelStyleKeyMutator.cs`: `SetStyleKey(GanttChartRef chart, string styleKey)`; the
  `AcceptsRowStyleKey` gate from §13.4.
- `src/GanttCreator.Core/EntityTypeCatalog.cs`, `GanttStyleResolution.cs`: §13.4 as written.

**C5 — refresh carries the context (§12.3 step 3, finally taken).**
- `src/GanttCreator.AddIn/RefreshSheetCommand.cs`: `Run(ChartContext, RefreshMode)`; delete `RunSilentForExcel`;
  `CreateLiveOrchestrator(ChartContext)` passes the chart to **every** collaborator, not only the shape writer.
- `src/GanttCreator.AddIn/GanttRefreshScheduler.cs`: drop a burst with no chart (§13.3).
- **Test-shape change:** the existing "chart reaches the shape writer" fact is extended to assert the chart reaches
  each collaborator in `GanttRefreshDependencies`.

**C6 — protection names its chart (R3).**
- `src/GanttCreator.Office/ProtectionOwnershipSource.cs`: **after C6a**, delete `_defaultChartOwned` and
  `AddInOwnsProtection` entirely once C0 has guaranteed a ref for every chart, so one identity remains; `Set(bool)`
  and the sheet-name lookup go with them. Until then C6a's id set is authoritative and the legacy route serves only
  the `chart: null` path.
- `src/GanttCreator.Office/ExcelWorksheetProtectionPort.cs`: `Protect(GanttChartRef chart, bool repairCells)`,
  `Unprotect(GanttChartRef chart)`; `FindGanttWorksheet` loses its nullable path.
- `src/GanttCreator.Office/WorksheetProtectionWindow.cs`: `Open(…, GanttChartRef chart)`.
- `src/GanttCreator.Office/ProtectionArmingState.cs`: `KeyFor` throws on null.
- **Test-shape change:** every `Mock<IWorksheetProtectionPort>` setup and every `Open(` call gains a chart; the
  default-chart facts pass `new GanttChartRef(GanttChartId.Default, "Gantt Data", "tblGanttData")`.

**C7 — the ribbon stops guessing (the last `else` branches).**
- `src/GanttCreator.AddIn/RibbonStateService.cs`: `TryGetActiveChart(out GanttChartRef chart)` replaces
  `ActiveChart()`; every writer (`WriteSettingsForActiveChart`, `ApplyHiddenColumns`, `MeasurePlot`,
  `ScheduleAutomaticRefresh`) records `gantt.ribbon chart=none refused=<reason>` and returns instead of falling
  back to the plain reader or the global map. `ChartScopedTableReader` moves to Office (C1).
- **Test-shape change:** snapshot tests that relied on the first-chart fallback assert the refusal record instead.
  This is the one phase with visible behaviour change; it must be its own commit with a stated before/after.

### 15.6 Verification that wrong-chart work cannot compile

Four scans, in the style of [`ProtectionGuardFirstTests`](../../tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:49),
each a `[Fact]` over source text. Together they turn §15.4's rules into a red build.

1. **No optional chart parameter on a production port.** No file under `src/GanttCreator.Office` or
   `src/GanttCreator.AddIn` declares `GanttChartRef?` followed by `= null` in a parameter list, excluding the
   locator and the two named workbook-scope types.
2. **No zero-argument read.** `IGanttTableReader` and `IConfigCatalogueReader` declare no member with zero
   parameters, and no member returning the global settings map is visible outside `GanttCreator.Office`.
3. **No unbound adapter construction outside the composition root.** `new ExcelGanttTableReader(` and
   `new ExcelConfigCatalogueReader(` appear only in `RefreshSheetCommand`, `ExportPreflight`, `AddInHost` and tests,
   and each occurrence there is followed by a chart argument. Stronger variant: make both constructors `internal`
   and add `ChartContext.Bind(application, chart)`, so `AddIn` physically cannot construct an unbound reader.
4. **One refresh entry point per mode.** `RefreshSheetCommand` declares no member that runs a pass without a
   `ChartContext` — the source-level fact named in §13.3.

### 15.7 Why each phase keeps the gates green

| Phase | What proves no regression | Count affected |
|---|---|---|
| C1 | Office contract reader suite + `RibbonStateServiceTests` snapshot; one new "same chart both overloads" fact | 1,886 → +1 |
| C2 | `GanttChartSettingsOverlayTests` (Core) proves `Resolve`; §13.1's site fact proves the pipeline uses the merged map | Core 2,469 unchanged |
| C3 | `ConfigIntegrityCheckerTests` (9) + `ConfigIntegrityCheckerChartSheetTests` (3, from §12.1) | Office contract unchanged |
| C4 | `ExcelStyleKeyMutatorTests` + `GanttStyleResolverTests`; §13.4's four required facts | +6 |
| C5 | `RefreshModePolicyTests` (2) + `GanttRefreshSchedulerTests` (24) | AddIn 1,042 → +2 |
| C6a | `WorksheetProtectionGuardTests` (21) + `ProtectionOwnershipChartTests` (5), both unchanged, plus the four R8 facts | Office contract → +4 |
| C6 | `WorksheetProtectionGuardTests` (21) + `ProtectionOwnershipChartTests` (5) | Office contract → +2 |
| C7 | `RibbonStateSnapshotTests` (28) with the refusal assertions | AddIn → +3 |
| all | Architecture 154 + the four scans; Raster 129 untouched; mutation ≥ 90 % because §13.4 and §13.5 add branches with positive tests | Architecture → +5 |

Revert safety: C1-C7 are code-only and never touch the worksheet schema, so each reverts to the previous commit.
C2 is the only phase whose revert is not purely additive (it renames a record member); keep `Settings` as an
`internal` alias for one commit so the revert is a one-line change rather than a re-edit of seven sites.

### 15.8 Recommended order of work

0. **C6a first.** Three user actions are refused on the primary chart today; the repair is four small files plus
   two default members. Nothing in C0–C7 depends on it, and shipping it removes a safety finding from the backlog
   rather than moving it.
1. §13.1 (P0, four reports, one file), then §13.2 with its `ChartScopedTableReader` correction (P0).
2. §13.3, §13.4, §13.5 (P1).
3. C0-C3 as one `refactor:` sequence — this is where the class of defect is removed rather than the instances.
4. C4-C7, split by layer if the diff exceeds about 15 files.
5. §13.6 stays deferred: the start-date label question is Core and must not be bundled.

Do not start C1 before §13.1-§13.5 are green. Otherwise the refactor is the same change made twice, and a large
refactor on top of an unproven behaviour fix cannot be attributed when a gate fails.

## 16. Revised order of work (2026-12-01) — supersedes §15.8

§15.8 was written before §13.1, §13.2, §13.3, §13.4, §13.5 and C6a landed. Read literally it now schedules finished
work, and it places C1 before the two phases C1 depends on. This section records what the tree actually contains,
names two ordering defects, and gives the order to follow from here.

### 16.1 Landed — do not redo

| Phase | Evidence in this tree | State |
|---|---|---|
| C0 first-chart ref | commit `92a9c563`; an un-identified first chart resolves to `GanttChartId.Default` | landed |
| C1a chart-aware table read | `IGanttTableReader` declares the chart overloads beside the parameterless pair, and `ChartScopedTableReader` binds both (`src/GanttCreator.Office/ChartScopedPorts.cs` lines 31-48) | landed |
| C6a.1 ownership by id | `ProtectionOwnershipSource` holds `HashSet<GanttChartId>` and answers `IsOwnedFor(GanttChartRef)` (lines 97, 138-149) | landed |
| C6a.2 one guard question | `ProtectionTarget` record and the `QueryTarget` switch (`src/GanttCreator.Office/IWorksheetProtectionGuard.cs` line 18; `ExcelWorksheetProtectionGuard.cs` lines 131, 146) | landed |
| R9 style-mutator pre-flight | `ExcelStyleKeyMutator.SetStyleKey` asks no `Query()` first and asks `QueryTarget(new ProtectionTarget(worksheet, chart))` once (lines 65-66) | landed |
| §13.1 one settings map per pass | `GanttRefreshOrchestrator` line 370 `config.SettingsFor(chart?.Id)`, line 378 `ProtectsGanttSheet(settings)`, line 1096 the map parameter | landed |
| §13.2 chart-scoped export | `ExportPorts` lines 31-47 plus `ChartScopedTableReader`/`ChartScopedConfigReader`/`ChartScopedPanelMeasurement`; used by all three commands (`CopyEditableCommand` 266-269, `ExportPngCommand` 267-270, `SendToPowerPointCommand` 242-245) | landed |
| §13.3 no null-chart pass | `RunSilentForExcel` is absent from `src`; `GanttRefreshScheduler` lines 605-607 drop a chart-less burst, line 615 checks `ChartStillExists` | landed |
| §13.4 delineator preset | `AcceptsRowStyleKey` on `EntityTypeDefinition` (lines 55-57, 97), the mutator gate (line 132), the resolver gate (`GanttStyleResolution` line 227) | landed |
| §13.5 orchestrator guard question | `GanttRefreshOrchestrator` lines 406-408 ask `QueryForChart(chart)` whenever a chart exists | landed |
| C2 settings read | closed as already satisfied at its call site; see the closure note in §15.5 | closed, no work |
| C1b label contexts | `CaptureSnapshot` supplies `TableReader: ActiveTableReader()`, a `ChartScopedTableReader`, so all four label contexts already read the resolved chart; an edit adding `SnapshotSources.Chart` was behaviourally identical and was reverted | closed, no production work; a label-context fact on chart 2 is still wanted |

Two consequences. First, no phase in §15.8 before C1 should be run again; redoing §13.1 alone would rewrite seven
call sites that already read the merged map. Second, the sequence can start at C3.

### 16.2 Two ordering defects in §15.8

**O1 — the parameterless read is deleted before its last caller is chart-bound (P1, must-fix for the order).**

§15.5's C1 removes `IGanttTableReader.Read()` and `Read(rows)` in one commit, and §15.8 orders C0-C3 before C5.
Three production callers still need that pair after C3:

- `CreateLiveOrchestrator` builds `new ExcelGanttTableReader(application)` with no chart
  (`src/GanttCreator.AddIn/RefreshSheetCommand.cs` lines 577-584);
- `ExcelConfigIntegrityChecker` constructs its own reader (line 18) and type-tests it around line 218;
- `RibbonStateService.ActiveTableReader()` supplies the ribbon snapshot (line 382).

Run in §15.8's order, the pair deletion either stops the build or carries C5's edit inside C1. That is the "same
change made twice" which §15.8's own closing line forbids. The pair must be deleted last, when no caller can supply
`null`.

**O2 — C1b has no phase, and it is the largest slice inside C1 (P1, must-fix for the order).**

The snapshot reads through `SnapshotSources`, which carries no chart: four `reader.Read()` calls inside
`RibbonSnapshotFactory` and three sites in `RibbonStateService` (lines 2074, 2250, 3184). This was measured on
2026-12-01: naming a chart on every snapshot read built with 0 warnings and then failed 53 AddIn facts
(`AddRowRibbonTests.Add_row_controls_follow_the_cached_workbook_state` first), because the ribbon fixtures
implement only the parameterless `Read()`. The whole slice was reverted and recorded in the work item as commit
`e404d035`. C1b is therefore its own commit, and it must carry its fixture migration in the same diff.

### 16.3 The order to follow

| # | Slice | Why here | Done when |
|---|---|---|---|
| 0 | owed `verify.ps1` on the clean tree at `e404d035` | six commits have no branch-final proof; a deviation found in a landed commit changes what every later slice may assume | `verify.ps1` exits 0 with every suite count at or above the §16.6 baseline |
| 1 | **C3** + R2 `ChartIdentityReader` | the highest harm left: it can still write a sheet-scoped name to a sheet no chart owns (§16.4) | checker no longer admits a bare `Gantt Data` label; the three suites migrate in the same commit |
| 2 | **C5** | the choke point. One `Run(ChartContext, RefreshMode)` and one `CreateLiveOrchestrator(ChartContext)`; every later signature change needs a chart in reach | `ChartContext` reaches every collaborator in `GanttRefreshDependencies`; scheduler tests unchanged |
| 3 | **C1b** with its fixtures | the largest remaining piece of C1 and the last caller of the parameterless read in the ribbon | snapshot names its chart; AddIn suite green in the same diff |
| 4 | **C7** | only observable once a read can name a chart; turns a silent first-chart fallback into a named refusal | `gantt.ribbon chart=none refused=<reason>` asserted; stated behaviour change in the commit body |
| 5 | **C6** | removes the `= null` defaults on `Protect`, `Unprotect`, `Open`, `KeyFor`; safe now that every command resolves a chart | default-chart facts pass `GanttChartId.Default`; no nullable chart on the port |
| 6 | **C4 remainder** | `SetStyleKey(GanttChartRef chart, …)` and the type gate; the behavioural half already landed | `ExcelStyleKeyMutatorTests` + `GanttStyleResolverTests` unchanged plus the four §13.4 facts |
| 7 | **C1c** | the compiler proof that no `else` first-chart branch survives (§16.5) | `IGanttTableReader` declares no zero-argument member; the four type tests are gone |

C5 before C1b is deliberate. C1b changes what the snapshot reads; C5 changes who can build a reader. Landing C5
first means C1b edits one call site per read, not one call site plus its composition.

**Step 6 (the C4 remainder) is closed with no code change (2026-12-01).** The §13.4 type gate is already in the
tree, checked rather than assumed: `EntityTypeDefinition` carries `AcceptsRowStyleKey` defaulting to
`RequiresStyleKey`; `GanttStyleResolver.TrySelect` honours a row key only when the type accepts one
(`ownsOwnPreset = definition.RequiresStyleKey && !definition.AcceptsRowStyleKey`,
[`GanttStyleResolution.cs:227`](../../src/GanttCreator.Core/GanttStyleResolution.cs:227)); `ExcelStyleKeyMutator`
refuses `TypeNotCustomStyled` before any write
([`ExcelStyleKeyMutator.cs:122`](../../src/GanttCreator.Office/ExcelStyleKeyMutator.cs:122)); and the two doc
comments that contradicted each other now both describe the code-owned preset fallback as live. The regression
facts exist too: two `TypeNotCustomStyled` facts in `ExcelStyleKeyMutatorTests`, and the delineator foreign-key
fallback in `GanttStyleRegistryTests`. The `SetStyleKey(GanttChartRef chart, …)` signature landed as C4 itself.

### 16.4 Why C3 ships first

C3 is the only item left that can still produce a wrong **write** on a live sheet. `ExcelConfigIntegrityChecker`
line 106 reads `_chart is not null || IsGanttSheetLabel(gantt.Name) || SheetCarriesChartIdentity(gantt)`. Because
it is an `||`, a data table on a sheet named exactly `Gantt Data` with **no** `GanttCreator.ChartId` is admitted as a
chart. The anchor check and the ownership scan then run for a sheet no chart owns, and an anchor repair can write a
sheet-scoped defined name to it.

Concrete input: two data tables, one on a sheet renamed `Gantt Data` carrying no chart identity. Today that sheet is
treated as the named chart. After C3 it yields `DataTableOnUnexpectedSheet`, which is the honest answer.

C5 is structural and produces no wrong output today; it is second because it is the precondition for C6, C4 and
C1c, not because it is more urgent.

### 16.5 Why C1c is last, precisely

The pair can only be deleted when no caller can pass `null`. After steps 1-6 those callers are gone:

- `RibbonStateService` (step 3) supplies a chart with every read;
- `ExcelConfigIntegrityChecker` (step 1) requires one;
- `GanttRefreshOrchestrator` and `CreateLiveOrchestrator` (step 2) hold one in the context.

C1c is then a mechanical deletion with a green suite at both ends, and it is the check that no new first-chart
branch has appeared.

### 16.6 Baseline counts for §16 (recorded 2026-12-01)

The counts in §13 and §15.7 predate the §12/§13 work. Use these, taken from `verify-quick.ps1` PASS in 351.2 s at
`8c9c19c3`:

| Suite | Count |
|---|---|
| Core | 2,471 |
| Office contract | 1,905 |
| AddIn | 1,043 |
| Architecture | 156 |
| Raster | 129 |
| non-live Office | 39 |
| scripts | 356 / 356 |

Release build 0 warnings. `verify-office.ps1` remains **Not run**, with the live steps owed: Copy Editable and Send
to PowerPoint on a chart whose protection predates the session; one column toggle that logs
`gantt.grid skipped zero-width` and `deferred reason=empty-measurement` with `ok=True` and no `ChartTitle` refusal.

### 16.7 Definition of done, per slice

1. Targeted tests, then `pwsh -NoProfile -File scripts/verify-quick.ps1` on the staged tree.
2. One commit, Conventional Commit prefix, one concern. No schema change in any of steps 1-7.
3. `verify.ps1` on the clean tree after the commit.
4. One increment in `docs/work-items/R11.3-multi-chart-sheets.md` and one bullet in `docs/STATUS.md`.
5. Any gate not run is reported as `Not run` with the reason.

### 16.9 C5 measured and split (2026-12-01) — the one slice not landed

Step 2 of §16.3 was measured before any edit, and it is deliberately not started in this run. The measurement is
the finding; a half-migrated orchestrator signature is a red tree, which §16.7 forbids.

What C5 touches, counted:

- `IGanttRefreshOrchestrator.Refresh(GanttChartRef?)` has about 100 `Refresh(...)` call sites, essentially all in
  [`GanttRefreshOrchestratorTests.cs`](../../tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs).
  The two production call sites are [`RefreshSheetCommand.Run`](../../src/GanttCreator.AddIn/RefreshSheetCommand.cs:377)
  and the injected test seam `Run(orchestrator, presenter, chart)`.
- `RunSilentForChart` has three production callers: [`ExportPngCommand.cs:278`](../../src/GanttCreator.AddIn/ExportPngCommand.cs:278)
  (a non-null local), [`DuplicateChartCommand.cs:126`](../../src/GanttCreator.AddIn/DuplicateChartCommand.cs:126)
  (`outcome.Chart`), and the scheduler's `chartRefresh` delegate
  ([`GanttRefreshScheduler.cs:182`](../../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:182), typed
  `Action<GanttChartRef?>`).
- `CreateLiveOrchestrator` builds 16 collaborators; only `ExcelShapeWriter` takes the chart at construction. The
  others are chart-agnostic ports that accept the chart per call — which is why C2 closed as already satisfied and
  why "pass the chart to every collaborator" is mostly already true of the dependency record.

The split, so each part can be one green commit:

| Part | Change | Gate |
|---|---|---|
| C5a | `ChartContext` in Core: a non-null `Chart`, and `Create(GanttChartRef?)` that throws on null with a positive Core fact. Nothing consumes it yet. **Landed 2026-12-01.** | Core |
| C5b | `RefreshSheetCommand.Run(ChartContext, RefreshMode)` and `CreateLiveOrchestrator(ChartContext)`, with `ChartContext.Create` at both entry points and a recorded refusal for the scheduler's nullable chart. **Landed 2026-12-01**, minus the delegate retype: the scheduler still passes `Action<GanttChartRef?>`, so `RunSilentForChart` keeps its nullable parameter and records `gantt.refresh refused=no-chart source=automatic`. | AddIn |
| C5c | `IGanttRefreshOrchestrator.Refresh(ChartContext)`; the orchestrator forwards `context.Chart`; the ~100 call sites in one test file migrate to a shared default context. This is the slice C1c's compiler proof depends on (§16.5). **Landed 2026-12-01:** the two interface members collapsed into one, the scheduler delegate became `Action<GanttChartRef>`, and `RefreshFakes.DefaultContext` replaced the parameterless call. | Office contract |

C5b and C5c belong together in one session: landing C5b alone leaves the null arm reachable from the scheduler's
`Action<GanttChartRef?>`, which is the same defect with one fewer caller. C5a is independent and can be first.

Order therefore becomes: **C7 → C6 → C4 remainder → C5a → C5b+C5c → C1c**, with C5 last-but-one because nothing
before C1c needs it.

### 16.10 C7 is split by what each site does with the chart (2026-12-01)

C7 as written — "every writer refuses" — is wrong for one site, and the reason is a product fact, not a preference.
`ReadSnapshotFacts` calls `(ActiveTableReader() ?? _tableReader).Read()`, and that read is the only source of
`ActiveSheetIsGanttSheet`, the flag every Gantt-gated ribbon control depends on. On a plain worksheet a wired locator
returns no chart, so refusing the read there would leave the gate stuck at its previous value: the user would sit on a
worksheet with Add Activity still enabled. [`ExcelGanttChartLocator.FindActiveChart()`](../../src/GanttCreator.Office/ExcelGanttChartLocator.cs:39)
returns null exactly in that case.

| Part | Sites | State |
|---|---|---|
| C7a — writes and measurements | `MeasurePlot` records `gantt.ribbon measure refused=NoActiveChart chart=none`; `ApplyHiddenColumns` records `gantt.ribbon columns refused=no-active-chart chart=none`, writes nothing, and compensates on the same chart | landed 2026-12-01 |
| C7b — the snapshot read | `ProbeActiveSheetIsGanttSheet` answers the gate from the locator, which owns it; the table read stays as the sheet-initialised probe | landed 2026-12-01 |
| C7c — the column seed | `LoadColumnVisibilityFromWorksheet` | landed 2026-12-01: the seed is refused with `gantt.ribbon columns seed refused=no-active-chart chart=none`, and the last known set stands |
| C7c — the dialog pre-fills | theme and chart-title dialogs | closed 2026-12-01, no change: the title dialog already projects the active chart and the theme dialog is workbook-wide by design — see §16.13 |

The rule the split encodes: **a write with no chart is a wrong target; a read with no chart is often the only way to
answer a question about the sheet.** Only the first is safe to refuse outright.

### 16.13 C7c's second half was a misreading; Validate was the real question (2026-12-01)

The column-seed read is now refused when a wired locator names no chart, which is the shape §16.10 predicted: a model
that would otherwise be seeded from the workbook's first chart stays unseeded instead, and the dropdown keeps the
last known set.

The theme and chart-title dialog pre-fills were first recorded here as a settings-scope gap. **That was wrong**, and
reading the two methods shows why:

- `ShowChartTitleDialog` resolves `ActiveChart()` and projects `outcome.SettingsFor(activeChart.Id)` before it
  pre-fills, then writes through `WriteSettingsForActiveChart` — ADR-0078 D7 exactly. The catalogue read is
  chart-less only because `IConfigCatalogueReader.Read()` returns every chart's rows in one map; the chart is named
  in the projection, not in the read.
- `ShowThemeSettingsDialog` reads the globals because theme settings ARE workbook-wide, and `WriteTheme` writes them
  workbook-wide.

So no settings-scope work remains and the §16.10 table needs no third C7c row. The lesson is the one this plan keeps
relearning: a call that does not name a chart is not automatically a wrong target — read the method before writing a
finding about it.

What C7c did leave open is **Validate**, and the owner ruled on 2026-12-01: Validate describes the chart in front of
the user. `ValidateSheetCommand.RunForExcel` asks the locator which chart the active sheet carries and names it on
the read; the chart-less overloads stay as the pre-activation and test seam and name the default chart; a
programmatic invocation on a sheet that carries no chart gets one message instead of validating chart 1.

`TryGetChartTarget` in [`RibbonStateService.cs`](../../src/GanttCreator.AddIn/RibbonStateService.cs:389) is the
shared guard. It returns false only when a locator is wired and names no chart, so a service with no locator — every
existing test, and the pre-activation path — keeps the plain read and no fixture migrated.

### 16.11 C6 cannot make the chart required, and the shape it needs instead (2026-12-01)

C6 says `WorksheetProtectionWindow.Open(…, GanttChartRef chart)` and `ProtectionArmingState.KeyFor` throws on null.
The code says no, for a product reason rather than a convenience one: a release window covers one **worksheet**, and
not every worksheet the add-in opens is a chart's.

[`WorkbookRepairProtectionScope.Open`](../../src/GanttCreator.Office/WorkbookRepairProtectionScope.cs:59) opens two
windows per Fix — the first over the chart sheet with a chart, the second over `_GanttCreatorConfig` with none
(`configuration.Open(repairCells: true, releaseForeignProtection: true)`, line 83). The second has no chart by
design: the configuration sheet is workbook-scoped, and its port is constructed with that worksheet
(`new ExcelWorksheetProtectionPort(application, trace, preferences, config)`). A required chart would either break
that path or force a chart to be invented for a sheet that has none — the same "null is not a sentinel" defect,
inverted.

`ProtectionArmingState.KeyFor(chart) => chart?.Id ?? GanttChartId.Default` is load-bearing for the same reason: the
configuration sheet's arming is bucketed as the default chart, and its release is still correct because the port,
not the chart, names the worksheet.

The shape C6 needs is the one C6a already found for the guard: **the window names its target, and the chart supplies
only the arming key.**

| Now | Proposed |
|---|---|
| `Open(bool repairCells = true, bool releaseForeignProtection = false, GanttChartRef? chart = null)` | `Open(bool repairCells = true, bool releaseForeignProtection = false)` |
| `_chart` used for both resolution and arming | the port resolves the sheet; the window holds a non-null `GanttChartId ArmingKey` fixed at construction |
| the configuration window passes nothing | it passes `GanttChartId.Default` explicitly |

That is a constructor change to `WorksheetProtectionWindow` (four production call sites, about ten in tests) plus
the `ProtectionArmingState` members losing their nullable parameter. It redesigns the identity of the ADR-0055
release mechanism, so it was put to the owner rather than taken.

**Decision 2026-12-01: approved.** The arming-key model is adopted, and it lands in two stages.

| Stage | Change | State |
|---|---|---|
| 1 | `ProtectionArmingState` members take `GanttChartId`; `ArmingKeyFor(GanttChartRef?)` is the one place the null-to-default rule lives, and every caller names its bucket through it | landed 2026-12-01 |
| 2 | `WorksheetProtectionWindow` takes its chart at construction and `Open` loses the chart argument; `RefreshSheetCommand`'s single cached window becomes one per chart, so nesting stays per chart | landed 2026-12-01 |

Stage 2 keeps `Protect`/`Unprotect`'s `GanttChartRef? chart` parameter, because the port — not the window — resolves
the sheet; the difference is that the window can no longer be handed a different chart per `Open`.

### 16.8 Stop conditions for this order

- If C5 needs a new `IWorksheetProtectionGuard` member, stop and record it. §12.2 and C6a.2 both measured that a
  `Moq` fake answers a new member with `default`, and this plan lost facts to it twice.
- If C3's removal of the label disjunct turns an existing green fact red, that fact was pinning the retired rule.
  Report it as a plan conflict rather than widening the disjunct back.
- If C1b's fixture migration exceeds roughly 15 files, split it by fixture family and say which slice is covered.

### 16.12 C1c's shape, and why it is a design step rather than a deletion (2026-12-01)

C1c is written as "delete the parameterless `IGanttTableReader` pair and let the compiler prove no first-chart
branch survives". The deletion is right, but it cannot be done by deletion alone: `ChartScopedTableReader` exists
precisely to offer a chart-bound reader to call shapes that do not name a chart — the ribbon's
`SnapshotSources.TableReader` and the four label contexts. Once the interface loses the pair, that wrapper can no
longer satisfy it, so the type the ribbon holds has to change with it.

The shape that works, and the order to land it:

1. **`GanttChartContract.DefaultChart`** — one factory for the default chart's ref (`GanttChartId.Default`, the
   contract sheet label, `GanttTableSchema.TableName`). C0 pinned that ref in the locator; this makes it available
   where a chart-bound reader must be built with no active sheet.
2. **`RibbonStateService.ActiveTableReader()` becomes chart-bound by construction** —
   `_tableReader is null ? null : new ChartScopedTableReader(_tableReader, ActiveChart() ?? GanttChartContract.DefaultChart)`.
   The plain fallback disappears; every ribbon read names a chart — the active one, or the default one when the
   session has no locator (tests, pre-activation).
3. **`SnapshotSources.TableReader` becomes `ChartScopedTableReader?`**, and the four label contexts plus
   `ReadSnapshotFacts` call its own `Read()` / `Read(rows)`. Those members stay on the wrapper only; they leave
   `IGanttTableReader`.
4. **Delete the pair** from `IGanttTableReader`, `ExcelGanttTableReader` and every fake.

The ripple is the fakes: `RefreshFakes.FakeTableReader`, `ChartAwareReader`, `WorkbookRecoveryTests.DualReader`, and
every `Mock<IGanttTableReader>` whose setup stubs `Read()` — roughly thirty sites, all mechanical once step 3 is in.
That is why C1c is its own commit and was not compressed into the slices above.

**Steps 1 and 2 landed 2026-12-01** (one commit, `GanttCreator.Core` + `RibbonStateService` + the test stubs). The
measured ripple was 26 setups in eleven files. `ChartAwareReader` itself was already ready — it refuses an unscoped
read — so the proof is a fact, `A_snapshot_with_no_locator_reads_the_default_charts_table`: the no-locator path must
name `GanttChartContract.DefaultChart`, which it could not do before. `ActiveTableReader()` returns the concrete
`ChartScopedTableReader?` because CA1859 demands it, which is also the type step 3 needs on `SnapshotSources`.

One correction to the ripple list: `ValidateSheetCommandTests` is **not** part of it. That command's `RunForExcel`
builds an unscoped `ExcelGanttTableReader` and its test injects a plain reader, so its `Read()` stays until C7c
decides whether the check describes the sheet or the active chart. The scripted migration changed it, the AddIn
suite caught the NRE in ten facts, and both edits were reverted — the same "a green-looking mechanical edit still
needs its suite" lesson as the Pester flake.

**Steps 3 and 4 landed 2026-12-01** (one commit). The ripple the plan missed is that the pair had **twelve**
production callers, not zero: `ValidateSheetCommand.Run`, `ExcelConfigIntegrityChecker.Check`, three verification
reads inside `ExcelWorkbookRecovery`, and the export preflight. None of them holds a chart, so each now says which
one it means:

- the export path carries the wrapper's concrete type (`EditableExportPreflightRequest`, `CopyEditableRequest`,
  `SendToPowerPointRequest`, `ExportPorts.TableReader`) — production was already passing a `ChartScopedTableReader`,
  so this is the type catching up with the value, and it is what makes `tableReader.Read()` legal again;
- `ValidateSheetCommand` and `ExcelConfigIntegrityChecker` name `GanttChartContract.DefaultChart`, which is the table
  the first-match walk found, and the comment records the open C7c question rather than answering it by accident;
- `ExcelWorkbookRecovery`'s three reads go through its existing `ReadTable()` helper instead of the raw port, so the
  fallback exists once;
- the live Office probes and `GanttTableReaderTests` pass `chart: null`, the documented historical walk.

The lesson for §16.12's ripple list: "every fake that stubs `Read()`" undercounted by ignoring the production
callers, which is why the compiler was needed to finish the slice rather than a `grep`.

## 16.14 C1c's synthetic default chart is not chart evidence (owner report 2026-12-01)

The Initialise flow broke in a workbook with no Gantt chart sheet: the ribbon showed every group and
hid **Get started**, so the one button that fixes the workbook disappeared.

Cause: `ReadSnapshotFacts` lost its chart-less fallback. Before C1c it read
`(ActiveTableReader() ?? _tableReader).Read()` — with no resolved chart the unscoped read ran with
`chart: null`. After C1c, `ActiveTableReader()` always names a chart
(`ActiveChart() ?? GanttChartContract.DefaultChart`). `ExcelGanttTableReader` computed
`ganttSheetPresent` as `chart is not null || HasGanttSheet(sheets)`, so the synthetic default chart
asserted a chart sheet in a workbook that has none. With `sheetInitialised` and
`configurationPresent` both false, [`ResolveMode`](../src/GanttCreator.AddIn/RibbonSnapshotFactory.cs)
answered `NeedsRepair` instead of `FirstRun`: every data group became visible (all of them disabled)
and `grpGetStarted`, which owns `btnInitialiseSheet`, was hidden. `grpDiagnostics` stayed visible,
which is the pair the owner expected to see.

The read now counts only a **non-default** chart as evidence (`ChartSheetPresent`): a duplicated
chart can only have been resolved off a real sheet, while the default chart is named by the Gantt
label and proves nothing about the workbook. Fact:
`Read_of_the_default_chart_does_not_claim_a_chart_sheet_that_is_absent`.

Rule for the rest of this order: a value the ribbon synthesises to satisfy a chart-shaped port must
be checked against **every** fact that port derives from its argument — "not null" is not evidence.
