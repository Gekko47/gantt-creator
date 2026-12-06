# Open-time worksheet-protection reconcile — Option B′ implementation plan

Source review: [`option-b-reopen-protection-review.md`](option-b-reopen-protection-review.md)
(1 blocker, 6 high, 3 medium, 3 low). Work item:
[`docs/work-items/R5.26-open-time-protection-reconcile.md`](../docs/work-items/R5.26-open-time-protection-reconcile.md).
Exact ADR text: [`open-time-protection-adr-amendments.md`](open-time-protection-adr-amendments.md).

This plan targets **Option B′**: activation-only trigger plus chart entry, one settings read, one
success-gated release → re-protect, no shape-lock sweep, no render, no scheduling, an injected seam,
and password/foreign protection never claimed.

## 0. Scope discipline

- No production code in this artefact. Phase 0 is documentation; phases 1–7 are code-mode commits;
  phase 8 is documentation; phase 9 is the human host gate.
- Phase 1 ships first and independently. It is a live defect in today's refresh path, not a
  prerequisite of the open-time feature.
- Every phase is one concern, one green commit, tests in the same commit.
- No phase adds a worksheet, a schema key, a schema-version change, a Core Office dependency, a
  render, or a scheduled pass.

## 1. Target flow

```mermaid
sequenceDiagram
    participant Excel
    participant Adapter as ExcelApplicationAdapter
    participant Ribbon as RibbonStateService
    participant Reader as IConfigCatalogueReader
    participant Adopter as WorksheetProtectionReconciler
    participant Port as IWorksheetProtectionPort
    participant State as Arming + Ownership

    Excel->>Adapter: WorkbookActivate or WorkbookOpen
    Adapter->>Ribbon: activation-only handler
    Ribbon->>Ribbon: reset toggles and arming memory
    Ribbon->>Reader: one settings read
    Reader-->>Ribbon: effective settings for the active chart
    Ribbon->>Adopter: TryAdopt chart and marker
    Adopter->>Port: Read
    Adopter->>Port: Unprotect
    Adopter->>Port: Protect with repairCells
    Adopter->>State: mark armed and owned only on success
    Note over Ribbon: no Refresh render, no ScheduleCommandRefresh

    Excel->>Adapter: SheetActivate
    Adapter->>Ribbon: sheet-entry handler
    Ribbon->>Adopter: TryAdopt resolved chart only
```

## 2. Phase list

Each phase names the files and lines it touches, the tests added in the same phase, and its exit
criterion. Line numbers are the planning baseline (2026-12-06) and must be re-read before editing.

### Phase 0 — register the work item

- `docs/03-ROADMAP.md` — insert one Phase 5 row after `R5.25`:

  | ID | Reviewable commit outcome | Automated gate | Visual Studio / Office gate |
  |---|---|---|---|
  | R5.26 | Reconcile the add-in's own worksheet protection when a workbook opens or a chart is entered: an activation-only typed event, a chart-entry trigger, one configuration read, one success-gated release → re-protect per chart, the toggles reset before the protect, no shape-lock sweep and no render, and a password or opt-out sheet never claimed. Work item: `docs/work-items/R5.26-open-time-protection-reconcile.md` | The contract facts in section 4 plus the existing arming, window, orchestrator, activation and architecture suites | Required: save → reopen → Add activity without Refresh on the chart sheet, on a non-chart open, in a two-chart workbook, on an opt-out workbook, on a password-protected sheet, and with a chart the user unlocked before saving |

- Add a short Phase 5 notes paragraph recording that R5.26 changes no schema and adds no worksheet.
- Commit: `docs: register R5.26 open-time protection reconcile`.

Exit: `check-md-links.ps1` and `check-status.ps1` pass; no source change.

### Phase 1 — `Arm()` is success-gated (P0, ships first)

**Files**

- `src/GanttCreator.Office/WorksheetProtectionArming.cs:97-144` — resolve the key once; after
  `Read`, branch on the result:
  - `live is null` → `_state.InvalidateFor(key)`, trace `gantt.protection arm refused=WorksheetMissing`,
    return. Do not lock shapes, do not mark armed.
  - protected → capture `ProtectionWriteOutcome released = _port.Unprotect(chart)`, record it, and
    when `!released.Succeeded` → `_state.InvalidateFor(key)`, trace
    `gantt.protection arm not-owned reason=release-refused`, return. Do not lock, do not mark.
  - unprotected or a successful release → unchanged lock/mark order.
- `src/GanttCreator.Office/ProtectionArmingState.cs:85-98` — replace the inaccurate
  `MarkArmedFor` remark ("called only after a successful `Protect`") with the two real callers:
  the refresh arm path (after a successful release-or-already-unprotected, before the window's
  protect) and the open-time reconcile (after a successful `Protect`). A refused release or protect
  never calls it.
- No change to the refresh ordering: arming still ends with the sheet released.

**Tests added in this phase**

- `tests/GanttCreator.Office.ContractTests/WorksheetProtectionArmingTests.cs` (new):
  `Arm_does_not_mark_armed_when_the_release_is_refused`,
  `Arm_does_not_mark_armed_when_the_sheet_cannot_be_read`,
  `Arm_never_locks_shapes_when_the_release_is_refused`,
  `Arm_marks_armed_and_locks_when_the_sheet_is_already_unprotected`,
  `Arm_marks_armed_after_releasing_a_protected_sheet`,
  `Arm_releases_and_forgets_when_the_workbook_opts_out`. Uses the existing
  `FakeWorksheetProtectionPort` (`UnprotectRefusal`, `ProtectRefusal`, `Calls`, `State`) and the
  existing `FakeShapeWritePort` for the lock-count assertions.
- `tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs` —
  `A_refused_release_does_not_claim_ownership_and_keeps_the_target_protected_refusal`. Extend
  `RefreshFakes.BuildOrchestratorWithProtection` (`tests/GanttCreator.Office.ContractTests/RefreshFakes.cs:448-466`)
  to pass a real `ProtectionOwnershipSource` exposed as `fakes.ProtectionOwnership`; set
  `SheetProtection.UnprotectRefusal = HostRejected`, `SheetProtection.State` protected, and
  `fakes.Protection = SheetProtected`. Assert the outcome is `TargetProtected`,
  `SheetProtectionArming.IsArmed` is false, `ProtectionOwnership.AddInOwnsProtection` is false, and
  `Shapes.LockOwnedShapesCallCount` is 0.

**Exit criterion:** the six new arming facts and the orchestrator regression pass; every existing
`GanttRefreshOrchestratorTests` protection fact and `WorksheetProtectionWindowTests` fact still pass.

Commit: `fix: do not arm protection when the release is refused`.

### Phase 2 — a refused close protect invalidates the arming (P1, finding 5)

**Files**

- `src/GanttCreator.Office/WorksheetProtectionWindow.cs:152-170` — when
  `protectedOutcome` has a refusal **and** `_state.IsArmedFor(key)`:
  `_state.InvalidateFor(key)` and emit one line
  `gantt.protection window protect refused=<refusal> arming=invalidated`. Otherwise keep the
  present `Record` + `window close protected=…` line. A foreign-release window has no arming to
  invalidate.

**Tests added in this phase**

- `tests/GanttCreator.Office.ContractTests/WorksheetProtectionWindowTests.cs`:
  `A_refused_protect_at_close_invalidates_the_arming` (assert `state.IsArmed` false and state
  unprotected) and `A_refused_protect_at_close_is_recorded_once` (assert exactly one trace line
  contains both `refused=` and `arming=invalidated`).

**Exit criterion:** new facts pass; the existing refused-release and nesting facts unchanged.

Commit: `fix: invalidate protection arming when the window protect is refused`.

### Phase 3 — the toggles reset on a workbook change (P1, finding 4)

**Files**

- `src/GanttCreator.AddIn/RibbonStateService.cs:3607-3636` — add
  `ProtectionPreferences.Shared.Reset();` beside `RefreshSheetCommand.ResetProtectionArming()` and
  **before** any protect or snapshot capture. Order inside the handler:
  cancel pending → `ResetDeltaCache` → seed flag → `ResetProtectionArming()` → preferences reset →
  settings read (phase 5 moves this call here) → reconcile (phase 5) → chart facts → `Refresh`.
- `src/GanttCreator.Office/ProtectionPreferences.cs:75-84` — no behaviour change; the existing
  `Reset` comment already says it is called on a workbook change and becomes true.

**Tests added in this phase**

- `tests/GanttCreator.AddIn.Tests/RibbonStatePreferenceTests.cs` (or the activation test file):
  `A_workbook_change_resets_the_chart_toggle_before_the_reconcile`. Set
  `ProtectionPreferences.Shared.ChartLocked = false` and `CellsUnlocked = true` in a `try`, raise
  `RaiseWorkbookStateChanged`, assert the shared values are back to `true`/`false`; restore in
  `finally`. With the phase-5 fake reconciler available, also assert the fake observed
  `ChartLocked == true` when it was called. This file belongs to the `diagnostics-service`
  collection; keep the shared-state restore in the class `Dispose`.

**Exit criterion:** the new fact passes and every existing scheduler/toggle fact is unchanged.
`verify-quick.ps1` is the gate because the AddIn suite exercises the shared singletons.

Commit: `fix: reset the protection toggles when the workbook changes`.

### Phase 4 — the reconcile policy as a tested unit (findings 1, 7, 9, 10)

**Files**

- `src/GanttCreator.Core/GanttProtectionSwitch.cs` (new) — the one `ProtectGanttSheet` authority,
  shaped like `GanttAutoRefresh` (setting key, on/off text, `Parse`, `Protects`):
  absent or unreadable means **on**; only an explicit trimmed, case-insensitive `FALSE` opts out.
- `src/GanttCreator.Office/GanttRefreshOrchestrator.cs:176-177,1123-1126` — delete the private
  constant and predicate; call `GanttProtectionSwitch.Protects(settings)` at line 377. No behaviour
  change for the refresh path.
- `src/GanttCreator.Office/IWorksheetProtectionReconciler.cs` (new) — public, narrow, Office-only:
  `bool TryAdopt(GanttChartRef? chart, bool protects)`. Contract: never throws; `false` means "not
  adopted", not "error".
- `src/GanttCreator.Office/WorksheetProtectionReconciler.cs` (new) — constructed with
  `IWorksheetProtectionPort`, `ProtectionArmingState`, `ProtectionOwnershipSource` and an optional
  `Action<string>? trace`. Ordered body:
  1. `protects == false` → trace `reconciler noop reason=marker-off`, return false.
  2. already armed for the chart → trace `reconciler noop reason=already-armed`, return false.
  3. `Read`; `null` → trace `refused=WorksheetMissing`, return false.
  4. neither flag set → trace `noop reason=not-protected`, return false.
  5. `Unprotect`; refused → `ownership.Set(false, chart)`, trace
     `reconciler refused=<reason> step=release`, return false.
  6. `Protect(repairCells: true, chart)`; refused → `ownership.Set(false, chart)`, trace
     `reconciler refused=<reason> step=protect`, return false.
  7. `arming.MarkArmedFor(ArmingKeyFor(chart))`, `ownership.Set(true, chart)`, trace
     `reconciler adopted chart=<id>`, return true.
  It never takes an `IShapeWritePort`, so no shape can be read or locked on the open path.
- `tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:200-214` — add
  `src/GanttCreator.Office/WorksheetProtectionReconciler.cs` to the declared protection-control
  exception list with a comment mirroring `WorksheetProtectionArming.cs`.

**Tests added in this phase**

- `tests/GanttCreator.Core.Tests/GanttProtectionSwitchTests.cs` (new):
  `An_absent_key_keeps_protection_on`, `FALSE_opted_out_is_read_case_insensitively_and_trimmed`,
  `An_unreadable_value_keeps_protection_on`.
- `tests/GanttCreator.Office.ContractTests/WorksheetProtectionReconcilerTests.cs` (new):
  `TryAdopt_releases_then_protects_and_claims_the_chart`,
  `TryAdopt_does_not_claim_ownership_when_the_release_is_refused`,
  `TryAdopt_does_not_claim_ownership_when_the_protect_is_refused`,
  `TryAdopt_no_op_when_the_marker_is_false`,
  `TryAdopt_no_op_when_the_sheet_is_not_protected`,
  `TryAdopt_no_op_when_the_chart_is_already_armed`,
  `TryAdopt_no_op_when_the_sheet_cannot_be_read`,
  `TryAdopt_clears_a_stale_ownership_fact_when_the_release_is_refused`,
  `A_second_adopt_makes_no_host_call`,
  `Adopt_touches_only_the_protection_port`,
  `Adopt_for_chart_two_leaves_chart_one_armed_and_owned`.

**Exit criterion:** Core and Office new facts pass; the orchestrator's existing
`A_workbook_that_opts_out_is_never_protected` and
`Turning_the_setting_off_after_arming_releases_the_protection` are unchanged and green (they now
exercise the Core parser).

Commit: `feat: add the open-time protection reconciler`.

### Phase 5 — the typed activation seam and the wiring (findings 2, 3, 6, 9, 10)

**Before editing:** confirm `Excel.AppEvents_Event.WorkbookOpen` and
`Excel.AppEvents_WorkbookOpenEventHandler` against the installed PIA (the compiler is the authority;
do not assume the member or delegate name from memory).

**Files**

- `src/GanttCreator.Office/IExcelApplicationAdapter.cs:154-177` — add
  `IDisposable SubscribeWorkbookActivated(Action handler)` after `SubscribeSheetActivated`, with a
  default inert implementation (`InertSheetChangeSubscription.Instance`) and the same null guard.
- `src/GanttCreator.Office/ExcelApplicationAdapter.cs` — new nested
  `WorkbookActivatedSubscription` beside `SheetActivateSubscription` (around lines 220-296): it
  attaches one `WorkbookActivate` handler and one `WorkbookOpen` handler, invokes the subscriber for
  either, swallows a throwing handler, and removes both exactly once on dispose. Add the factory
  method beside `SubscribeSheetActivated` (around lines 180-228), returning the inert subscription
  when no application object is available.
- `src/GanttCreator.AddIn/RibbonEventWiring.cs:23-135` — add the sixth constructor argument
  `Action onWorkbookActivated` (null guard), the `_workbookActivatedSubscription` field, attach in
  `Subscribe()` before/after the existing workbook-state attach, and detach in `DetachAll()`.
- `src/GanttCreator.AddIn/RibbonStateService.cs`:
  - new field `_protectionReconciler`, `SetProtectionReconciler(IWorksheetProtectionReconciler?)`
    next to the other `Set…` seams (around lines 268-360), and a null assignment in `Teardown`
    (around lines 3669-3680);
  - new `private bool? _activeChartProtectsGanttSheet;`, set to `null` at the start of
    `LoadPlotSettingsFromWorkbook` and to `GanttProtectionSwitch.Protects(settings)` in its success
    block after the effective map is chosen (around lines 2200-2218);
  - `internal void Refresh()` (line 2409) becomes `internal void Refresh(bool reloadSettings = true)`
    with the same body; the flag only skips `LoadPlotSettingsFromWorkbook()`. All existing callers
    are source-compatible. `RefreshAfterTableChange` is unchanged.
  - new `private void ReconcileProtection()`: return when the marker is `null` or `ActiveChart()`
    is `null`; otherwise call `_protectionReconciler?.TryAdopt(chart, marker)` inside a guarded
    `try/catch` that records `gantt.protection reconcile failed type=<T>` through
    `CommandBoundary.Instance.WriteTechnicalRecord` (never catch-and-ignore).
  - new `private void OnWorkbookActivated()`: `_eventWiring?.CancelPendingRefresh();` then
    `ReconcileProtection();`. It performs no snapshot read (the existing shared handler already does
    that) and no render.
  - `OnWorkbookStateChanged` (line 3607) becomes: cancel → `ResetDeltaCache` → seed flag →
    `ResetProtectionArming()` → `ProtectionPreferences.Shared.Reset()` →
    `LoadPlotSettingsFromWorkbook()` (the one read) → `ReconcileProtection()` → chart facts →
    `Refresh(reloadSettings: false)`. The unconditional `RepairOutlineSymbols()` call is removed in
    phase 6.
  - `OnSheetActivated` (line 3577) adds `ReconcileProtection();` after
    `_eventWiring?.CancelPendingRefresh();` and before `Refresh();`.
  - `Activate()` (line 2334) passes `OnWorkbookActivated` to the `RibbonEventWiring` constructor and
    calls `ReconcileProtection()` once after `Refresh()`. `Refresh()` already performs the marker
    read, so the cold-start path is `Refresh(); ReconcileProtection();`. This closes the case where
    the add-in loads into an already-open workbook and the activation event was delivered before the
    subscription existed. It is idempotent with the activation event.
- `src/GanttCreator.AddIn/AddInHost.cs:154-188` — inject the live reconciler beside the catalogue
  reader:
  `SetProtectionReconciler(new WorksheetProtectionReconciler(new ExcelWorksheetProtectionPort(ExcelDnaUtil.Application, CommandBoundary.Instance.WriteTechnicalRecord), ProtectionArmingState.Shared, ProtectionOwnershipSource.Shared, CommandBoundary.Instance.WriteTechnicalRecord))`.
- `tests/GanttCreator.AddIn.Tests/TestExcelApplicationAdapter.cs` — add
  `WorkbookActivatedSubscribeCount`, `WorkbookActivatedDisposeCount`, `RefuseWorkbookActivatedSubscribe`,
  `RaiseWorkbookActivated()`, `RaiseWorkbookDeactivated()` and `RaiseNewWorkbook()`; the last two
  invoke only the existing shared handler so a test can prove the new path ignores them.

**Tests added in this phase**

- `tests/GanttCreator.Office.ContractTests/ExcelApplicationAdapterTests.cs`:
  `SubscribeWorkbookActivated_rejects_a_null_handler`,
  `SubscribeWorkbookActivated_without_an_application_returns_an_inert_subscription`,
  `SubscribeWorkbookActivated_invokes_the_handler_on_workbook_activate`,
  `SubscribeWorkbookActivated_invokes_the_handler_on_workbook_open`,
  `SubscribeWorkbookActivated_swallows_a_failing_handler`,
  `SubscribeWorkbookActivated_stops_invoking_after_dispose`,
  `SubscribeWorkbookActivated_removes_both_handlers_exactly_once`.
- `tests/GanttCreator.AddIn.Tests/RibbonEventWiringTests.cs`: extend the constructor null-guard
  facts for the sixth argument and add `The_activation_subscription_is_disposed_with_the_wiring`.
- `tests/GanttCreator.AddIn.Tests/RibbonStateActivationTests.cs` (new fake reconciler in the test
  support):
  `A_workbook_activation_reconciles_the_active_chart`,
  `A_workbook_state_change_does_not_reconcile`,
  `A_deactivate_event_does_not_reconcile`,
  `A_new_workbook_event_does_not_reconcile`,
  `Activate_reconciles_the_active_chart`,
  `Activation_on_a_non_chart_sheet_does_not_reconcile`,
  `A_workbook_state_change_reads_the_configuration_once`,
  `A_throwing_reconciler_does_not_escape_the_activation_handler`.
- `tests/GanttCreator.AddIn.Tests/RibbonStatePreferenceTests.cs` (or the activation file):
  `Chart_entry_reconciles_the_active_chart`, `Chart_entry_with_no_chart_does_not_reconcile`,
  `An_unreadable_configuration_does_not_reconcile`,
  `A_workbook_with_the_marker_off_passes_false_to_the_reconciler`.
- `tests/GanttCreator.AddIn.Tests/RibbonStateSnapshotTests.cs` or a dedicated reconcile test:
  `A_reconcile_schedules_no_refresh` — arm a fake scheduler/refresh counter and assert the
  activation and entry paths add zero scheduled passes.

**Exit criterion:** the new AddIn facts pass; the existing activation/snapshot facts pass with the
same one-capture-per-event counts; no test raises the workbook-state event and observes a host write
(the reconciler is a fake in every AddIn test).

Commit: `feat: reconcile chart protection on workbook activation and chart entry`.

### Phase 6 — delete the duplicate protect cycle (findings 6, 8, low)

**Files**

- `src/GanttCreator.AddIn/RibbonStateService.cs:3627` — remove the
  `RefreshSheetCommand.RepairOutlineSymbols();` call (already removed in phase 5's rewrite; verify no
  reference remains).
- `src/GanttCreator.AddIn/RefreshSheetCommand.cs:203-267` — delete `RepairOutlineSymbols()` with its
  XML remarks and its guarded `catch`. Keep `ResetProtectionArming`, `ResolveActiveChart`,
  `ResetDeltaCache` and every other member.
- `tests/GanttCreator.AddIn.Tests/RefreshSheetCommandTests.cs:241-262` — delete the
  `Only_the_workbook_state_path_repairs_the_outline_symbols` source pin. Its subject is gone; do not
  replace it with another source-text pin.

**Tests added in this phase**

- `tests/GanttCreator.AddIn.Tests/RefreshSheetCommandTests.cs` — one replacement fact:
  `The_outline_repair_is_not_reached_from_the_ribbon_path` is **not** added as a source pin. Instead
  the coverage is behavioural and already lives in phase 5: `Chart_entry_reconciles_the_active_chart`
  plus `TryAdopt_releases_then_protects_and_claims_the_chart` prove the only path that restores
  `EnableOutlining` is the reconcile's `Protect(repairCells: true)`. Record in the work item that
  the deletion is covered by those two facts, not by a source grep.

**Exit criterion:** `git grep RepairOutlineSymbols` returns no match in `src/` or `tests/`; the
AddIn suite is green with one fewer source pin and no lost behavioural coverage.

Commit: `refactor: fold the outline-symbol repair into the protection reconcile`.

### Phase 7 — the live-host integration gate

**Files**

- `tests/GanttCreator.Office.IntegrationTests/OpenTimeProtectionReconcileIntegrationTests.cs` (new,
  `[Trait("Category", "OfficeIntegration")]`, fixture-driven save/reopen as the existing live tests
  use):
  - `A_reopened_workbook_is_adopted_and_accepts_a_row_insert` — initialise, protect with
    `UserInterfaceOnly`, save, close, reopen the file, run the live reconciler with
    `ProtectsGanttSheet = TRUE`, assert adoption, then insert a row and assert success.
  - `A_password_protected_sheet_is_not_adopted_and_the_insert_refuses_target_protected` — protect
    with a password through COM, run the reconciler, assert `false`, no arming, no ownership, and a
    typed `TargetProtected` insert refusal.
  - `An_opted_out_workbook_is_left_as_the_user_saved_it` — marker `FALSE`; assert the reconciler
    makes no adoption and the sheet's protection flags are unchanged.
  - `A_second_chart_is_adopted_on_entry_without_arming_the_first` — two charts; adopt chart 2;
    assert arming/ownership for chart 2 only.

**Exit criterion:** each live fact passes on Excel 16.0 x64, and the existing protection integration
suite is unchanged.

Commit: `test: cover the reopened-workbook protection reconcile on the live host`.

### Phase 8 — ADR and documentation, then the gates

**Files and content**

- Apply exactly [`open-time-protection-adr-amendments.md`](open-time-protection-adr-amendments.md):
  `docs/adr/0055-add-in-owned-sheet-protection.md` (clause 3, the pre-refresh paragraph, the
  reopen consequence, a new open-time consequence, clause 4 and clause 5 notes),
  `docs/adr/0011-config-safe-repair-policy.md` (D1 sentence),
  `docs/adr/0058-ribbon-tab-context-and-active-sheet-gating.md` (dated amendment),
  `docs/adr/0078-multi-chart-sheets.md` (D7 sentence).
- `docs/REPO-MAP.md` — the Office row gains `IWorksheetProtectionReconciler` /
  `WorksheetProtectionReconciler`, `GanttProtectionSwitch` under Core, the activation-only
  subscription under Office, and the new test locations; the existing protection-arming entry point
  text is corrected.
- `docs/STATUS.md` — one factual row with the gate evidence.
- `docs/03-ROADMAP.md` — mark R5.26 implemented and record the live-gate result.
- Run `pwsh -NoProfile -File scripts/check-md-links.ps1` and
  `pwsh -NoProfile -File scripts/check-status.ps1`.

**Exit criterion:** ADRs and docs agree with the code; both doc gates pass.

Commits: `docs: amend ADR-0055, ADR-0011, ADR-0058 and ADR-0078 for open-time reconcile` and
`docs: record the R5.26 gate evidence`.

### Phase 9 — branch-final and live gates (human host)

```powershell
pwsh -NoProfile -File scripts/verify-quick.ps1
pwsh -NoProfile -File scripts/verify.ps1
pwsh -NoProfile -File scripts/verify-office.ps1
```

`verify.ps1` requires a clean tree after the last commit. `verify-office.ps1` runs on the reference
machine; record the Excel build and the seven live observations from the work item.

## 3. What each finding maps to

| Review finding | Severity | Phase | Resolution |
|---|---|---|---|
| 1 `Arm` claims ownership on a refused release | P0 | 1 | Success gate + disabled test |
| 2 event is not activation-only | P1 | 5 | New `SubscribeWorkbookActivated` fed by `WorkbookActivate` + `WorkbookOpen` |
| 3 chart entry and multi-chart uncovered | P1 | 5 | `OnSheetActivated` reconcile; per-chart adoption |
| 4 stale toggles | P1 | 3 | `ProtectionPreferences.Shared.Reset()` before the protect |
| 5 failed close protect leaves armed | P1 | 2 | Invalidate on refused close protect |
| 6 static live-Excel seam | P1 | 4, 5, 6 | Injected reconciler; `RepairOutlineSymbols` deleted |
| 7 marker is a switch, not proof | P1 | 1, 4, 8 | Success-gated adoption + ADR text |
| 8 two release/protect cycles | P2 | 6 | One cycle, outline repair folded/deleted |
| 9 second configuration read | P2 | 5 | Marker stored from the one read; `Refresh(false)` |
| 10 shape-lock sweep on open | P2 | 4 | Reconciler has no shape port |
| Source pin breaks | Low | 6 | Pin deleted with its subject |
| ADR-0058 navigation side effect | Low | 8 | Dated ADR-0058 amendment |
| Swallowed catch in the repair | Low | 6 | Deleted with the method; the reconciler records every refusal |

## 4. Test plan

### 4.1 Core

Project `tests/GanttCreator.Core.Tests`, file `GanttProtectionSwitchTests.cs`:

| Test | Asserts |
|---|---|
| `An_absent_key_keeps_protection_on` | An empty map protects; a one-chart workbook that never wrote the key is unchanged. |
| `FALSE_opted_out_is_read_case_insensitively_and_trimmed` | `" false "` and `"FALSE"` opt out. |
| `An_unreadable_value_keeps_protection_on` | A typo or any other token keeps protection on, matching the catalogue default and the previous orchestrator behaviour. |

### 4.2 Office contract

Project `tests/GanttCreator.Office.ContractTests`.

`WorksheetProtectionArmingTests.cs` (new):

| Test | Asserts |
|---|---|
| `Arm_does_not_mark_armed_when_the_release_is_refused` | `UnprotectRefusal = HostRejected`; `IsArmedFor(chart)` false; no `Protect` call. |
| `Arm_does_not_mark_armed_when_the_sheet_cannot_be_read` | `Read` returns null; not armed; no lock. |
| `Arm_never_locks_shapes_when_the_release_is_refused` | `LockOwnedShapesCallCount` is 0. |
| `Arm_marks_armed_and_locks_when_the_sheet_is_already_unprotected` | Unprotected state still arms and locks (the ADR-0055 back-fill path). |
| `Arm_marks_armed_after_releasing_a_protected_sheet` | Call order `Read, Unprotect`; armed; state released. |
| `Arm_releases_and_forgets_when_the_workbook_opts_out` | Armed then `protects:false` releases and invalidates. |

`GanttRefreshOrchestratorTests.cs`:

| Test | Asserts |
|---|---|
| `A_refused_release_does_not_claim_ownership_and_keeps_the_target_protected_refusal` | Outcome `TargetProtected`; arming false; ownership false; no lock sweep. |

`WorksheetProtectionWindowTests.cs`:

| Test | Asserts |
|---|---|
| `A_refused_protect_at_close_invalidates_the_arming` | `ProtectRefusal = HostRejected`; after dispose, arming false and the sheet stays unprotected. |
| `A_refused_protect_at_close_is_recorded_once` | Exactly one trace line carries `refused=` and `arming=invalidated`. |

`WorksheetProtectionReconcilerTests.cs` (new):

| Test | Asserts |
|---|---|
| `TryAdopt_releases_then_protects_and_claims_the_chart` | Calls `Read, Unprotect, Protect`; `Protect` got `repairCells: true`; armed; owned for the chart. |
| `TryAdopt_does_not_claim_ownership_when_the_release_is_refused` | No `Protect`; not armed; not owned; trace names `step=release`. |
| `TryAdopt_does_not_claim_ownership_when_the_protect_is_refused` | Released but protect refused; not armed; not owned; trace names `step=protect`. |
| `TryAdopt_no_op_when_the_marker_is_false` | No host call. |
| `TryAdopt_no_op_when_the_sheet_is_not_protected` | No host call; user's unprotected sheet not touched. |
| `TryAdopt_no_op_when_the_chart_is_already_armed` | No host call; the second entry costs a bool read. |
| `TryAdopt_no_op_when_the_sheet_cannot_be_read` | No host call; no claim. |
| `TryAdopt_clears_a_stale_ownership_fact_when_the_release_is_refused` | A previously owned chart is set false when the release is refused. |
| `A_second_adopt_makes_no_host_call` | Two adopts, one `Read, Unprotect, Protect` sequence in total. |
| `Adopt_touches_only_the_protection_port` | The only recorded calls are the protection port's; no shape writer exists in the type. |
| `Adopt_for_chart_two_leaves_chart_one_armed_and_owned` | Per-chart isolation in both memories. |

`ExcelApplicationAdapterTests.cs`:

| Test | Asserts |
|---|---|
| `SubscribeWorkbookActivated_rejects_a_null_handler` | `ArgumentNullException`. |
| `SubscribeWorkbookActivated_without_an_application_returns_an_inert_subscription` | No throw, inert dispose. |
| `SubscribeWorkbookActivated_invokes_the_handler_on_workbook_activate` | One call per `WorkbookActivate`. |
| `SubscribeWorkbookActivated_invokes_the_handler_on_workbook_open` | One call per `WorkbookOpen`. |
| `SubscribeWorkbookActivated_swallows_a_failing_handler` | The exception does not escape. |
| `SubscribeWorkbookActivated_stops_invoking_after_dispose` | Zero calls after dispose. |
| `SubscribeWorkbookActivated_removes_both_handlers_exactly_once` | Both removals counted once across two disposals. |

### 4.3 AddIn

Project `tests/GanttCreator.AddIn.Tests`.

`RibbonStateActivationTests.cs`:

| Test | Asserts |
|---|---|
| `A_workbook_activation_reconciles_the_active_chart` | One fake call with the active chart and the parsed marker. |
| `A_workbook_state_change_does_not_reconcile` | The shared state event performs zero reconcile calls (the deactivate/new-workbook exclusion). |
| `A_deactivate_event_does_not_reconcile` | Raising the deactivate event performs zero reconcile calls. |
| `A_new_workbook_event_does_not_reconcile` | Raising the new-workbook event performs zero reconcile calls. |
| `Activate_reconciles_the_active_chart` | The cold-start path adopts once. |
| `Activation_on_a_non_chart_sheet_does_not_reconcile` | No chart resolves; zero calls. |
| `A_workbook_state_change_reads_the_configuration_once` | The fake reader's `Read()` count increases by exactly one. |
| `A_throwing_reconciler_does_not_escape_the_activation_handler` | No exception escapes; one technical record names the type. |

`RibbonStatePreferenceTests.cs`:

| Test | Asserts |
|---|---|
| `Chart_entry_reconciles_the_active_chart` | Raising sheet activation with a resolved chart makes one call. |
| `Chart_entry_with_no_chart_does_not_reconcile` | Zero calls. |
| `An_unreadable_configuration_does_not_reconcile` | A refused read leaves the marker null and makes zero calls. |
| `A_workbook_with_the_marker_off_passes_false_to_the_reconciler` | One call with `protects=false`; the adopter itself then makes no host call. |
| `A_workbook_change_resets_the_chart_toggle_before_the_reconcile` | The fake observes `ChartLocked == true` even when the shared toggle was false. |
| `A_reconcile_schedules_no_refresh` | The scheduler's schedule count is unchanged by activation and entry. |

`RibbonEventWiringTests.cs`:

| Test | Asserts |
|---|---|
| `The_activation_handler_is_required` | A null sixth argument throws. |
| `The_activation_subscription_is_disposed_with_the_wiring` | One dispose per attach. |

### 4.4 Architecture

- `tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs` — the new reconciler file is
  classified as the same declared protection-control exception as
  `WorksheetProtectionArming.cs` and `ExcelWorksheetProtectionPort.cs`. No rule is suppressed.

### 4.5 Live Office

Project `tests/GanttCreator.Office.IntegrationTests`, file
`OpenTimeProtectionReconcileIntegrationTests.cs`:

| Test | Asserts |
|---|---|
| `A_reopened_workbook_is_adopted_and_accepts_a_row_insert` | Adoption succeeds after save/reopen and a real row insert writes. |
| `A_password_protected_sheet_is_not_adopted_and_the_insert_refuses_target_protected` | No adoption; typed refusal, not a raw COM error. |
| `An_opted_out_workbook_is_left_as_the_user_saved_it` | No adoption; protection flags unchanged. |
| `A_second_chart_is_adopted_on_entry_without_arming_the_first` | Chart 2 armed and owned; chart 1 untouched. |

Manual host record: the seven steps in the work item (save/reopen/Add row; non-chart open; two
charts; opt-out; password; unlocked chart; no `gantt.protection lock` line at open).

## 5. Risk table

| # | Risk | Type | Mitigation | Rollback |
|---|---|---|---|---|
| R1 | A refused `Unprotect` now leaves the first refresh at `TargetProtected` where the old code proceeded into a host error. | Regression / invariant | This is the intended correction; a positive test pins it; the explicit Refresh retries. | Phase 1 can stay; it is a bug fix. |
| R2 | `WorkbookOpen` and `WorkbookActivate` double-deliver or deliver in an unexpected order. | Live-Office only | Reconcile is idempotent; a second call makes no host call; the live gate records the observed order; one recorded retry is allowed. | Drop the `WorkbookOpen` subscription, keep `WorkbookActivate`. |
| R3 | `Application.ActiveWorkbook` during activation names the wrong workbook. | Live-Office only | The activation handler resolves the chart itself; a deletion/rename still refuses; the live gate checks chart 2. | Revert phase 5's wiring only. |
| R4 | Resetting the toggles on a workbook event resets a toggle the user set in the same workbook. | Regression | Reset only on a workbook-state event, which means the sheet context changed; the live unlocked-chart case is recorded. | Remove the one line in phase 3. |
| R5 | Deleting `RepairOutlineSymbols` leaves a chart's outline symbols greyed when the workbook opens elsewhere. | Product behaviour | Commands refuse off-chart; the first entry reconciles and `Protect` sets `EnableOutlining`; the live step checks the symbols after entry. | Restore the method for the no-chart case only. |
| R6 | The new reconciler writes protection outside a guard-first path and trips the architecture gate. | Invariant / gate | It is registered as the same declared exception as the existing protection policy and adapter. | Classification is one allowlist entry. |
| R7 | The reconciler is constructed with the wrong arming/ownership instances, so the refresh and the open disagree. | Regression | Both use `ProtectionArmingState.Shared` and `ProtectionOwnershipSource.Shared`, the same singletons `RefreshSheetCommand` holds; an AddIn fact proves the refresh then sees the arming. | Revert the `AddInHost` wiring. |
| R8 | A failed close protect still leaves `armed` true on a path not covered by phase 2. | Regression | Phase 2 covers the window; phase 1 covers the arm path; both have positive tests. | Revert phase 1 or 2 independently. |

Invariant risk summary: **no worksheet, schema, scene, render, dependency or offline change.** The
only product-contract change is the ADR-0055 amendment that open-time adoption of passwordless
protection is intended. That is stated, not implied.

## 6. Ordered task list with commit boundaries

| # | Task | Commit | Gate |
|---|---|---|---|
| 0 | Add the R5.26 roadmap row and the Phase 5 note; add this work item and the two plan files. | `docs: register R5.26 open-time protection reconcile` | `check-md-links`, `check-status` |
| 1 | Success-gate `Arm`; correct the `MarkArmedFor` remark; add the arming and orchestrator facts. | `fix: do not arm protection when the release is refused` | targeted Office facts, `verify-quick` |
| 2 | Invalidate arming on a refused close protect; add the two window facts. | `fix: invalidate protection arming when the window protect is refused` | targeted window facts, `verify-quick` |
| 3 | Reset the shared protection toggles on a workbook-state change; add the reset fact. | `fix: reset the protection toggles when the workbook changes` | targeted AddIn facts, `verify-quick` |
| 4 | Add `GanttProtectionSwitch`; route the orchestrator through it; add the reconciler and its facts; classify it in the architecture test. | `feat: add the open-time protection reconciler` | Core + Office facts, architecture, `verify-quick` |
| 5 | Add `SubscribeWorkbookActivated`; wire activation, cold start and chart entry; store the marker from the one read; add the adapter, wiring, state and no-schedule facts. | `feat: reconcile chart protection on workbook activation and chart entry` | AddIn + Office facts, `verify-quick` |
| 6 | Delete `RepairOutlineSymbols` and its source pin; confirm no reference remains. | `refactor: fold the outline-symbol repair into the protection reconcile` | AddIn suite, `git grep`, `verify-quick` |
| 7 | Add the live save/reopen, password, opt-out and multi-chart integration facts. | `test: cover the reopened-workbook protection reconcile on the live host` | `verify-office` on the reference host |
| 8 | Apply the four ADR amendments; update REPO-MAP and STATUS; mark the roadmap row. | `docs: amend ADR-0055, ADR-0011, ADR-0058 and ADR-0078 for open-time reconcile` then `docs: record the R5.26 gate evidence` | doc gates |
| 9 | Run `verify.ps1` on the clean tree; run `verify-office.ps1`; record the seven live steps. | none (evidence only) | branch-final |

Do not start at phase 4. Without phase 1, the open-time path would inherit the P0.

## 7. Open questions and conflicts

1. **`WorkbookOpen` vs `WorkbookActivate`.** The review asks for both. They can double-deliver; the
   reconcile is idempotent, so the cost is a bool read. If the live gate shows `WorkbookOpen`
   arriving before the workbook's charts are resolvable, the fallback is `WorkbookActivate` alone,
   with the activation handler unchanged. This is a host unknown, not a product decision.
2. **Cold start via `Activate()`.** If the add-in loads into an already-open workbook, the activation
   event may have fired before the subscription existed. Phase 5 adds one reconcile after the first
   `Refresh()` in `Activate()` to cover it. This is safe because the reconciler is injected and a
   test fake is inert; the old `RepairOutlineSymbols` was deliberately kept out of `Activate()` only
   because it read `ExcelDnaUtil.Application` directly, which this design removes.
3. **Deletion vs retention of `RepairOutlineSymbols`.** The review permits either. This plan deletes
   it because every command now runs on a chart sheet that reconciled on entry, and keeping it
   retains the static live-Excel seam and the duplicate cycle. If the live gate shows a case where a
   chart's symbols are still greyed after entry, restore the method for the no-chart case only.
4. **No owner decision is required.** The changes alter no schema, no dependency, no Office version
   and no user-visible feature beyond making the sheet editable on load. The ADR amendments record
   the one behavioural statement (open-time adoption of passwordless protection).
