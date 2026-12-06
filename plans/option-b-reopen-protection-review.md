# Option B reopen-protection review

VERDICT: **Do not ship Option B as written.** The direction is right, but a refined Option B′ is the best of the options reviewed.

SCOPE: The Option B proposal as supplied in the task, plus the code and ADRs it names: `RibbonStateService.cs`, `RefreshSheetCommand.cs`, `RibbonEventWiring.cs`, `GanttRefreshScheduler.cs`, the two lock-toggle commands, `ExcelApplicationAdapter.cs`, `WorksheetProtectionWindow.cs`, `WorksheetProtectionArming.cs`, `ExcelWorksheetProtectionPort.cs`, `ExcelWorksheetProtectionGuard.cs`, `ProtectionArmingState.cs`, `ProtectionOwnershipSource.cs`, `ProtectionPreferences.cs`, `GanttRefreshOrchestrator.cs`, `GanttCatalogues.cs`, `GanttChartResolution.cs`, and the arming/guard/window tests. ADR-0011, ADR-0055, ADR-0058 and ADR-0078.

Excluded: no build, no test run, no Office host. Every code claim below comes from reading the cited file and line. Host-only facts are labelled as unknown.

COUNTS: **1 blocker, 6 high, 3 medium, 3 low.**

TOP RISK: The arming path claims ownership even when the host refuses the release, so Option B would authorise writes to a sheet still protected by a password the add-in does not have.

---

## 1. What the code actually does

The reopen problem is real. The add-in resets its memory on every workbook-state event and never schedules a chart pass at activation.

- `RibbonStateService.OnWorkbookStateChanged()` calls `ResetProtectionArming()` and then `RepairOutlineSymbols()`, then only the ribbon `Refresh()`: [`RibbonStateService.cs:3619`](../src/GanttCreator.AddIn/RibbonStateService.cs:3619), [`RibbonStateService.cs:3627`](../src/GanttCreator.AddIn/RibbonStateService.cs:3627), [`RibbonStateService.cs:3635`](../src/GanttCreator.AddIn/RibbonStateService.cs:3635).
- `Refresh()` is a snapshot read, not a render: [`RibbonStateService.cs:2409`](../src/GanttCreator.AddIn/RibbonStateService.cs:2409).
- `Arm()` is only reached from the orchestrator during a real pass: [`GanttRefreshOrchestrator.cs:378`](../src/GanttCreator.Office/GanttRefreshOrchestrator.cs:378).
- Ownership is set to `protects && IsArmedFor(chart)`: [`GanttRefreshOrchestrator.cs:394`](../src/GanttCreator.Office/GanttRefreshOrchestrator.cs:394).

So after open, the guard sees a protected sheet with no ownership and returns `SheetProtected` until a refresh runs.

Two facts matter for the proposal's claims.

**Fact A: the event is not activation-only.**
`ExcelApplicationAdapter` routes `WorkbookActivate`, `WorkbookDeactivate` and `NewWorkbook` to the same handler with no event argument: [`ExcelApplicationAdapter.cs:425`](../src/GanttCreator.Office/ExcelApplicationAdapter.cs:425), [`ExcelApplicationAdapter.cs:426`](../src/GanttCreator.Office/ExcelApplicationAdapter.cs:426), [`ExcelApplicationAdapter.cs:427`](../src/GanttCreator.Office/ExcelApplicationAdapter.cs:427). There is no `WorkbookOpen` subscription. The handler cannot tell which event fired.

**Fact B: the outline repair already releases and re-protects.**
`RepairOutlineSymbols()` calls `port.Protect(chart)`: [`RefreshSheetCommand.cs:258`](../src/GanttCreator.AddIn/RefreshSheetCommand.cs:258). That call cycles protection when the sheet is already protected: [`ExcelWorksheetProtectionPort.cs:452`](../src/GanttCreator.Office/ExcelWorksheetProtectionPort.cs:452). It does not record arming or ownership, which is exactly why the guard still refuses after open.

That last point is the important one. Option B does not need a new release/protect cycle. The cycle already exists. The missing piece is success-gated bookkeeping.

---

## 2. Findings

| # | Severity | Where | Issue |
|---|----------|-------|-------|
| 1 | P0 | `WorksheetProtectionArming.cs:124`–`142` | `Arm()` marks armed even when the release is refused, so ownership is claimed over a password the add-in does not have. |
| 2 | P1 | `ExcelApplicationAdapter.cs:425`–`427` | Option B would fire on `WorkbookDeactivate` and `NewWorkbook`, not only on activation. |
| 3 | P1 | `RibbonStateService.cs:3577`; `GanttChartResolution.cs:91` | Opening on a non-chart sheet, then entering the chart sheet, never arms. Multi-chart arms only the active chart. |
| 4 | P1 | `ProtectionPreferences.cs:80`; `ToggleChartLockCommand.cs:86` | The toggles are not reset on workbook change; a stale `ChartLocked=false` makes the open re-protect with `DrawingObjects:=false`. |
| 5 | P1 | `WorksheetProtectionWindow.cs:160`; `ProtectionArmingState.cs:88` | A failed protect at window close leaves arming true, so ownership can be claimed with the sheet open. |
| 6 | P1 | `RefreshSheetCommand.cs:236` | The seam reads `ExcelDnaUtil.Application` directly, so AddIn tests would mutate the developer's live Excel. |
| 7 | P1 | `GanttCatalogues.cs:440`; `GanttRefreshOrchestrator.cs:1124` | `ProtectGanttSheet` is the user's switch, not proof of ownership; passwordless manual protection would be silently adopted and rewritten. |
| 8 | P2 | `RefreshSheetCommand.cs:232`; `WorksheetProtectionWindow.cs:121` | Keeping the outline repair and adding `Arm` plus a window makes two release/protect cycles, not one. |
| 9 | P2 | `RibbonStateService.cs:2187` | The snapshot read already loads the settings map on every workbook-state change; B's step 2 adds a second read. |
| 10 | P2 | `ExcelShapeWriter.Identity.cs:165` | `LockOwnedShapes()` reads every owned shape on open (up to ~95) when the `Locked` flags already persist. |

Low, one line each:

- The source-text pin `Only_the_workbook_state_path_repairs_the_outline_symbols` breaks if the call site is renamed or moved: [`RefreshSheetCommandTests.cs:242`](../tests/GanttCreator.AddIn.Tests/RefreshSheetCommandTests.cs:242).
- ADR-0058 says a sheet change renders nothing; a protection write on sheet entry is a new navigation side effect and is not recorded there: [`0058-ribbon-tab-context-and-active-sheet-gating.md:52`](../docs/adr/0058-ribbon-tab-context-and-active-sheet-gating.md:52).
- The `catch` in `RepairOutlineSymbols` swallows every failure, so a reconcile that silently does nothing is indistinguishable from one that worked: [`RefreshSheetCommand.cs:260`](../src/GanttCreator.AddIn/RefreshSheetCommand.cs:260).

---

## 3. Detail

### 1. Arming claims ownership on a refused release (P0)

Where: [`WorksheetProtectionArming.Arm`](../src/GanttCreator.Office/WorksheetProtectionArming.cs:97), lines 124 to 143.

What happens now: when the live sheet is protected, `Arm` calls `Unprotect` and passes the outcome to `Record`, which only writes a trace line. It never branches on the outcome. It then calls `LockOwnedShapes` and finally `MarkArmedFor` unconditionally: [`WorksheetProtectionArming.cs:126`](../src/GanttCreator.Office/WorksheetProtectionArming.cs:126), [`WorksheetProtectionArming.cs:142`](../src/GanttCreator.Office/WorksheetProtectionArming.cs:142). The `MarkArmedFor` documentation says it is "called only after a successful Protect": [`ProtectionArmingState.cs:88`](../src/GanttCreator.Office/ProtectionArmingState.cs:88). That is not true of `Arm`.

Why it matters: the orchestrator records ownership as `protects && IsArmedFor(chart)`: [`GanttRefreshOrchestrator.cs:394`](../src/GanttCreator.Office/GanttRefreshOrchestrator.cs:394). Once ownership is set, the guard returns `NotProtected` for that chart: [`ExcelWorksheetProtectionGuard.cs:161`](../src/GanttCreator.Office/ExcelWorksheetProtectionGuard.cs:161), [`ExcelWorksheetProtectionGuard.cs:224`](../src/GanttCreator.Office/ExcelWorksheetProtectionGuard.cs:224). On a sheet protected with a password, the add-in does not own the protection, cannot release it, and still authorises its own writes. The user then sees a raw host error halfway through a write instead of the actionable `TargetProtected` refusal.

This breaks the exact rule Option B step 5 claims to honour. ADR-0055 clause 3 says ownership is claimed only for protection this session applied, and that a refused arming keeps the existing `TargetProtected` refusal: [`0055-add-in-owned-sheet-protection.md:57`](../docs/adr/0055-add-in-owned-sheet-protection.md:57). The orchestrator comment repeats it: [`GanttRefreshOrchestrator.cs:385`](../src/GanttCreator.Office/GanttRefreshOrchestrator.cs:385).

Proof: code read. No orchestrator test refuses `Unprotect` and asserts arming stays false; the existing arming tests cover success, opt-out and an unlocked chart only: [`GanttRefreshOrchestratorTests.cs:2124`](../tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:2124), [`GanttRefreshOrchestratorTests.cs:2254`](../tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:2254). The rejection path is untested, which `AGENTS.md` forbids.

Fix: gate arming on a successful release, and claim ownership only after a successful protect.

Behaviour change: a password-protected sheet keeps the `TargetProtected` refusal instead of being claimed. That is the intended behaviour.

```csharp
public void Arm(bool protects, GanttChartRef? chart = null)
{
    GanttChartId key = ProtectionArmingState.ArmingKeyFor(chart);

    if (!protects)
    {
        if (_state.IsArmedFor(key))
        {
            Record(_port.Unprotect(chart), "release");
            _state.InvalidateFor(key);
        }

        return;
    }

    if (_state.IsArmedFor(key))
    {
        return;
    }

    WorksheetProtectionState? live = _port.Read(chart);
    if (live is { } current && (current.ContentsProtected || current.ShapesProtected))
    {
        ProtectionWriteOutcome released = _port.Unprotect(chart);
        Record(released, "reprotect");
        if (!released.Succeeded)
        {
            // A password we do not have. This is the user's protection, not ours.
            _state.InvalidateFor(key);
            return;
        }
    }

    if (_preferences.ChartLocked)
    {
        Record(_shapeWriter.LockOwnedShapes(), "lock");
    }

    _state.MarkArmedFor(key);
}
```

### 2. The handler fires on deactivation and on a new workbook (P1)

Where: [`ExcelApplicationAdapter.cs:425`](../src/GanttCreator.Office/ExcelApplicationAdapter.cs:425) to line 427.

What happens now: all three workbook-state events invoke the same handler, and the handler receives no argument. `OnWorkbookStateChanged` resets arming and runs the repair: [`RibbonStateService.cs:3607`](../src/GanttCreator.AddIn/RibbonStateService.cs:3607).

Why it matters: Option B would run on `WorkbookDeactivate`. The active chart is resolved from `Application.ActiveWorkbook`: [`ExcelGanttChartLocator.cs:47`](../src/GanttCreator.Office/ExcelGanttChartLocator.cs:47). Whether that points at the leaving or the entering workbook during `Deactivate` is host behaviour this review did not measure. Either way, the switch produces a deactivate run and an activate run. The deactivate run is wasted. If it targets the leaving workbook, the following activation resets the arming again. If it targets the entering workbook, it arms it, then the activation resets it and arms it again. That is two release/protect cycles per switch.

Fix: reconcile on activation only. Add a separate subscription for `WorkbookActivate` plus `WorkbookOpen`, or pass the event kind into the handler. Do not put the reconcile on the shared deactivate path.

### 3. Chart entry and multi-chart are not covered (P1)

Where: [`RibbonStateService.OnSheetActivated`](../src/GanttCreator.AddIn/RibbonStateService.cs:3577); [`GanttChartResolution.FindActive`](../src/GanttCreator.Core/GanttChartResolution.cs:91).

What happens now: `FindActive` returns `null` when the active sheet names no chart, deliberately: [`GanttChartResolution.cs:84`](../src/GanttCreator.Core/GanttChartResolution.cs:84). `OnSheetActivated` only cancels a pending refresh and calls `Refresh()`; it does not arm.

Why it matters: a workbook commonly opens on a summary or instructions sheet. Option B step 1 no-ops because no chart is active. The user then clicks the Gantt sheet. `OnSheetActivated` runs, but nothing arms the chart. The first Add row still refuses `TargetProtected` until an explicit Refresh. The same gap applies to a second chart: activation arms only the active chart, and entry to chart 2 does not arm it.

Fix: arm on entry to a chart sheet as well as on activation. Arming is idempotent, so the second entry costs a bool read. That covers the single-chart, non-chart-open case and every chart in a multi-chart workbook.

### 4. The toggles are stale, and the proposal's premise is false (P1)

Where: [`ProtectionPreferences.Reset`](../src/GanttCreator.Office/ProtectionPreferences.cs:80).

What happens now: `Reset()` sets `ChartLocked=true` and `CellsUnlocked=false`. Nothing in the production code calls it. The only callers of `ProtectionPreferences.Shared` are reads, plus the two toggle commands that assign one property: [`ToggleChartLockCommand.cs:86`](../src/GanttCreator.AddIn/ToggleChartLockCommand.cs:86), [`ToggleCellLockCommand.cs:86`](../src/GanttCreator.AddIn/ToggleCellLockCommand.cs:86). `OnWorkbookStateChanged` does not reset them.

Why it matters: `ProtectWorksheet` reads `ChartLocked` to decide `DrawingObjects`: [`ExcelWorksheetProtectionPort.cs:425`](../src/GanttCreator.Office/ExcelWorksheetProtectionPort.cs:425). If the user unlocks chart A and switches to workbook B, `ChartLocked` is still `false`. The existing `RepairOutlineSymbols` re-protects B with `DrawingObjects:=false`, which leaves B's chart draggable. Option B would then claim ownership of that weaker protection. This is partly pre-existing, but Option B makes it load-bearing on the open path.

The proposal's question 7 assumes a reset that does not exist. That assumption must be removed or the reset must be added.

Fix: reset or seed the toggles on workbook change before any protect. Option D (persist them) is a valid complement, not a substitute, because it does not establish ownership.

### 5. A failed protect at close leaves the session believing it is armed (P1)

Where: [`WorksheetProtectionWindow.Close`](../src/GanttCreator.Office/WorksheetProtectionWindow.cs:152); [`ProtectionArmingState.MarkArmedFor`](../src/GanttCreator.Office/ProtectionArmingState.cs:88).

What happens now: `Arm` marks armed before any protect runs: [`WorksheetProtectionArming.cs:142`](../src/GanttCreator.Office/WorksheetProtectionArming.cs:142). The window's `Close` only calls `Protect`; a refusal is logged and nothing is invalidated: [`WorksheetProtectionWindow.cs:164`](../src/GanttCreator.Office/WorksheetProtectionWindow.cs:164).

Why it matters: if the close protect fails, the sheet is left unprotected, but `IsArmedFor` is still true. Option B step 4 would then record ownership. The guard authorises writes, and the chart is no longer protected at rest. The window does retry on the next refresh, but only then.

Proof: code read. The window tests cover a release refusal, not a protect refusal: [`WorksheetProtectionWindowTests.cs:114`](../tests/GanttCreator.Office.ContractTests/WorksheetProtectionWindowTests.cs:114).

Fix: on a protect refusal at close, invalidate arming for that chart and do not set ownership. Log once. Leave the next Refresh as the recovery, as ADR-0055 already does for a refused protect.

### 6. The static live-Excel seam breaks test determinism (P1)

Where: [`RefreshSheetCommand.cs:236`](../src/GanttCreator.AddIn/RefreshSheetCommand.cs:236).

What happens now: `RepairOutlineSymbols` reads `ExcelDnaUtil.Application`, not the injected adapter. The `Activate` comment records why this mattered before: the same pattern wrote into the developer's live Excel and turned 9 tests red: [`RibbonStateService.cs:2371`](../src/GanttCreator.AddIn/RibbonStateService.cs:2371).

Why it matters: AddIn tests raise the workbook-state event through a fake adapter: [`AddInHostTests.cs:611`](../tests/GanttCreator.AddIn.Tests/AddInHostTests.cs:611), [`RibbonStateActivationTests.cs:95`](../tests/GanttCreator.AddIn.Tests/RibbonStateActivationTests.cs:95). Today the repair is mostly inert because it only reads. Option B would release and re-protect. If the developer has a Gantt workbook open, the test suite would mutate it.

Fix: put the reconcile behind an injected port on `RibbonStateService`, with a fake in tests. Keep `RepairOutlineSymbols` where it is for the outline case.

### 7. The marker is a switch, not proof of ownership (P1)

Where: [`GanttCatalogues.cs:440`](../src/GanttCreator.Core/GanttCatalogues.cs:440); [`GanttRefreshOrchestrator.cs:1124`](../src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1124).

What happens now: `ProtectGanttSheet` defaults to `TRUE`. A user can protect the Gantt sheet manually without a password while the marker stays `TRUE`. Option B would release that protection and re-protect with the add-in's fixed arguments, then claim ownership.

Why it matters: the release succeeds, so this is not a refusal. But the user's own Protect options are replaced by the add-in's options. ADR-0055 clause 1 already says a user who unprotects by hand is not fought with and the next refresh re-protects: [`0055-add-in-owned-sheet-protection.md:30`](../docs/adr/0055-add-in-owned-sheet-protection.md:30). Adopting the protection on open is a stronger statement. It must be stated in the ADR, not implied by a workbook switch.

Fix: state in ADR-0055 that open-time adoption of passwordless protection is intended, and that a password-protected sheet is never adopted. Gate on a successful release and a successful protect, not on the marker alone.

### 8. Two release/protect cycles, not one (P2)

Where: [`RefreshSheetCommand.cs:232`](../src/GanttCreator.AddIn/RefreshSheetCommand.cs:232); [`ExcelWorksheetProtectionPort.cs:452`](../src/GanttCreator.Office/ExcelWorksheetProtectionPort.cs:452); [`WorksheetProtectionWindow.cs:121`](../src/GanttCreator.Office/WorksheetProtectionWindow.cs:121).

What happens now: `RepairOutlineSymbols` already calls `port.Protect`, which releases and re-protects when needed. Option B then opens a window and calls `Arm`, which releases again, and the window close protects again.

Why it matters: the proposal says B is the smallest change. It is larger than needed. It also doubles the host calls on open, and the two cycles have different success handling, which is how the P0 can hide.

Fix: use one cycle. The cleanest is to make the existing repair return its `ProtectionWriteOutcome`, and record arming and ownership only when it succeeded. If a shape-lock back-fill is wanted, do it inside that one release.

### 9. A second configuration read is unnecessary (P2)

Where: [`RibbonStateService.LoadPlotSettingsFromWorkbook`](../src/GanttCreator.AddIn/RibbonStateService.cs:2187).

What happens now: `Refresh()` calls `LoadPlotSettingsFromWorkbook()`, which reads the whole configuration: [`RibbonStateService.cs:2200`](../src/GanttCreator.AddIn/RibbonStateService.cs:2200). This already happens on every workbook-state change: [`RibbonStateService.cs:2411`](../src/GanttCreator.AddIn/RibbonStateService.cs:2411).

Why it matters: Option B step 2 says it reads `tblGanttSettings.ProtectGanttSheet`. That would be a second read of the same table on the same event. The snapshot read can expose the marker beside the other settings it already reads.

Fix: store the marker from the existing read and let the reconcile consume it. If the reconcile must run before the read, split the read out rather than reading twice.

### 10. The shape lock costs one host read per owned shape (P2)

Where: [`ExcelShapeWriter.LockOwnedShapes`](../src/GanttCreator.Office/ExcelShapeWriter.Identity.cs:165).

What happens now: for each owned shape it reads `Locked` and writes only when the shape is unlocked: [`ExcelShapeWriter.Identity.cs:200`](../src/GanttCreator.Office/ExcelShapeWriter.Identity.cs:200).

Why it matters: the write is usually skipped, but the read is not. A 95-shape chart pays 95 host reads on open for no change. `Locked` persists in the file, so the back-fill is not needed on every open.

Fix: skip `LockOwnedShapes` on the open path. Keep it in the refresh arming path, which is the one-time back-fill ADR-0055 describes: [`0055-add-in-owned-sheet-protection.md:70`](../docs/adr/0055-add-in-owned-sheet-protection.md:70). If a back-fill is desired on open, make it a single guarded pass with a measurable budget, not an unconditional step.

---

## 4. Answers to the ten review questions

| Question | Answer |
|---|---|
| 1. Is B correct against the event flow? | No. `WorkbookActivate`, `WorkbookDeactivate` and `NewWorkbook` share one handler with no event argument (`ExcelApplicationAdapter.cs:425`–`427`). B would fire on switch, twice. The active chart is read from `Application.ActiveWorkbook`, so the deactivate target is host-defined. Per-chart keying (ADR-0078 D7) is right in principle, but B arms only the active chart. |
| 2. Does B conflict with ADR-0055 clause 3? | Yes, as written. `Arm` marks armed on a refused release (`WorksheetProtectionArming.cs:142`). The clause and the consequences bullet at `0055:177` both need amendment. Safe only if ownership is gated on a successful release and protect. |
| 3. Is `RepairOutlineSymbols` the right seam? | No. It already cycles protection, so B doubles the cycle. It is static over live Excel, so tests would mutate the developer's workbook. It has no configuration read. Use a separate injected step, and keep the outline repair where it is. |
| 4. Does `Arm` mark before the close re-protects? | Yes. `Arm` marks armed before any protect. The `using` scope closes on an exception, but a failed `Protect` at close leaves armed true and the sheet open. |
| 5. Skip `LockOwnedShapes` on activation? | Yes. `Locked` persists, and the call reads every owned shape. The back-fill belongs to the refresh arm path. |
| 6. Edge cases. | First run, no chart, chart-less sheet, non-Gantt sheet: no-op, as B says. Missing or unreadable configuration: no-op; do not protect or claim. Marker `FALSE`: no-op. Password-protected: no-op and keep `TargetProtected`, but only after finding 1 is fixed. User protected after the last refresh: passwordless is adopted; a password is refused. |
| 7. `ProtectionPreferences.Reset()` and suspension. | The premise is false: `Reset()` has no production caller (`ProtectionPreferences.cs:80`). Stale `ChartLocked` changes the protect arguments (`ExcelWorksheetProtectionPort.cs:425`) and the ribbon toggle state. `IsSuspended` does not affect B, because B schedules no pass; it does affect Option A. |
| 8. Re-entrancy or event storm? | No `SheetChange` is expected from a protect, an outline set, or `Locked` writes; format and protection changes do not raise cell changes. This is inference, not measured. The real duplication is the deactivate plus activate pair, each ending in a snapshot read and a tab activation. |
| 9. Mandatory tests. | Listed in section 8. At minimum: positive tests for the marker `FALSE`, unreadable configuration, password refusal, and failed protect; the live save/reopen/Add-row gate. Existing tests that break: the source pin, and any AddIn test that raises the workbook-state event once the reconcile is live. |
| 10. Is B better than A, C, D? | Not as written. B′ (section 6) is. A is a full render on open and is blocked by `IsSuspended`; C breaks protected-at-rest; D does not fix ownership. |

---

## 5. Required ADR amendments

**ADR-0055 clause 3.** Add, after the sentence at line 62:

> Ownership is also established when the add-in re-applies protection on open or on entry to a chart sheet. When the workbook's `ProtectGanttSheet` marker is `TRUE`, the add-in releases the sheet, re-applies its own `Protect(DrawingObjects, Contents, UserInterfaceOnly)` and only then records arming and ownership. A release the host refuses (a password this add-in does not have) records nothing and keeps the `TargetProtected` refusal. A protect the host refuses records nothing. The marker is the user's switch, not proof; the successful release-and-protect is the proof.

**ADR-0055 Consequences.** Replace the bullet at line 177:

> Losing `UserInterfaceOnly` on reopen is silent. When `ProtectGanttSheet` is `TRUE` and the release succeeds, the add-in re-applies protection and claims ownership on workbook activation and on entry to a chart sheet, so the first command needs no manual Refresh. A workbook whose marker is `FALSE`, whose configuration is unreadable, or whose protection cannot be released stays fully protected, and its commands refuse `TargetProtected` until an explicit Refresh.

Also amend the sentence at line 154 to say the pre-refresh refusal now applies only to the cases above.

**ADR-0011 D1.** Add one sentence: reading `ProtectGanttSheet` and re-asserting protection is not a configuration repair. It writes no configuration, and it creates, deletes, and renames nothing.

**ADR-0058.** Add to the decision or consequences: entering a chart sheet may re-assert the sheet's protection. It still never renders, and it never activates a tab by itself.

**ADR-0078 D7.** Add: arming on entry is per chart. A workbook opened on a non-chart sheet arms a chart when the user first enters it, not all charts at open.

---

## 6. Recommended design (Option B′)

B′ keeps Option B's goal and removes the parts that make B unsafe or larger than needed.

1. **Activation-only trigger.** Add `SubscribeWorkbookActivated` to the adapter, fed by `WorkbookActivate` and `WorkbookOpen`. Leave `WorkbookDeactivate` on the existing snapshot path. This is a change to `IExcelApplicationAdapter` and its fake.
2. **Entry trigger.** On `OnSheetActivated`, when the active chart resolves, run the same reconcile. Arming is idempotent, so re-entry costs a bool read.
3. **One settings read.** Reuse the map `LoadPlotSettingsFromWorkbook` already reads. Do not add a second read.
4. **One release/protect cycle.** Extend the existing repair cycle, or add a small `TryAdoptProtection` that reads, unlocks, protects, and returns the outcome. Do not nest `Arm` inside a second window.
5. **Success-gated bookkeeping.** Mark arming and ownership only when the release succeeded and the protect succeeded. Fix `Arm` at the same time, because the refresh path has the same defect.
6. **No shape lock on open.** `Locked` persists. Keep `LockOwnedShapes` in the refresh arm path.
7. **Reset the toggles on workbook change.** Call `ProtectionPreferences.Reset()` (or seed from settings) before the protect, so `DrawingObjects` cannot come from the previous workbook.
8. **Injectable seam.** The reconcile takes ports, so AddIn tests never touch `ExcelDnaUtil.Application`.

Sketch:

```csharp
// Called only from the activation path and from chart entry.
internal static bool TryAdoptProtection(
    IWorksheetProtectionPort port,
    ProtectionArmingState arming,
    ProtectionOwnershipSource ownership,
    GanttChartRef chart)
{
    WorksheetProtectionState? live = port.Read(chart);
    if (live is not { ContentsProtected: true })
    {
        return false; // nothing to adopt; the next refresh already handles it
    }

    ProtectionWriteOutcome released = port.Unprotect(chart);
    if (!released.Succeeded)
    {
        return false; // a password we do not have: keep TargetProtected
    }

    ProtectionWriteOutcome protectedOutcome = port.Protect(repairCells: true, chart);
    if (!protectedOutcome.Succeeded)
    {
        return false; // never claim a protection we did not apply
    }

    arming.MarkArmedFor(ProtectionArmingState.ArmingKeyFor(chart));
    ownership.Set(true, chart);
    return true;
}
```

`port.Protect` sets `EnableOutlining` before protecting, so the outline repair is preserved: [`ExcelWorksheetProtectionPort.cs:482`](../src/GanttCreator.Office/ExcelWorksheetProtectionPort.cs:482). That means the reconcile can replace the chart-specific part of `RepairOutlineSymbols` for a resolved chart. Keep `RepairOutlineSymbols` for the no-chart case, where the outline still needs repair.

Behaviour change: none for a normal reopen. A password-protected sheet now keeps `TargetProtected`; that is the intended change from finding 1.

---

## 7. Alternatives comparison

| Option | Verdict | Why |
|---|---|---|
| **A: schedule the automatic pass on activation** | Worse | A full scene rebuild on open. `ScheduleCommandRefresh` returns early while `IsSuspended` is true, so it does not recover when auto-refresh is off or the chart is unlocked: [`GanttRefreshScheduler.cs:322`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:322), [`GanttRefreshScheduler.cs:252`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:252). It also fires on deactivate and inherits the finding 1 arming defect, then proceeds past the guard into a full mutation. |
| **B: arm on activation** | Right goal, wrong details | As written it has the P0, fires on deactivate, misses chart entry and multi-chart, reads the toggles stale, and doubles the protect cycle. |
| **B′: refined B** | Best | Small, no scene rebuild, protected at rest, one cycle, success-gated, covers entry and multi-chart. |
| **C: unprotect before save/close** | Reject | The file is left unprotected at rest. That contradicts ADR-0055's whole decision and lets the chart be dragged before any code runs. |
| **D: persist the two toggles** | Useful complement only | Fixes the stale-toggle problem (finding 4) but establishes no ownership. On its own, the first command still refuses. |
| **G: every mutating command releases foreign protection** | Not better | Only `Copy Editable`, Duplicate and Send to PowerPoint pass `releaseForeignProtection: true` today: [`CopyEditableCommand.cs:257`](../src/GanttCreator.AddIn/CopyEditableCommand.cs:257). Spreading it to the refresh and every row command is a wider change and still does not establish ownership. |
| **E: authorise by marker plus protection flags** | Reject | Excel does not report `UserInterfaceOnly`, and the marker is user-controlled. ADR-0055 deliberately refuses to authorise protection it cannot prove: [`0055:57`](../docs/adr/0055-add-in-owned-sheet-protection.md:57). |

---

## 8. Required tests

Per `AGENTS.md`, every new rejection branch ships a positive test in the same commit, and the bug fix starts with a failing regression test.

Contract tests:

1. `Arm_DoesNotMarkArmed_WhenReleaseIsRefused`: fake port returns `HostRejected`; assert `IsArmedFor` is false and no lock write happened.
2. `TryAdoptProtection_DoesNotClaimOwnership_WhenProtectFails`: fake protect refuses; assert ownership false and arming false.
3. `TryAdoptProtection_NoOp_WhenMarkerIsFalse`: assert no `Unprotect` and no `Protect` call.
4. `TryAdoptProtection_NoOp_WhenConfigurationIsUnreadable`: assert no host write.
5. `TryAdoptProtection_NoOp_WhenNoChartResolves`: assert no host write.
6. `ProtectionPreferencesReset_OnWorkbookChange`: unlock the chart, raise the workbook change, assert `ChartLocked` is true before any protect.
7. `Deactivate_DoesNotReconcile`: raise deactivate; assert no protect call. This requires the new activation-only subscription.
8. `ChartEntry_ArmsOnce`: raise sheet activation twice; assert one release and one protect in total.
9. `LockedShapes_AreNotRead_OnOpen`: assert `LockOwnedShapes` is not called by the reconcile.
10. `Guard_KeepsTargetProtected_ForPasswordProtectedSheet`: end-to-end with the fake ownership source; assert `SheetProtected`.

Live Office gate (`verify-office.ps1`):

- Save, reopen, click Add row without Refresh. The row is added.
- Save, reopen on a non-chart sheet, enter the chart sheet, click Add row. The row is added.
- Save, reopen in a two-chart workbook, enter chart 2, click Add row. The row is added to chart 2 only.
- Reopen a workbook whose `ProtectGanttSheet` is `FALSE`. No protect write; the sheet stays as the user left it.
- Reopen a password-protected sheet. The command refuses with `TargetProtected`, not a raw COM error.
- Reopen a workbook whose chart the user unlocked before saving. The open must not re-lock it with stale toggles.

Existing tests likely to break:

- `Only_the_workbook_state_path_repairs_the_outline_symbols` (source pin): [`RefreshSheetCommandTests.cs:242`](../tests/GanttCreator.AddIn.Tests/RefreshSheetCommandTests.cs:242).
- Any AddIn test that raises `RaiseWorkbookStateChanged` once the reconcile is live: [`AddInHostTests.cs:611`](../tests/GanttCreator.AddIn.Tests/AddInHostTests.cs:611), [`RibbonStateActivationTests.cs:95`](../tests/GanttCreator.AddIn.Tests/RibbonStateActivationTests.cs:95), [`RibbonStatePreferenceTests.cs:413`](../tests/GanttCreator.AddIn.Tests/RibbonStatePreferenceTests.cs:413), [`RibbonStateSnapshotTests.cs:126`](../tests/GanttCreator.AddIn.Tests/RibbonStateSnapshotTests.cs:126).
- The orchestrator arming tests if `Arm` is success-gated: [`GanttRefreshOrchestratorTests.cs:2124`](../tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:2124), [`GanttRefreshOrchestratorTests.cs:2254`](../tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs:2254). These should still pass; a failure means a test encoded the bug.
- `AddInHostTests` teardown: [`AddInHostTests.cs:248`](../tests/GanttCreator.AddIn.Tests/AddInHostTests.cs:248).

---

## 9. Recommended implementation order

1. **Fix `Arm` success-gating** and add the positive test. This is the root cause and it affects the refresh path today.
2. **Add activation-only subscription** (`WorkbookActivate` plus `WorkbookOpen`) and the deactivate no-op test.
3. **Add the chart-entry reconcile** on `OnSheetActivated` and the arming-once test.
4. **Reset or seed `ProtectionPreferences`** on workbook change, with the stale-toggle test.
5. **Implement `TryAdoptProtection`** as an injected step, reusing the existing settings read. Gate on the marker, a successful release, and a successful protect.
6. **Record ownership only on success**, and add the password and protect-failure tests.
7. **Remove the duplicate cycle**: let the reconcile replace the chart-specific part of `RepairOutlineSymbols`, and keep the repair for the no-chart case.
8. **Run the live Office gate** for save/reopen, non-chart open, multi-chart, opt-out, and password.
9. **Amend the ADRs** from section 5 in the same change as the behaviour.

Do not start at step 5. Without step 1, Option B records ownership over a protection it cannot release, which is the P0.

---

## 10. Questions and unknowns

- Does `Application.ActiveWorkbook` during `WorkbookDeactivate` name the leaving or the entering workbook? This review did not measure it. It decides how much work a deactivate run wastes, not whether it must be removed.
- Should an unprotected sheet whose marker is `TRUE` be protected on open? The proposal no-ops. The owner's phrase "protected at rest" suggests protecting it, but ADR-0055 says the next refresh re-protects and a user who unprotects by hand is not fought with. Default assumed here: no-op on open, protect on the next refresh.
- Does `Shape.Locked` persist across save and reopen in every supported Excel version? ADR-0055 treats the back-fill as one-time, which implies it does: [`0055:180`](../docs/adr/0055-add-in-owned-sheet-protection.md:180). Not re-measured here.
- `EnableOutlining` is not saved: [`ExcelWorksheetProtectionPort.cs:439`](../src/GanttCreator.Office/ExcelWorksheetProtectionPort.cs:439). Any open-time reconcile must set it before `Protect`, which the existing `ProtectWorksheet` already does. Confirm in the live gate.

NEXT: code mode, in the order in section 9. Architect mode owns the ADR-0055/0058/0078 wording. This mode re-reviews after step 5.
