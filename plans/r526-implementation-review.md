# R5.26 implementation review — Option B′ open-time worksheet-protection reconcile

VERDICT: **Ship with fixes.**

SCOPE: the diff `9ae79bae^..277dce2d` (44 files, 3,369 insertions, 200 deletions) and the spec it must satisfy: `AGENTS.md`, `docs/work-items/R5.26-open-time-protection-reconcile.md` (D1–D10 and acceptance criteria), ADR-0055 / 0011 / 0058 / 0078, `plans/open-time-protection-reconcile-plan.md`, `plans/option-b-reopen-protection-review.md`, `docs/02-ARCHITECTURE.md`, `docs/04-TEST-STRATEGY.md`, `docs/08-TEST-CHECKLIST.md`. Excluded: no build, no test run, no Excel host. Every host-only claim below is marked as inference or unverifiable.

COUNTS: **0 blockers, 2 high, 3 medium, 4 low.**

TOP RISK: `WorkbookActivate` is subscribed twice — once on the shared snapshot subscription and once on the new activation subscription — so every activation reads the configuration twice, refreshes the ribbon twice, and on the observed `WorkbookOpen -> WorkbookActivate` open order runs a second release/protect cycle after briefly wiping the first adoption.

Gates: `verify-quick.ps1`, `verify.ps1` and `verify-office.ps1` were **Not run** by this review. The work item records them as green on 2026-12-06; this report does not re-verify that record.

---

## 1. Findings (top five)

| ID | Severity | File:line | Claim | Evidence | Required change |
|---|---|---|---|---|---|
| F1 | high | `src/GanttCreator.Office/ExcelApplicationAdapter.cs:572` | `WorkbookActivate` is attached to both the shared snapshot subscription and the new activation subscription, so one activation runs `OnWorkbookStateChanged` and `OnWorkbookActivated`. | `ExcelApplicationAdapter.cs:572` (shared attaches `WorkbookActivate`); `:267-269` (activation attaches it again); `RibbonEventWiring.cs:104-105` (shared attached first); `RibbonStateService.cs:2495-2500` (`Refresh()` reloads settings); `:3766` (shared handler calls `Refresh()`); `:3722-3727` (activation handler resets, reads, reconciles); `:3734-3739` (comment claims the shared path is deactivate/new-workbook only); work item acceptance criterion 13 and D2. Live order `WorkbookOpen -> WorkbookActivate` is recorded at work-item line 225. | Remove `WorkbookActivate` from `WorkbookStateSubscription` (keep `WorkbookDeactivate` and `NewWorkbook`), update `IWorkbookStateSubscriptionStatus` consumers and the adapter tests, and make the AddIn fake raise both sinks for one activation. Add a test that one activation performs one configuration read and one reconcile. |
| F2 | high | `src/GanttCreator.Office/WorksheetProtectionReconciler.cs:96-129` | A successful release followed by an unreadable/not-released re-read, or a refused `Protect`, leaves the sheet released and never re-protects it. | `:96-107` (re-read not released → clear ownership, return); `:109-117` (refused release → return); `:119-129` (refused protect → clear ownership/arming, return). Tests `WorksheetProtectionReconcilerTests.cs:67-88` and `:112-131` assert calls, arming and ownership but never the sheet's final protection state. Contrast `WorksheetProtectionWindowTests.cs:263-281`, which explicitly asserts the sheet is left open for the window's accepted failure path. | On a post-release failure, attempt a best-effort `Protect` (or a targeted restore) and record the outcome; add a test that the sheet ends protected when the re-read or protect fails. Behaviour change: the sheet stays protected on a failed reconcile. |
| F3 | medium | `src/GanttCreator.Office/WorksheetProtectionReconciler.cs:119-134` | Protect success is inferred from "the call did not throw"; the observed-state rule is applied only to the release. | `TryAdopt` marks armed and owned immediately after `_port.Protect` returns `Ok`, with no re-read (`:119-134`). `ExcelWorksheetProtectionPort.ProtectWorksheet` still sets `cycled = true` from a non-throwing `Unprotect` (`ExcelWorksheetProtectionPort.cs:456-471`). The work item's own corrective list (lines 269-275) names this gap; it was not applied. `ExcelTypeOptionsMaterialiser.cs:232-250` also treats a null `Read` as "no release needed", while `IsStillProtected` treats null as protected. | Re-read after `Protect` and refuse/record when the expected flags are not set; make `ProtectWorksheet`'s `cycled` fact reflect a re-read. Add a fake `ProtectLeavesUnprotected` and a positive test. |
| F4 | medium | `src/GanttCreator.Office/WorksheetProtectionWindow.cs:164-182` | A refused close protect invalidates arming but leaves ownership `true`; the guard authorises by ownership. | `Close` calls `_state.InvalidateFor(key)` only (`:171-177`); `ProtectionArmingState.InvalidateFor` touches only the arming set (`ProtectionArmingState.cs:119-125`); `ExcelWorksheetProtectionGuard.ProtectedOutcome`/`QueryForChart` authorise on `_ownershipSource` (`ExcelWorksheetProtectionGuard.cs:161,224`); the orchestrator set ownership earlier in the same pass (`GanttRefreshOrchestrator.cs:383-388`). Acceptance criterion 3 covers arming, so the criterion passes; the ownership half is missing. | Clear ownership when the window invalidates arming: inject `ProtectionOwnershipSource` into `WorksheetProtectionWindow` (or add one shared invalidation helper) and add `A_refused_protect_at_close_clears_ownership`. |
| F5 | medium | `tests/GanttCreator.AddIn.Tests/TestExcelApplicationAdapter.cs:223-242` | The AddIn fake raises the two subscriptions independently, so the one-read test cannot model a real `WorkbookActivate` and cannot catch F1. | `RaiseWorkbookStateChanged` invokes only the shared handler (`:224`); `RaiseWorkbookActivated` invokes only the activation handler (`:230`). `A_workbook_state_change_reads_the_configuration_once` uses `RaiseWorkbookStateChanged` only (`RibbonStateActivationTests.cs:309-324`). The real adapter attaches `WorkbookActivate` to both (`ExcelApplicationAdapter.cs:572,267`). The live suite constructs the reconciler directly and only prints the observed delivery order (`OpenTimeProtectionReconcileIntegrationTests.cs:160-165`; work item finding 3). | Make the fake model one real activation: raise both sinks from `RaiseWorkbookActivated`, or add `RaiseWorkbookActivatedWithStateChanged`, and assert one read / one capture / one reconcile. |

## 2. Findings (remaining)

| ID | Severity | File:line | Claim | Evidence | Required change |
|---|---|---|---|---|---|
| F6 | low | `docs/STATUS.md:9` | The status claims `OnWorkbookActivated` "reads the configuration once" and the activation subscription makes deactivate/new-workbook "stay snapshot-only"; at event level the shared handler also runs on activation, so the activation reads twice. | `docs/STATUS.md:9`; F1 evidence; `docs/03-ROADMAP.md` R5.26 status block. | Correct the status/work-item wording after F1 is fixed, or in the same docs commit. |
| F7 | low | `src/GanttCreator.Office/WorksheetProtectionArming.cs:132-172` | One refused release emits three trace lines, not one. | `:132-134` (`contents=… shapes=…`); `:148` (`reprotect refused=…`); `:165-172` (`not-owned reason=release-refused`). | Drop the duplicate `Record(released, "reprotect")` call, or fold the refusal into the single not-owned line. |
| F8 | low | `src/GanttCreator.Office/ExcelChartSheetDuplicator.cs:390-391` | `UnprotectCopy` now supplies the sentinel, but every test overrides the seam, so the new value and the changed failure mode are untested. | The seam is virtual and overridden at `ExcelChartSheetDuplicatorTests.cs:278`; no test asserts the sentinel on this path. Duplicate on a user-password source now refuses immediately (`:121-129`) instead of prompting; the work item's test list does not mention it. | Add one test that the copy release passes `WorksheetProtectionReleaseSentinel.Value`, or record the live/manual outcome; mention the behaviour change in the work item. |
| F9 | low | `docs/work-items/R5.26-open-time-protection-reconcile.md:107-108` | The exclusion says the repair release window and `releaseForeignProtection` are unchanged, but the sentinel lives in the shared port, so the repair path's release also changed from `Type.Missing` (prompt) to the sentinel (immediate refusal). | Exclusion text at lines 107-108; `WorkbookRepairProtectionScope.cs:71-87` builds the shared port; `ExcelWorksheetProtectionPort.cs:685` supplies the sentinel. | Correct the work item (and confirm the ADR-0055 "every release" wording covers the repair path). |

---

## 3. Spec-compliance matrix

### Design decisions

| Item | Result | Evidence |
|---|---|---|
| D1 — `Arm` success-gated on an observed release | **Pass** | `WorksheetProtectionArming.cs:136-174`; `WorksheetProtectionArmingTests.cs:19-101`; orchestrator regression `GanttRefreshOrchestratorTests.cs:2269-2320`. |
| D2 — activation-only trigger; deactivate/new-workbook snapshot-only | **Fail** | F1. The new subscription is correct, but `WorkbookActivate` was not removed from the shared subscription (`ExcelApplicationAdapter.cs:572`). |
| D3 — chart entry runs the same reconcile | **Pass** | `RibbonStateService.cs:3666-3675`; `RibbonStatePreferenceTests.cs:585-616`. |
| D4 — marker from the activation read; no second read | **Fail** | The activation handler reads once, but the shared handler also reads on the same event (F1). |
| D5 — injected reconciler, no static live Excel | **Pass** | `AddInHost.cs:173-183`; `RibbonStateService.cs:342-344`; AddIn tests use `TestProtectionReconciler`. |
| D6 — one ordered cycle, claim only after success | **Pass with note** | `WorksheetProtectionReconciler.cs:73-134`; the cycle is one `Read/Unprotect/Read/Protect`. F2/F3 qualify the "success" proof. |
| D7 — toggles reset before the reconcile | **Pass** | `RibbonStateService.cs:3722-3723`; `:3752-3758`; test `RibbonStatePreferenceTests.cs:428-447`. |
| D8 — `RepairOutlineSymbols` deleted | **Pass** | `git grep RepairOutlineSymbols -- src tests` returns no match (exit 1). Outline repair is covered by `ProtectWorksheet` setting `EnableOutlining` before `Protect` (`ExcelWorksheetProtectionPort.cs:422-488`). |
| D9 — refused close protect invalidates arming | **Partial** | Arming is invalidated (`WorksheetProtectionWindow.cs:171-177`); ownership is not (F4). |
| D10 — Core is the single `ProtectGanttSheet` parser | **Pass** | `GanttProtectionSwitch.cs:27-60`; orchestrator consumes it at `GanttRefreshOrchestrator.cs:370`. |

### Acceptance criteria

| # | Result | Evidence |
|---|---|---|
| 1 — refused release does not arm/own and returns `TargetProtected` | **Pass** | `WorksheetProtectionArmingTests.cs:19-64`; `GanttRefreshOrchestratorTests.cs:2269-2288`. |
| 2 — unreadable sheet does not arm | **Pass** | `WorksheetProtectionArmingTests.cs:69-83`. |
| 3 — refused close protect invalidates arming and records one line | **Pass** | `WorksheetProtectionWindow.cs:164-182`; `WorksheetProtectionWindowTests.cs:263-302`. |
| 4 — toggles reset before any protect | **Pass** | `RibbonStateService.cs:3722-3723,3752-3758`; `RibbonStatePreferenceTests.cs:428-447`. |
| 5 — activation reconciles once; deactivate/new-workbook zero | **Pass (count)** | `RibbonStateActivationTests.cs:212-273`; the shared handler does not reconcile (`RibbonStateService.cs:3734-3767`). |
| 6 — entering a chart reconciles; non-chart does nothing | **Pass** | `RibbonStateService.cs:3666-3675`; `RibbonStatePreferenceTests.cs:585-616`. |
| 7 — second reconcile for an armed chart makes no host call | **Pass** | `WorksheetProtectionReconcilerTests.cs:164-177,212-226`. |
| 8 — marker `FALSE` makes no host call | **Pass** | `WorksheetProtectionReconcilerTests.cs:133-146`; `RibbonStatePreferenceTests.cs:636-650`. |
| 9 — unreadable configuration makes no host call | **Pass** | `RibbonStatePreferenceTests.cs:618-634`. |
| 10 — password sheet not adopted; typed `TargetProtected` after | **Pass (live recorded)** | Live case in the work item (PASS in 4.5 s) and the password probe record; contract refusal path `WorksheetProtectionReconciler.cs:109-117`. |
| 11 — only `Read`/`Unprotect`/`Protect`; never `LockOwnedShapes` | **Pass** | No shape port in `WorksheetProtectionReconciler`; `Adopt_touches_only_the_protection_port` (`WorksheetProtectionReconcilerTests.cs:232-241`). |
| 12 — never schedules a refresh or builds a scene | **Pass** | `RibbonStateService.ReconcileProtection` performs no scheduler call (`:419-444`); `A_reconcile_schedules_no_refresh` (`RibbonStateActivationTests.cs:352-368`). |
| 13 — one workbook-state change performs exactly one configuration read | **Fail** | F1: on `WorkbookActivate` both handlers run and each reads. The test raises only the shared handler (`RibbonStateActivationTests.cs:309-324`). |
| 14 — multi-chart adopts only the entered chart | **Pass** | `WorksheetProtectionReconcilerTests.cs:243-264`; live case PASS. |
| 15 — live save/reopen/add and the opt-out, password and unlocked cases | **Partial** | The four live cases are recorded green. They drive the reconciler/inserter directly, not the `AppEvents`/`RibbonStateService` product wiring (`OpenTimeProtectionReconcileIntegrationTests.cs:160-165`; work item finding 3), so F1 is outside the live proof. |

---

## 4. What is correct (do not regress while fixing)

- **Sentinel single authority.** `WorksheetProtectionReleaseSentinel` is the only literal in `src/` (`IWorksheetProtectionPort.cs:146-159`); the port and `ExcelChartSheetDuplicator` both read `Value`. It is 240 ASCII characters within Excel's 255 limit.
- **No `Type.Missing` release remains.** `ExcelWorksheetProtectionPort.ApplyUnprotect` passes `WorksheetProtectionReleaseSentinel.Value` (`:685`); `Protect` still passes no password, as ADR-0055 requires.
- **Observed release is the only ownership authority.** `Arm` and `TryAdopt` re-read the flags after a release (`WorksheetProtectionArming.cs:153-173`; `WorksheetProtectionReconciler.cs:96-107`); no exception text or HRESULT is inspected (`ExcelWorksheetProtectionPort.cs:108-139`).
- **Arm gating.** An unreadable sheet, a refused release and an unobserved release all invalidate and return; the shape sweep runs only on the success path (`WorksheetProtectionArming.cs:136-190`).
- **Reconciler shape.** Per-chart arming/ownership, no shape port, idempotent already-armed no-op, one ordered cycle, marker-off/unprotected/unreadable no-ops (`WorksheetProtectionReconciler.cs:55-135`).
- **Activation seam.** Exactly `WorkbookActivate` + `WorkbookOpen`; each detach is guarded and attempted once; the handler cannot escape into the host; no `Task.Run` or `Thread.Sleep` (`ExcelApplicationAdapter.cs:223-363`).
- **Materialiser window.** It opens only when the sheet is observably protected, so a structural command that already released the sheet opens no second window and the outer window keeps the re-protect (`ExcelTypeOptionsMaterialiser.cs:200-250`). A mid-write throw disposes the `using` scope and re-protects when armed (`:200-215`).
- **Deletion.** `RepairOutlineSymbols` has no remaining callers; the outline is restored by `Protect` setting `EnableOutlining` before `Protect`.
- **Architecture.** Core has no Office dependency; `WorksheetProtectionReconciler` is added to the declared protection-control exception list (`ProtectionGuardFirstTests.cs:214-220`).
- **Tests.** Every new refusal branch has a positive test; the only deleted test is the documented source pin; the orchestrator refusal assertion was strengthened (`Read, Unprotect, Read`), not weakened; the live suite is gated by the `OfficeIntegration` trait only (`OpenTimeProtectionReconcileIntegrationTests.cs:49,218,282,361`).

---

## 5. Ordered fix list for code mode

Each item is one commit, smallest change, with the test in the same commit.

1. **Remove the duplicate activation delivery (F1, F5).**
   - `ExcelApplicationAdapter.WorkbookStateSubscription.Attach` stops attaching `WorkbookActivate`; keep `WorkbookDeactivate` and `NewWorkbook`.
   - Update the adapter tests that assert three shared handlers (`ExcelApplicationAdapterTests.cs:111-122,124-153,202-229`) and the `IWorkbookStateSubscriptionStatus` consumers.
   - `TestExcelApplicationAdapter.RaiseWorkbookActivated` raises both sinks, modelling one real `WorkbookActivate`.
   - New tests: `A_workbook_activation_reads_the_configuration_once` (reader invocations +1, `ActiveWorkbookReads` +1) and `A_workbook_activation_reconciles_once`.
   - Commit: `fix: subscribe the shared workbook handler to deactivate and new-workbook only`.

2. **Restore protection when the reconcile cannot re-apply it (F2).**
   - After `Unprotect` succeeds, if the re-read is null/not released or `Protect` is refused, attempt a best-effort `Protect` and record the result; do not claim arming/ownership.
   - Add `TryAdopt_reprotects_when_the_release_cannot_be_confirmed` and extend `TryAdopt_does_not_claim_ownership_when_the_protect_is_refused` to assert the sheet ends protected.
   - Label: **Behaviour change** — a failed reconcile now leaves the sheet protected instead of leaving it released. If the owner prefers to keep the sheet released, amend ADR-0055 with that consequence instead (decision, see §6).
   - Commit: `fix: keep the sheet protected when the open-time reconcile cannot re-protect it`.

3. **Observe protect success (F3).**
   - Re-read `ProtectContents`/`ProtectDrawingObjects` after `Protect` in `TryAdopt`; refuse and record when the expected flags are not set.
   - In `ProtectWorksheet`, set `cycled` only when the flags are observed clear, so the `cycled=ok` trace cannot lie.
   - Add a `ProtectLeavesUnprotected` switch to `FakeWorksheetProtectionPort` and one positive test.
   - Note: no live measurement yet shows `Protect` returning without raising while the sheet stays unprotected; this is the same class of host behaviour the release side already handles.
   - Commit: `fix: prove the protect from the observed sheet state`.

4. **Clear ownership when the window invalidates arming (F4).**
   - Pass `ProtectionOwnershipSource` into `WorksheetProtectionWindow` (or route both invalidation and ownership clearing through one helper).
   - Add `A_refused_protect_at_close_clears_ownership`.
   - Commit: `fix: clear ownership when the close protect is refused`.

5. **One trace line per arming event (F7).**
   - Remove the duplicate `Record(released, "reprotect")` line for a refused release.
   - Update the arming trace assertions if they counted it.
   - Commit: `chore: fold the arming refusal into one trace line`.

6. **Cover the Duplicate/Repair sentinel change (F8, F9).**
   - Add a duplicator test that asserts `UnprotectCopy` passes the sentinel (subclass seam or a live/manual record).
   - Correct the work-item exclusion text and confirm the ADR-0055 "every release" wording covers the repair path.
   - Commit: `test: cover the duplicate release sentinel` (and a docs commit for the wording).

---

## 6. Unverifiable, or requiring a decision

1. **Host sink order within one `WorkbookActivate`.** The code attaches the shared sink first (`RibbonEventWiring.cs:104-105`), but Excel COM does not promise sink order. If a host delivers the activation sink first, the shared handler's `ResetProtectionArming()` wipes the adoption and the first command refuses `TargetProtected` — the defect this work item fixes. Only a live product-wiring run (or a real open) settles it. Fix 1 removes the dependency, so this is also the reason to do fix 1.
2. **Whether `Protect` can return without raising while the sheet stays unprotected (F3).** The release side has a measured example; the protect side does not. A disposable live probe, mirroring the sentinel probe, would settle it.
3. **True cold start.** `AddInHost` calls `Activate()` before the ribbon `OnLoad` sets the chart locator (`AddInHost.cs:199`; `GanttRibbon.cs:51,58`), so the first `Activate` reconcile is a no-op. `OnLoad` calls `Activate()` again after wiring the locator, which should cover a workbook already open at add-in load. No live record shows the `gantt.protection reconcile adopted` line from a pure cold start; the work item does not record it.
4. **Product event wiring.** The four live cases construct `WorksheetProtectionReconciler` and `ExcelGanttRowInserter` directly (`OpenTimeProtectionReconcileIntegrationTests.cs:160-195`). They do not exercise `RibbonEventWiring`, `RibbonStateService.OnWorkbookActivated`, or `OnSheetActivated`, so F1 and the sink-order risk are outside the live proof.
5. **F2 decision.** Fix 2 changes behaviour (the sheet stays protected on a failed reconcile). If the owner prefers the current "leave it released, next refresh retries" behaviour, ADR-0055 must state that consequence; this is an owner decision, not a code decision.
6. **Gates.** `verify-quick.ps1`, `verify.ps1` and `verify-office.ps1` were **Not run** here. The work item records `verify-office.ps1` PASS 113/113 in 726.3 s and `verify-quick.ps1` PASS; this review did not observe those runs.
