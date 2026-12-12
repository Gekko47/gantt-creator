# GanttCreator — Cross-feature remediation work plan

**Baseline:** `06ed3dc5d7943cc6a9ded61b6e8807e317691e2b`  
**Source archive:** `gantt-creator-main(4).zip`  
**Review date:** 11 December 2026  
**Development position:** Phase 9, with R11.3 multiple-chart functionality already introduced  
**Status:** Proposed remediation work items for owner authorisation; not an amendment to the approved roadmap or ADRs.

## 1. Objective and instructions to the implementing agent

Act as a senior C#/.NET, Excel-DNA and Office COM engineer. Resolve the 15 findings from the forensic review of the baseline above. Establish that each affected feature works correctly both independently and in combination with other features, particularly multiple charts, workbook navigation, refresh, validation, repair and export.

The objective is a reliable implementation of the existing product, not another redesign or an expansion of its feature set. Preserve the host-independent scene model, existing ports/adapters, geometry and styling contracts, visible worksheet data model, native Excel shapes, editable Office exports and PNG output. Do not introduce critical-path scheduling, new entities, new workbook storage, or unrelated UX changes.

**Do not treat this plan as proof that a defect remains in the current branch.** The findings refer to the baseline. Source-level defects must be reconfirmed before editing. Conditional host failures, maintainability concerns and missing verification must remain labelled as such until evidence establishes a defect. If a subsequent commit already fixes a finding, record the evidence and verify the regression test instead of implementing another fix. Do not claim to have reproduced Windows Office behaviour using only mocked tests.

### 1.1 Mandatory repository protocol

1. Read `AGENTS.md` and load `00-ponytail` first, as required by the repository. Read `docs/REPO-MAP.md`, the relevant current work item, `docs/STATUS.md`, applicable ADRs, `docs/02-ARCHITECTURE.md`, `docs/04-TEST-STRATEGY.md`, `docs/06-LLM-PROTOCOL.md` and the relevant portions of `docs/07-GANTT-ENTITY-GUIDE.md` and `docs/08-TEST-CHECKLIST.md`.
2. Follow the source-of-truth order in `AGENTS.md`. These CR identifiers are proposed remediation identifiers, not approved R-series work items. Check `docs/REMEDIATION-PLAN-*.md` and recent commits for overlap; map each CR to an approved work item or obtain the required owner approval. Do not silently override an owner ruling or ADR.
3. Inspect the working tree and baseline. Preserve unrelated changes. Record the current commit, relevant source and applicable tests. Before each item, provide the session opening required by `docs/06-LLM-PROTOCOL.md`: outcome, files/layers, exclusions, acceptance tests, verified facts, unknowns and first safe action.
4. Work on one authorised item at a time. Establish a failing regression test for each confirmed behavioural defect where practical; for a missing guarantee or host-dependent risk, establish the evidence or failing acceptance scenario first. Use realistic stateful fakes where collection mutation or navigation matters. Every new validator must have a test that exercises the refusal path in the same diff.
5. Make the smallest coherent correction. Do not suppress analyzers, weaken gates, remove existing tests, add arbitrary delays, change supported versions or introduce dependencies to make a test pass. Keep COM work on the correct Excel STA; never move host automation into Core or Raster.
6. Run targeted tests, then the prescribed `pwsh ./scripts/verify.ps1` gate; use `verify-quick.ps1` for intermediate feedback only. Run `verify-office.ps1` on an eligible Windows Office host for the applicable live scenarios. Record actual observed output, failures, skips and outstanding human tests. Follow the two-attempt/no-loop rule in the repository protocol.
7. Review the complete diff, `git diff --check` and `git status --short`. Update `docs/STATUS.md`, applicable work-item/evidence documents, and `docs/REPO-MAP.md` if mapped boundaries change. Follow the existing commit and checklist-certification protocol. Do not declare a live gate passed without observed host evidence.

### 1.2 Non-negotiable behavioural constraints

- One or more visible Gantt chart worksheets; exactly one `_GanttCreatorConfig` VeryHidden sheet. No extra helper/staging worksheet and no schedule data moved to the configuration sheet.
- Chart identities must remain stable under rename; duplicated charts may retain row IDs. Do not use display names, primitive IDs or active selection alone as proof of the originating workbook/chart.
- Navigation alone never causes a render. An already accepted pending edit may complete for its original chart; automatic render suspension and the explicit Refresh override remain governed by the approved contract.
- The Ribbon snapshot remains a projection of the table. Preserve success-only accepted render facts on a refused pass, as specified by the 27 November 2026 owner ruling. Do not confuse current validation of table data with an accepted render result.
- Preserve strict ownership proof, existing confirmation, protection and refusal rules. Never delete unowned content or use name-based duplicate deletion; correctly tagged orphan removal remains the refresh reconciler's responsibility.
- Preserve the existing entity catalogue, critical-interval rectangle geometry and top alignment, overlapping planned/actual bars, collapsed hierarchy and label rules. All exporters consume the approved scene/layout authority.
- Preserve editable grouped Office export, `ppPasteShape` verification, chart-sized PNG at 300 DPI, default clipboard target, folder preference semantics and offline operation. No telemetry or hidden network fallback.

## 2. Finding register and execution order

Severity is the reviewer's assessment. P1 items are proposed functional-stability gates; P2 items are required to be resolved, verified or formally dispositioned before release. Source-confirmed means the relevant logic was observed in the baseline, not that the live failure has been reproduced.

| Work item | Findings | Priority | Scope / dependency |
| --- | --- | --- | --- |
| CR01 | F01, F07, F08 | P1 | Chart-scoped accepted render, warnings and validation state; foundational for repair/export |
| CR02 | F02 | P1 | Safe positional duplicate deletion; after CR01 |
| CR03 | F03, F09 | P1 | Deferred and partial repair outcomes; after CR02 |
| CR04 | F04 | P1 | Bind deferred PNG preference writes to origin workbook; use CR01 targeting rules |
| CR05 | F05 | P1 | Retain pending chart work across navigation; use CR01 chart scope |
| CR06 | F06 | P1 | Diagnostic path confidentiality; independent, can be scheduled earlier |
| CR07 | F11, F12 | P2 | PNG lifecycle, post failures, resource ownership and cleanup; after CR04 |
| CR08 | F10 | P2 | Prove or improve live cancellation and responsiveness; after CR07 |
| CR09 | F13 | P2 | Establish approved Fix transaction boundary; coordinate with CR02/CR03 |
| CR10 | F14 | P2 | Targeted responsibility consolidation after behavioural fixes |
| CR11 | F15 | P2 | Cross-renderer acceptance evidence after functional changes |

Suggested order is CR01–CR06, then CR07–CR11. Raise the CR09 contract question during CR03 planning, before changing structural recovery behaviour. CR06 does not depend on the other items. Do not group the entire list into one large change. A release must not be approved solely because the automated gates are green.

**Evidence locator convention:** `AddIn/`, `Core/`, `Office/` and `Raster/` below mean `src/GanttCreator.AddIn/`, `src/GanttCreator.Core/`, `src/GanttCreator.Office/` and `src/GanttCreator.Raster/`. Line ranges refer to the reviewed baseline and are navigation aids, not permanent references. Resolve live symbols and callers on the working branch.

## 3. P1 — Functional correctness

### CR01 — Isolate accepted render, warnings and validation state by chart

**Findings:** F01 (High), F07 (High), F08 (Medium–High). Source-confirmed state-scope mismatch. The specific effects in Excel require live regression verification.

**Evidence and cause**

- `AddIn/RibbonStateService.State.cs:1279–1325`: `MarkChartRenderCurrent`, `SetCurrentScenePrimitiveIds`, `TryGetCurrentScenePrimitiveIds` and `_currentScenePrimitiveIds` are not chart-keyed.
- `AddIn/RibbonStateService.cs:100,127–152,209–223`: single `ChartRenderCurrent`, warning list, validation list and last successful render timestamp.
- `AddIn/RefreshSheetCommand.cs:391–415`: refresh publishes these facts after a pass. Inspect the chart argument and distinguish success-only facts from validation facts.
- `AddIn/RepairConfigCommand.cs:39–77`: the repair writer is chart-aware but its scene-ID callback reads the shared scene set.
- `AddIn/ExportPngCommand.cs:396–406,591–598`: PNG pre-refresh is gated by the shared render-current flag. The export independently builds a fresh scene; the review does not establish that stale activity data is exported.
- `Office/ShapeDeltaCache.cs`: already supplies chart-specific `SnapshotFor` / `CommitFor` and accepted `BackToFront` identifiers. `Core/GanttChartRef.cs` describes chart identity, worksheet name and table name; inspect the workbook scope of those identities.

**Required change**

1. Trace every producer, consumer and reset of accepted scene IDs, render-current, validation results, warnings, timestamps and related AUTO render facts. Classify them by chart, workbook or active UI scope. Verify whether the existing delta cache can supply the accepted-ID authority without duplicating state.
2. Publish accepted render facts against the actual refreshed chart, never the active chart at postlude time. Use an atomic/coherent accepted snapshot, with a separate representation of absence versus a successfully rendered empty scene. Do not publish partial or refused renders as successful.
3. Ensure state lookup has a workbook-session boundary as well as chart identity. A copied workbook can contain persisted IDs also present in another open workbook. Either retain per-workbook entries or invalidate them safely on workbook boundary; never reuse an entry from another workbook. Account for rename, chart duplication, deletion, workbook close and add-in teardown. No additional persisted schema is required by this item.
4. Have Fix request the target chart's own accepted scene; a missing authority defers proof. Have PNG query its originating chart's own pre-refresh prerequisite. Have the warnings UI project the selected chart's facts, with an explicit unvalidated/no accepted render state where appropriate.
5. Keep the approved success-only semantics of `ChartRenderCurrent` and related facts. If stronger data-revision freshness is proposed, document the distinction between never rendered, dirty, last accepted render and failed attempt, and obtain owner approval before changing refresh/export semantics. A dirty state may be separate; do not silently make manual refresh behave like automatic refresh.

**Acceptance / regression tests**

- Render A; switch to an unrendered B. B must not expose A's warning, validation, timestamp, accepted-ID set or successful-render prerequisite. Fix B defers and PNG B takes its own required preflight path.
- Render A and B with deliberately distinct warnings/IDs, including a duplicate retaining row IDs. Switch between them and verify correct chart-specific facts or deliberate safe invalidation, never foreign facts.
- Complete a deferred pass for A while B is active. Only A receives the accepted results; B's displayed state stays B's.
- Refuse a pass on A: do not replace its last accepted scene with partial output or publish false success. Verify the approved distinction between table validation and render warnings.
- Open two workbooks carrying the same chart IDs; verify no cross-workbook lookup. Test rename, removal and teardown; stale entries cannot authorise writes.
- Preserve existing zero-visible-columns, manual refresh, lock and export behaviours.

**Test locations:** `ShapeDeltaCacheChartTests`, existing Ribbon state and refresh tests, `RepairConfigCommandShapeTests`, `ExportPngCommandTests`; add combined AddIn/Office contract cases and live multi-chart cases. CR01 is complete only when all three findings share a coherent ownership model, not three unrelated flags or caches.

### CR02 — Delete proven duplicate shapes without invalidating positional identity

**Finding:** F02 (High). Confirmed algorithmic defect.

**Evidence:** `Core/ConfigIntegrity/ShapeOwnershipRepair.cs:194–213,252–256` records collection positions and returns a deterministic name-based order. `AddIn/RepairConfigCommand.cs:388–416` deletes in that order. `Office/ExcelShapeWriter.Identity.cs:103–133` resolves by live index and validates tags. `tests/GanttCreator.AddIn.Tests/RepairConfigCommandShapeTests.cs:262–294` does not simulate two consecutive successful index-shifting deletes. R9.4 and the 11 December 2026 ADR-0019 amendment establish that Excel can preserve the original name and ownership tag on copy/paste.

**Required change:** Preserve the positional proof. Execute the entire proven deletion set in descending original collection-index order (across groups, not merely within each group), or use an equally safe re-observe/re-prove algorithm. The lower-index survivor must remain valid at each deletion. Retain the live tag checks, refusal gate, confirmation and protection window. Do not use `Shapes.Item(name)` to resolve duplicate copies, broaden ownership eligibility, delete orphans, or assume indices remain valid across a user-visible confirmation without checking the existing protection and validation guarantees. If mutation can invalidate the assessment, revalidate or refuse safely. Inspect whether post-delete proxy/name access can turn a completed delete into a false refusal; change it only if verified as part of this path.

**Acceptance / regression tests**

- Stateful collection fake: original + two identical copies at indices 1, 2, 3. One Fix removes indices 3 then 2, leaving exactly the original.
- Interleaved groups with two or more duplicates, different names, and unrelated sentinels. One Fix removes every proven duplicate, with correct survivors and all unowned items preserved.
- Model an actual index shift on successful deletion. An invocation-count-only mock is insufficient.
- Retag/remove a candidate or survivor before deletion: the affected operation refuses without removing another shape. Existing strict proof and no-mutation refusal tests remain green.
- Live Excel: copy native generated shapes multiple times; verify original geometry/appearance, all remaining collection members and protection state after Fix. Second Fix is idempotent.

**Test locations:** `ShapeOwnershipClassifierTests`, `ShapeOwnershipRepairTests`, `RepairConfigCommandShapeTests`, `ShapeOwnershipRepairIntegrationTests`. Do not close this item until the execution order and index-shifting scenario are verified.

### CR03 — Report deferred duplicate proof and partial repair accurately

**Findings:** F03 (High), F09 (Medium–High). Source-confirmed control-flow/reporting defects.

**Evidence:** `Office/ExcelConfigIntegrityChecker.cs:541–579` detects name/tag mismatch, not necessarily exact name/tag copies. `Core/ConfigIntegrity/ShapeOwnershipRepair.cs:171–191` increments `DeferredDuplicateChecks` when no accepted scene exists. `AddIn/RepairConfigCommand.cs:223–273` takes the no-findings exit before reporting the deferred remedy. Its deletion helper at `388–416` returns only removed count; final summary at `305–332,457–479` cannot represent every failed duplicate deletion.

**Required change:** Evaluate deferred duplicate observations independently of ordinary integrity findings on every applicable terminal path, including an otherwise empty plan. Preserve the existing instruction: “Refresh the chart, then run Fix again to repair a duplicated shape.” A missing accepted scene is not evidence that deletion is safe. Represent duplicate repair as a typed outcome carrying planned/attempted, removed, refused, deferred/skipped and unresolved counts as applicable. Distinguish cancellation, complete success, partial success, refusal and no action needed. If a remaining count is not verified by re-inspection, identify it as unresolved rather than claiming exact live residue. Log typed reasons without confidential shape/user content; preserve the primary failure. Keep the existing confirmation, refusal-before-repair and orphan authority rules. Do not resolve the structural recovery transaction conflict unilaterally; see CR09.

**Acceptance / regression tests**

- Exact same-name and same-tag pair, no accepted scene, empty ordinary findings: zero deletions and explicit refresh/Fix remedy. This is the actual copy behaviour, unlike a differently named synthetic duplicate with an existing mismatch finding.
- Same case with an accepted scene for the target chart: proven copies can be repaired under the approved confirmation rules.
- Mixed ordinary findings and deferred copies: accurate message and no unauthorised shape mutation.
- All deletes refused, one succeeds/one refuses, and all succeed: each final message and diagnostic reflects the outcome. No misleading “needed no repair” summary for unresolved duplicates.
- User declines confirmation, and unrelated Refuse finding is present: preserve the approved mutation restrictions and report the correct outcome.
- Retest idempotence and live exact-name copy case after CR02.

**Test locations:** `RepairConfigCommandShapeTests`, `RepairConfigCommandTests`, `ShapeOwnershipClassifierTests` and live shape-ownership repair suite.

### CR04 — Bind deferred PNG completion to the originating workbook

**Finding:** F04 (High). Targeting defect confirmed in source; ability to switch workbooks during a real export remains to be reproduced.

**Evidence:** `AddIn/ExportPngCommand.cs:388–419,735–785` captures its source then passes `RibbonStateService.Instance.PersistPngExportFolder`. `AddIn/RibbonStateService.State.cs:1360–1371` updates shared preferences and calls the catalogue writer. `Office/ExcelConfigCatalogueWriter.cs:399–420` resolves `application.ActiveWorkbook` when writing. A continuation can therefore write into a newly active workbook and alter its session preference.

**Required change:** Capture the origin workbook/chart before work is deferred; bind terminal persistence to that identity and validate it on Excel's STA at completion. Use existing target-aware adapters where available. If the origin is closed, no longer identifiable or cannot be safely written, skip persistence with an appropriate typed/diagnostic outcome; do not fall back to the active or first workbook and do not activate a workbook merely to write preferences. If an origin-specific writer is not already supported, make the smallest compatible extension or conservatively skip the preference write while the origin is not safely available. Do not retain unsafe COM proxies across threads. Preserve the successful file result when only preference persistence fails; keep B's session preferences unchanged. Do not change the export destination, dimensions, clipboard contract or workbook settings schema.

**Acceptance / regression tests**

- Controlled macro queue: begin a file export from A, activate B before the completion callback; only A receives the preference or the write is explicitly skipped. B's configuration and session preferences remain unchanged.
- Two open copies with overlapping chart IDs; unsaved/renamed workbooks; originating workbook closed before completion. No accidental write to another workbook.
- Normal A-to-A export persists folder as before; failed or cancelled file output does not record success preference. A valid output file remains a success when optional persistence is refused.
- Live Office: attempt the navigation/closure interleaving where the host permits it; otherwise record the host restriction and retain the controlled-queue test.

**Test locations:** `ExportPngCommandTests`, `ExportPngChunkedTests`, `ExportPngWrittenFileTests`, catalogue writer contracts, existing Ribbon preference tests.

### CR05 — Preserve accepted refresh and Type-normalisation work across navigation

**Finding:** F05 (High). Source-confirmed cancellation of pending work and single pending-chart slot.

**Evidence:** `AddIn/RibbonStateService.State.cs:2314–2323` calls `CancelPendingRefresh` on sheet activation. `AddIn/GanttRefreshScheduler.cs:320–413` clears pending chart, timer and Type flag; `566–620` invokes Type healing without passing the captured chart, then dispatches the captured chart refresh. `_pendingChart` and the pending command flag cover only one burst. `AddIn/RefreshSheetCommand.cs:281–284` states that the edited chart should render even after switching sheets.

**Required change:** Stop treating ordinary sheet navigation as cancellation of accepted work. Associate each pending burst with its originating chart and workbook session, including Type healing, source and generation, and command-write suppression. Coalesce only events for the same target. Use a minimal per-target pending/dirty mechanism if a single slot cannot preserve independent bursts. Ensure the chart still exists and the correct suspension policy applies when executing on Excel's STA. A suspended render still owes the approved table snapshot and Type handling, without updating accepted render facts. Preserve the no-render-on-navigation contract, timer generation safety and debounce policies. A workbook close/teardown must invalidate work; for a workbook switch, retain work only where safe target resolution exists, otherwise explicitly disposition it without retargeting. If completing inactive-workbook work would change the approved contract, obtain owner direction rather than silently rendering another workbook.

**Acceptance / regression tests**

- Edit A; activate B before debounce and separately after enqueue but before macro execution. Accepted A work executes once for A; navigation alone renders nothing; B is untouched.
- Edit A then B inside one debounce window. Both targets receive their own work exactly once; bursts within A still coalesce.
- Type edit A then navigate B. Only A is normalised. A command-generated pending burst must not suppress a genuine change to B.
- Switch Auto Refresh off or change lock while work is pending: honour approved suspension and table-state publication; manual Refresh still performs its approved pass. Do not replay a suspended render just because the user navigates.
- Delete a chart, close the workbook or dispose the add-in before callback execution: no stale COM call or fallback to a different chart. A stale timer or macro generation cannot consume newer work.
- Live multi-chart workflow includes paste/fill, navigation and ordinary command refresh; verify no unintended mutations, redundant passes or focus change.

**Test locations:** `GanttRefreshSchedulerTests`, event-wiring/refresh-policy tests, chart locator and Type-normalisation contracts, Office integration tests. Use injected timers/queues where available; do not rely on arbitrary sleeps to make races disappear.

### CR06 — Prevent disclosure of confidential paths in diagnostics

**Finding:** F06 (High). Confirmed regex defect; no evidence of external log transmission.

**Evidence:** `Core/Logging/Redactor.cs:14–19` uses `[^\s]+` in a Windows/UNC path expression. It stops at whitespace. `AddIn/ExportPngCommand.cs:783` constructs a technical record with `path={path}`. Example: `C:\Projects\Confidential Arbitration\Claimant Delay Report.png` becomes `[path] Arbitration\Claimant Delay Report.png` after partial replacement. These fragments can expose project/client/dispute details in a shared local log.

**Required change:** Remove unnecessary sensitive fields at log construction, starting with the confirmed full-path caller. Use allowlisted non-sensitive diagnostics (target, dimensions, timing, outcome, typed reason, operation context), or explicit sensitivity-aware redaction at the structured-field boundary before interpolation. Inspect other relevant path-bearing export, cleanup and exception records for the same failure mode; constrain the work to verified confidentiality issues. Retain the regex redactor as defence in depth, including realistic quoted/unquoted Windows and UNC formats. Do not claim arbitrary free text can be perfectly redacted. Keep useful fault diagnostics and offline operation; never log raw file paths while reporting cleanup failures in CR07.

**Acceptance / regression tests**

- Capture the real emitted export technical record through the normal logging/redaction sink; no confidential path, basename or intermediate segment survives. Use synthetic paths only.
- Cover paths with spaces, UNC shares, quotes, multiple fields/paths and exception messages containing paths. Include safe non-path records to guard against indiscriminate removal.
- Check the persisted rolling log, not just the input to the redactor. Required outcome/HRESULT/stage diagnostics remain useful.
- No new network calls or logging of schedule descriptions, user-entered activity data or export contents.

**Test locations:** `RedactorTests`, existing logging sink tests and PNG command diagnostics tests. Preserve the distinction between the local confidentiality defect and unverified claims about external disclosure.

## 4. P2 — Reliability, structure and verification

### CR07 — Establish a deterministic PNG operation lifecycle and cleanup outcome

**Findings:** F11 (Medium), F12 (Medium–High). Cleanup suppression and initial-post gap confirmed in source; overlapping-export impact is a conditional risk, not a reproduced production failure.

**Evidence:** `Raster/AtomicPngFileWriter.cs:184–223` suppresses expected temporary-file deletion exceptions without surfacing the cleanup outcome. `AddIn/ExportPngCommand.cs:888–975` creates a raster session before posting the first continuation; the initial post is outside the inner continuation's disposal protection. No explicit single-active-export guard was identified in the reviewed command/Ribbon paths. `Raster/ExportSize.cs` allows up to 100 million pixels; a single 32-bit pixel buffer at that limit is approximately 400 MB before encoder/clipboard overhead, not a measured total memory figure.

**Required change:**

- Trace resource ownership from preflight through raster session, progress form, encoding, delivery, preference persistence and terminal presentation. Reconfirm whether the real host already prevents re-entry; do not add redundant guards. If necessary, implement a minimal single-active-PNG-operation policy (or obtain approval for a different concurrency policy).
- Define exactly one terminal outcome and deterministic, idempotent disposal for success, cancellation, deadline, render/encode/delivery failure, initial and subsequent enqueue failure, and add-in shutdown. Stale callbacks must not restart completed operations. Handle originating workbook closure under CR04's targeting policy. Release the operation guard on every terminal path, including partial initialisation.
- Keep the atomic output writer's existing validation-before-replacement guarantee. Preserve an existing destination when a pre-commit operation fails or is cancelled. Define the irreversible delivery/commit boundary so that cancellation after a successful commit is not falsely reported as a cancelled write.
- Capture temporary-file cleanup failures separately from the primary outcome, with a typed result or safe diagnostic; never replace the primary failure with a secondary cleanup exception. Report known or possible residue accurately and apply CR06 confidentiality rules. Do not promise universal deletion of files that the operating system refuses to remove.
- Keep memory/pixel-size limits and Office/clipboard STA rules unchanged unless a supported change is approved. Do not introduce retries that can repeat an already committed file/clipboard delivery.

**Acceptance / regression tests**

- Reject or explicitly serialize a second invocation while the first is running; prove deterministic clipboard ownership and bounded simultaneous sessions. A new invocation is possible after completion or refusal.
- Inject failures in progress-form/session creation, first macro post, later macro post, render, encode, file/clipboard delivery and terminal callback. Verify disposal exactly once, guard released and no false success.
- Cancel or dispose before queued work executes and during a render session; stale callbacks do not deliver output or modify a closed/unrelated workbook.
- Inject temporary-file deletion refusal and verify primary outcome preserved, secondary cleanup reported, no raw path disclosure. A successful atomic replacement still produces a valid image; a failed replacement preserves existing output.
- Exercise largest supported representative chart within resource limits; record measured memory/latency where possible, not a theoretical buffer size as a measured result.

**Test locations:** `ExportPngChunkedTests`, `ExportPngCommandTests`, `ExportPngWrittenFileTests`, `AtomicPngFileWriterTests`, existing Raster session/budget tests. Live host test must cover repeated invocation, cancellation or safe refusal, and teardown as applicable.

### CR08 — Prove live responsiveness and cancellation

**Finding:** F10 (Medium–High). Verification gap and cooperative-cancellation limitation; the production Cancel button has not been demonstrated to work during the recorded export.

**Evidence:** `AddIn/ExportPngCommand.cs:354–358,888–975`, `Raster/RasterRenderSession.cs:172–220`, `Raster/PngExportEncoder.cs:49–63`, `AddIn/ExportProgressForm.cs:23–65`. The current main-STA continuation processes up to 64 primitives, then encoding/delivery can occupy the same thread. A count of primitives is not a time bound. `docs/evidence/R9.1-cancellation-live.md` records a 2,077 × 45,027 pixel export taking about 6.6 seconds; the operator saw the progress form but could not exercise Cancel. The deadline is cooperative and cannot interrupt a blocking call by itself.

**Required investigation and conditional change:** Start with live measurements after CR07. Measure render chunk duration, time until input can be processed, encoder duration, cancellation latency and time to terminal cleanup. Obtain an owner-approved practical responsiveness criterion if the existing R9.1 contract lacks one. If the present execution meets it, record evidence and retain the implementation. Otherwise, make the smallest verified improvement: time-bounded chunks where useful; separate long non-COM raster/encoding work from the Excel UI thread only if supported by the installed libraries and measured need. Pass immutable scene/configuration inputs and isolate resource ownership. No Excel/PowerPoint COM proxy or host UI access from a background worker; clipboard delivery and final host updates remain on the appropriate STA. Avoid `DoEvents` or arbitrary sleep-based re-entry fixes. Do not describe a cooperative timeout as hard interruption of native code.

**Acceptance / regression tests**

- Host-free tests for cancellation and deadline at every meaningful checkpoint, including just before delivery, and for cancellation precedence under the existing budget contract.
- Live Excel: use a representative sufficiently long export. The progress UI paints, Cancel is actually clicked and processed, and the operation stops at the documented safe checkpoint without delivering a new output when cancelled before commit. Capture timings and terminal outcome. If an operation commits first, report success rather than inventing a cancellation.
- Test clipboard and file targets, preservation of a pre-existing destination on cancellation, progress-form closure, operation guard release and subsequent successful export. Check no known temporary residue, or record CR07 cleanup refusal.
- Repeat on the reference host and required Office configurations under the supported matrix; record versions, chart dimensions/primitive counts and measured responsiveness. A quick export that completes before the operator can cancel is not cancellation evidence.

**Test locations:** R9.1 work item and live evidence, `ExportPngChunkedTests`, budget/session/encoder tests, live human Office workflow. Mark the live gate outstanding if Office is unavailable; automated tests alone cannot close F10.

### CR09 — Resolve the Fix transaction boundary before changing recovery ordering

**Finding:** F13 (Medium–High). Confirmed code/contract inconsistency; harmful combined corruption scenario not yet reproduced.

**Evidence:** `AddIn/RepairConfigCommand.cs:157–273` executes structural `Recover` at line 192 before `checker.Check`, full plan construction and refusal evaluation. `docs/work-items/R9.4-shape-ownership-repair.md` promises the full integrity outcome before mutation and zero mutations for unproved ownership damage. Structural recovery may be necessary before some integrity inspections can run. The existing execution order cannot establish a universal all-or-nothing guarantee.

**Required investigation:** Read R9.3/R9.4, R9.7, the approved recovery and ownership ADRs, and the existing protection scope, workbook recovery and integrity contracts. Construct a combined case that needs structural recovery and subsequently yields a configuration or shape refusal. Determine which operations actually mutate data/configuration/shapes, which checks can run before recovery, and whether the protection window temporarily mutates state separately from persistent repair.

**Decision required from owner:**

- Option A — separate authorised transactions: structural recovery has its own inspect/confirm/refuse/commit boundary; subsequent configuration and shape integrity repair has its own no-mutation refusal guarantee. This must be reflected explicitly in documentation and terminal summaries.
- Option B — a single pre-mutation refusal boundary for the whole Fix operation: plan all required inspections before persistent mutation or implement an approved transactional mechanism that truly satisfies the stated guarantee. If inspection depends on a restored structure, identify the blocker and design alternatives; do not promise rollback that the host cannot provide.

Neither option is approved by this plan. Do not reorder recovery or weaken the zero-mutation wording without the decision. Follow the repository's stop condition on conflicting sources. Preserve all existing confirmation and protection invariants.

**Acceptance / regression tests**

- Combined structural recovery plus later Refuse finding: prove the selected boundary and exact before/after state (visible rows, table, config, shapes, protection).
- Cancel structural recovery, refuse inspection, fail recovery, refuse later integrity repair, partial shape repair and clean success. Terminal messages must distinguish which stage did or did not mutate the workbook.
- Keep recovery idempotent and preserve unowned sentinel shapes/user data. Test that protection is restored on every exit. Do not report the whole operation as unchanged when a prior approved stage committed.

**Test locations:** `RepairConfigCommandTests`, `RepairConfigCommandShapeTests`, `WorkbookRecoveryTests`, `ExcelWorkbookRecoveryColumnVisibilityTests`, R9.3/R9.4/R9.7 live evidence. Closure requires the recorded owner decision and matching tests/specification, or an explicit unresolved release disposition.

### CR10 — Consolidate responsibility boundaries only where justified

**Finding:** F14 (Medium). Structural maintainability concern, not a standalone behavioural failure.

**Evidence:** Large production units include `AddIn/RibbonStateService.State.cs` (2,485 lines), `AddIn/RibbonStateService.cs` (1,630), `AddIn/GanttRibbon.Callbacks.cs` (2,236), `Office/GanttRefreshOrchestrator.cs` (1,950), the `SceneBuilder.cs` unit (1,963) and `AddIn/ExportPngCommand.cs` (1,164), including comments and whitespace. The concrete concern is mixed state lifetimes evidenced by CR01, CR04 and CR05, not file length.

**Required change:** After behavioural remediation, review remaining ownership ambiguity. Keep the existing project architecture. Separate or consolidate state only where this prevents a demonstrated problem, eliminates competing authorities or makes a required invariant testable. Prefer existing `ChartContext`, `GanttChartRef`, `ShapeDeltaCache` and ports over new frameworks. The following is a responsibility map, not a required class diagram:

| Responsibility | Scope |
| --- | --- |
| Ribbon projection and selection | Active UI |
| Configuration and preferences | Workbook |
| Accepted scene and validation/render facts | Chart within workbook session |
| Pending refresh and Type normalisation | Origin workbook/chart/burst |
| Protection authority | Approved chart and workbook scope |
| Export resources, budget and completion | Operation |
| Diagnostic sink and operation context | Application session |

Do not duplicate a cache, invent services solely to reduce line count, move COM into Core or reopen scene geometry. If CR01–CR07 already establish the required separation, close CR10 with evidence rather than forcing a refactor. If further change is justified, use small behaviour-preserving extractions protected by existing and new regression tests. Obtain approval for any dependency or contract change.

**Acceptance:** Each retained state has an explicit owner/lifetime, reset policy and target-aware consumers; no foreign state can authorise a mutation. Existing architecture dependency gates, entity/render contracts, manual and automatic refresh and export tests pass. Document any remaining concrete risk and rationale for retaining the structure. No performance regression may be claimed absent measurement; compare representative before/after workloads where the change affects a hot path.

### CR11 — Establish cross-renderer fidelity acceptance evidence

**Finding:** F15 (Medium). Verification limitation, not a demonstrated transfer-fidelity defect.

**Evidence:** `Core/Export/PowerPointPasteValidator.cs:122–200` and `AddIn/SendToPowerPointCommand.cs:442–495` verify returned shape range, group structure, expected child count and geometric bounds. Those checks do not prove every individual position, label, fill, stroke or z-order survived transfer. R7.3's existing validator contract may already be satisfied; do not broaden production checks without evidence.

**Required change:** Add representative end-to-end equivalence acceptance coverage, reusing existing R8.4 fixtures and golden tests where suitable. Establish the expected approved scene and compare four outputs: live Excel, copied editable Office group, direct PowerPoint transfer and decoded PNG. Account for intentional export table/lane projection and host rasterisation/font differences defined by the entity guide and approved export contracts. Use explicit tolerances from existing contracts or obtain approval for new ones; exact screen-pixel equality across Office hosts is not an appropriate default. Do not create a second geometry engine.

**Reference fixture must exercise:** expanded and collapsed hierarchy; overlapping planned/actual bars; independently dated critical rectangles aligned to their parent; milestone geometry and label options; labelled full-height delineators; fills, strokes and layer order; visible/hidden data columns, including zero visible columns; representative text and the approved font-fallback case. Use only supported entities and style tokens.

**Acceptance / regression tests**

- Excel shape geometry and appearance match the expected scene, including independent critical spans, alignment, label placement and layering.
- Copy Editable produces a grouped, editable composition in the destination; chart/table projection and geometry follow the approved contract. Direct PowerPoint transfer requests `ppPasteShape`, validates the resulting group and retains representative editable properties and text.
- PNG file dimensions and 300-DPI metadata verify; appearance is consistent with the approved composition and documented font substitution. Clipboard bitmap acceptance follows R8.8 rather than assuming byte-identical PNG metadata.
- Run a fidelity comparison against the same source fixture from a second chart. Verify no staging residue, no extra worksheet, no unintended changes to the source chart or other charts, and protection restoration after success and failure.
- Capture reference scene/fixture identifier, target host/build, comparison results, visual evidence and explicitly accepted differences. Investigate any actual mismatch separately and apply a minimal fix only after identifying the cause.

**Test locations:** `PowerPointPasteValidatorTests`, `PowerPointPasteSpecialIntegrationTests`, existing Copy Editable and raster golden tests, R8.4 evidence. Retain the production paste validator's structural checks; representative fidelity evidence is additional, not a substitute for them.

## 5. Cross-feature verification matrix

The identified defects occur at feature boundaries. Supplement the per-item tests with the following scenario coverage, using the existing test projects rather than a new framework unless justified. Record the state of each workbook/chart before and after each scenario. Confirm absence of unintended mutation as well as the intended result.

| Scenario | Required outcome | CR |
| --- | --- | --- |
| Two charts, different accepted scenes; navigate and run Warnings/Fix/PNG | All state belongs to the target, or safely defers when absent | 01, 03 |
| Duplicate chart retaining row IDs; two open workbooks with identical persisted IDs | No cross-target authority or preference leak | 01, 04, 05 |
| Multi-copy same-tag shapes in interleaved groups plus unowned sentinel | All proven copies removed in one confirmed Fix; original and sentinels survive | 02, 03 |
| Reopen workbook with copies; Fix before first render, then refresh/Fix | Deferred proof reported; later approved repair succeeds | 01–03 |
| Edit A, edit B, navigate before queued work; Type edit and command burst | Correct coalescing, origin-specific normalisation and no lost accepted work | 05 |
| Suspended auto refresh, refused refresh, explicit refresh | Approved table snapshot and success-only render facts preserved | 01, 05 |
| PNG from A while switching to or closing B/A; repeat export | No preference write to another workbook; deterministic lifecycle | 04, 07 |
| Cancel before commit, enqueue/encoder failure, cleanup refusal | No false success or cancellation; resources released; residue reported | 06–08 |
| Structural recovery plus later integrity refusal | Approved transaction boundary observed and accurately reported | 09 |
| Representative scene exported through all supported paths | Required visual fidelity, editable shape structure and clean staging | 11 |
| Delete/rename target; close workbook or unload while work is pending | Safe invalidation, no stale writes, no arbitrary fallback target | 01, 04, 05, 07 |

For live Office tests, use disposable copies of synthetic workbooks, record Office/Windows builds, preserve the user's live data, and verify both normal and failure paths. If the available host does not permit a particular interleaving, retain the deterministic host-free regression and record the precise live limitation rather than labelling it reproduced.

## 6. Release gates and scope control

The review recorded existing release obligations separate from F01–F15. Reconcile their current status against `docs/STATUS.md`, `docs/SUPPORTED-OFFICE-MATRIX.md` and the approved Phase 9/10/11 work items. Do not report them as newly discovered defects or assume they are still open if later evidence closes them.

- R10.2: packed-release native SkiaSharp dependency (recorded missing loose `libSkiaSharp.dll` and `TypeInitializationException` in R9.1 live evidence). Verify the distributed artifact, not merely the development build.
- R10.1/R10.3/R10.4: supported Office matrix, signing and clean-machine installation evidence. Public signing certificate and clean Windows 11 host were outstanding in the review.
- R9.1/R9.5/R9.8: live cancellation, keyboard/high-contrast/screen-reader evidence, disconnected-machine operation. Do not infer accessibility or offline acceptance solely from static checks.
- R10.5–R10.8 and R11.4: full-suite, exploratory, packaging/SBOM/freeze and final release gates as defined by the approved roadmap.

Phase 10 packaging work can proceed when authorised, but the release candidate is not ready merely because the package builds. Complete P1 remediation before declaring functional stability. For P2, provide verified resolution or an explicit, owner-accepted disposition with limitations, risk and outstanding tests. No waiver is implied by this plan. Do not change product features, signing, supported-host policy or verification thresholds to remove a blocker.

## 7. Definition of done and agent handoff

For every CR item, maintain the following record in the approved work-item/evidence documents. Update it incrementally and preserve the distinction between fact, inference, proposal and unknown required by the repository protocol.

| Field | Required content |
| --- | --- |
| Work item / findings | Approved item ID and mapped CR/F identifiers |
| Baseline / scope | Starting commit, affected symbols, explicit exclusions |
| Verification | Source evidence, reproduction and whether host behaviour was observed |
| Root cause | Actual causal mechanism, not restatement of symptom |
| Change | Minimal implementation, target ownership and preserved invariants |
| Regression | Test names, failing-before/passing-after evidence or justified alternative |
| Gates | Exact commands, actual results, skipped/not-run tests, mutation gate and checklist sections |
| Live evidence | Host/build, scenario, observed outcome, artifacts and outstanding owner steps |
| Decisions | ADR/owner approval where a product contract changes |
| Handoff | Commit/branch, clean-tree status, remaining risks, next authorised item |

Allowed item dispositions: **verified fixed**, **already fixed and regression verified**, **not reproduced / investigation outstanding**, **blocked pending owner decision or host**, or **owner-accepted verification limitation**. A mocked pass, a source change alone, or a previous recorded gate cannot establish completion of a new live acceptance criterion.

### Initial agent assignment

Start with **CR01 only**, subject to repository authorisation. Read the required instructions, reconcile the proposal with existing remediation plans, and inventory the chart-state producers/consumers. Present the required session opening and a concrete regression scenario involving two charts and two workbooks. Use the existing chart-specific identity and cache where they can satisfy the approved contract. Do not proceed to CR02 until CR01 is verified or its dependency is explicitly resolved by the owner.
