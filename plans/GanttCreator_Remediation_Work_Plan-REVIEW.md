# Review of [`GanttCreator_Remediation_Work_Plan.md`](GanttCreator_Remediation_Work_Plan.md)

- Date: 2026-12-12
- Method: read the plan in full, then checked every cited location against the current tree at HEAD `06c73b2fde86f56ce3668cfedc2fe6d14849abff`. The plan baseline `06ed3dc5d7943cc6a9ded61b6e8807e317691e2b` is an ancestor of HEAD (observed with `git merge-base --is-ancestor`). Eleven commits sit between the baseline and HEAD.
- Skills loaded: [`gantt-creator-contract`](../.roo/skills/gantt-creator-contract/SKILL.md), [`00-ponytail`](../docs/00-PONYTAIL.md) (canonical doc, read directly), [`02-architecture`](../.roo/skills/02-architecture/SKILL.md), [`04-test-strategy`](../.roo/skills/04-test-strategy/SKILL.md), [`06-llm-protocol`](../.roo/skills/06-llm-protocol/SKILL.md). [`07-entity-guide`](../.roo/skills/07-entity-guide/SKILL.md) was not loaded as a skill; no CR item changes entity geometry.
- Navigation read: [`docs/REPO-MAP.md`](../docs/REPO-MAP.md). Contract: [`AGENTS.md`](../AGENTS.md).
- Gates: `Not run` — `verify-quick.ps1`, `verify.ps1`, and `verify-office.ps1` were not run. This review changes no code, so a gate result would prove nothing about the plan.

VERDICT: Ship with fixes — the plan is sound, but only three items are ready to implement as written. One item is already fixed. Five items need an architect or owner decision first.

SCOPE: [`plans/GanttCreator_Remediation_Work_Plan.md`](GanttCreator_Remediation_Work_Plan.md) items CR01–CR11 (findings F01–F15), checked against current source, tests, and docs. Section 5 (cross-feature matrix) and Section 6 (release gates) are covered as context, not as separate CR items. Excluded: live Excel and PowerPoint behaviour, which this review cannot observe.

COUNTS: 5 CONFIRMED, 5 PARTIALLY-TRUE, 1 STALE/ALREADY-FIXED, 0 FALSE/UNSUPPORTED, 0 UNVERIFIABLE-OFFICE-ONLY as a primary classification (live sub-parts of CR02, CR08, and CR11 are unverifiable here).

TOP RISK: CR01, CR04, and CR05 all turn on one missing piece — a workbook-session identity that survives a workbook switch. [`GanttChartRef`](../src/GanttCreator.Core/GanttChartRef.cs:20) carries no workbook member, and the persisted [`WorkbookId`](../src/GanttCreator.Core/GanttCatalogues.cs:117) key collides in a copied workbook. Decide that identity once, in architect mode, before any of the three is coded.

## Evidence ledger

| # | Kind | Claim |
|---|---|---|
| 1 | fact | The plan file exists at [`plans/GanttCreator_Remediation_Work_Plan.md`](GanttCreator_Remediation_Work_Plan.md) and was read in full (343 lines). |
| 2 | fact | HEAD is `06c73b2f`; the plan baseline is its ancestor; 11 commits intervene (observed `git log` output). |
| 3 | fact | Commit `4393ab46` ("fix(repair): exclude proven duplicates by collection index and delete descending") landed after the baseline and touches [`RepairConfigCommand.cs`](../src/GanttCreator.AddIn/RepairConfigCommand.cs) plus its shape tests (observed `git show --stat`). |
| 4 | fact | Commit `8d1a00e0` ("fix: paint the PNG progress dialog, report its stage, and honour a late cancel") landed after the baseline and touches [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs) and [`ExportProgressForm.cs`](../src/GanttCreator.AddIn/ExportProgressForm.cs) (observed `git show --stat` and commit message). |
| 5 | fact | No test or gate was run for this review. Every runtime claim below rests on source lines read in this session. |
| 6 | inference | The mock in [`Two_proven_duplicates_of_one_survivor_are_deleted_in_descending_index_order`](../tests/GanttCreator.AddIn.Tests/RepairConfigCommandShapeTests.cs:408) records call order through a callback. It does not model a collection that shifts on delete. Inference from the commit diff snippet, not from a full read of the test. |
| 7 | inference | No four-output live fidelity comparison (Excel, Copy Editable, PowerPoint, PNG) exists today. Inference from the searches run; a test outside the searched names could exist. |
| 8 | unknown | Whether the live ribbon already prevents a second PNG export while one runs. No guard was found in [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs), but ribbon enablement during a modeless export was not traced. CR07 step one settles it. |
| 9 | unknown | Whether switching workbooks during a real chunked PNG export is reachable in Excel. CR04's controlled-queue test settles the code path; the live interleaving needs a host. |

## Per-item table

| Item | Plan heading (verbatim) | Classification | Disposition |
|---|---|---|---|
| CR01 | Isolate accepted render, warnings and validation state by chart | CONFIRMED | NEEDS-ARCHITECT |
| CR02 | Delete proven duplicate shapes without invalidating positional identity | STALE/ALREADY-FIXED | REJECT (new code change) |
| CR03 | Report deferred duplicate proof and partial repair accurately | PARTIALLY-TRUE | CODE-READY |
| CR04 | Bind deferred PNG completion to the originating workbook | CONFIRMED | NEEDS-ARCHITECT |
| CR05 | Preserve accepted refresh and Type-normalisation work across navigation | CONFIRMED | NEEDS-ARCHITECT |
| CR06 | Prevent disclosure of confidential paths in diagnostics | CONFIRMED | CODE-READY |
| CR07 | Establish a deterministic PNG operation lifecycle and cleanup outcome | CONFIRMED | CODE-READY |
| CR08 | Prove live responsiveness and cancellation | PARTIALLY-TRUE | NEEDS-ARCHITECT |
| CR09 | Resolve the Fix transaction boundary before changing recovery ordering | PARTIALLY-TRUE | NEEDS-ARCHITECT |
| CR10 | Consolidate responsibility boundaries only where justified | PARTIALLY-TRUE | REJECT (standalone refactor) |
| CR11 | Establish cross-renderer fidelity acceptance evidence | PARTIALLY-TRUE | NEEDS-ARCHITECT |

## Detail

### CR01 — Isolate accepted render, warnings and validation state by chart (CONFIRMED, NEEDS-ARCHITECT)

Where: [`RibbonStateService.cs`](../src/GanttCreator.AddIn/RibbonStateService.cs:100), [`RibbonStateService.State.cs`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:1279).

What happens: one [`ChartRenderCurrent`](../src/GanttCreator.AddIn/RibbonStateService.cs:100) flag serves every chart. One warning list, one validation list, and one timestamp serve every chart ([`_lastSuccessfulSceneWarnings`](../src/GanttCreator.AddIn/RibbonStateService.cs:127), [`_currentValidationIssues`](../src/GanttCreator.AddIn/RibbonStateService.cs:128), [`_lastSuccessfulRenderAtUtc`](../src/GanttCreator.AddIn/RibbonStateService.cs:129)). [`MarkChartRenderCurrent()`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:1279) takes no chart argument. [`_currentScenePrimitiveIds`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:1325) is a single set. The refresh postlude publishes through [`MarkChartRenderCurrent()`](../src/GanttCreator.AddIn/RefreshSheetCommand.cs:410) with no chart key. PNG export reads the shared flag at [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:417). Fix reads the shared set through the callback at [`RepairConfigCommand.cs`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:232).

Why it matters: render chart A, switch to unrendered chart B, and B inherits A's accepted facts. Fix on B can then treat A's scene as B's proof. That is the plan's F01/F07/F08, and the code still matches it.

What already helps: [`ShapeDeltaCache.SnapshotFor()`](../src/GanttCreator.Office/ShapeDeltaCache.cs:51) and [`CommitFor()`](../src/GanttCreator.Office/ShapeDeltaCache.cs:66) are already chart-keyed. The plan is right that CR01 should reuse that authority, not duplicate it.

Why NEEDS-ARCHITECT: [`GanttChartRef`](../src/GanttCreator.Core/GanttChartRef.cs:32) holds only chart id, sheet name, and table name. It has no workbook-session member. The persisted [`WorkbookId`](../src/GanttCreator.Core/GanttCatalogues.cs:117) key is copied with the workbook, so it cannot separate two open copies. The session key source is a design decision. It also gates CR04 and CR05.

Overlap: [`R11.3-multi-chart-sheets.md`](../docs/work-items/R11.3-multi-chart-sheets.md) and ADR-0078 own multi-chart identity. Map CR01 onto that work item family; do not create a parallel authority.

### CR02 — Delete proven duplicate shapes without invalidating positional identity (STALE/ALREADY-FIXED, REJECT)

Where: [`DeleteProvenDuplicates()`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:392).

What happens now: duplicates are deleted in descending collection-index order at [`RepairConfigCommand.cs`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:398). Each delete resolves by index through [`DeleteDuplicateOwnedShape()`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:403). Commit `4393ab46` made exactly this change after the plan baseline, and added [`Two_proven_duplicates_of_one_survivor_are_deleted_in_descending_index_order`](../tests/GanttCreator.AddIn.Tests/RepairConfigCommandShapeTests.cs:408).

Why it matters: the plan's F02 mechanism — an ascending delete shifts the next target's index — no longer exists in the code. Implementing CR02 again would duplicate a landed fix.

Residual gap (verification only, no code change): the new test records call order with a mock callback (ledger item 6). It does not prove survival under a real index shift. A stateful fake whose collection removes the item on delete would close that gap. The live copy/paste case is UNVERIFIABLE-OFFICE-ONLY in this review.

Overlap: [`R9.4-shape-ownership-repair.md`](../docs/work-items/R9.4-shape-ownership-repair.md:6) was amended 2026-12-11 to positional identity under ADR-0019. CR02 is that work item's territory.

### CR03 — Report deferred duplicate proof and partial repair accurately (PARTIALLY-TRUE, CODE-READY)

Where: [`RepairConfigCommand.cs`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:239).

What matches: the empty-plan exit at [`RepairConfigCommand.cs`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:239) returns before any deferred remedy is considered. [`DeleteProvenDuplicates()`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:392) returns only a removed count. The summary at [`BuildSummaryWithRecovery()`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:462) appends only that count. A refused duplicate delete is traced at [`RepairConfigCommand.cs`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:408) but never reaches the summary or [`TraceOutcome()`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:313). An exact copy carries a tag that matches its own name, so the checker at [`ExcelConfigIntegrityChecker.cs`](../src/GanttCreator.Office/ExcelConfigIntegrityChecker.cs:198) raises no finding for it, and the classifier excludes it from unexplained damage at [`ShapeOwnershipRepair.cs`](../src/GanttCreator.Core/ConfigIntegrity/ShapeOwnershipRepair.cs:239). So the plan's empty-plan scenario is reachable: exact copy, no accepted scene, no findings, no remedy shown.

What does not match: the refused-findings path already carries the remedy. [`DeferredDuplicateRemedy`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:337) is appended at [`RepairConfigCommand.cs`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:260), and a test pins it at [`RepairConfigCommandShapeTests.cs`](../tests/GanttCreator.AddIn.Tests/RepairConfigCommandShapeTests.cs:332). The plan understates this path.

Fix (smallest scope, AddIn layer only): append the remedy on the empty-plan path when [`DeferredDuplicateChecks`](../src/GanttCreator.Core/ConfigIntegrity/ShapeOwnershipRepair.cs:50) is greater than zero. Return removed and refused counts from [`DeleteProvenDuplicates()`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:392) and put both in the summary and the trace. Behaviour change: message text only. No mutation rule changes.

Tests: exact-copy pair with no accepted scene and empty findings; mixed findings with deferred copies; all deletes refused; one refused and one removed; all removed. Existing harness: [`RepairConfigCommandShapeTests.cs`](../tests/GanttCreator.AddIn.Tests/RepairConfigCommandShapeTests.cs).

### CR04 — Bind deferred PNG completion to the originating workbook (CONFIRMED, NEEDS-ARCHITECT)

Where: [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:390), [`RibbonStateService.State.cs`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:1360), [`ExcelConfigCatalogueWriter.cs`](../src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:409).

What happens: the command captures the origin chart at [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:390) but passes the shared [`PersistPngExportFolder()`](../src/GanttCreator.AddIn/ExportPngCommand.cs:422) delegate. That delegate writes session preferences and calls the catalogue writer at [`RibbonStateService.State.cs`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:1367). The writer resolves [`application.ActiveWorkbook`](../src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:409) at write time. A workbook switch during the chunked export writes the folder preference into the wrong workbook.

Why NEEDS-ARCHITECT: the fix needs an origin-workbook identity that stays valid across the macro queue and rejects a copied workbook with the same persisted ids. That is the same session-key decision as CR01. The conservative fallback in the plan (skip the preference write when the origin cannot be proved) is safe, but choosing the proof is the architect's call.

Overlap: CR01's session boundary. Decide once, apply to both.

### CR05 — Preserve accepted refresh and Type-normalisation work across navigation (CONFIRMED, NEEDS-ARCHITECT)

Where: [`RibbonStateService.State.cs`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2314), [`GanttRefreshScheduler.cs`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:95).

What happens: [`OnSheetActivated()`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2314) calls [`CancelPendingRefresh()`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2316) on every sheet activation. [`CancelPendingRefresh()`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:356) clears the single [`_pendingChart`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:95) slot. So an accepted edit on chart A is dropped when the user activates chart B before the debounce fires. Separately, Type healing at [`GanttRefreshScheduler.cs`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:586) invokes [`_typeHeal`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:586) with no chart, while the render path passes the captured chart at [`GanttRefreshScheduler.cs`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:623) and checks [`ChartStillExists()`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:615). The plan's F05 matches the code.

Why NEEDS-ARCHITECT: within one workbook, per-chart pending slots are a definable change. Across a workbook switch, completing work for an inactive workbook may change the approved contract. The plan itself says to obtain owner direction for that case. The workbook-session key from CR01 is also needed here.

Overlap: [`R11.3-multi-chart-sheets.md`](../docs/work-items/R11.3-multi-chart-sheets.md) already records scheduler chart-capture increments. Extend that line; do not fork it.

### CR06 — Prevent disclosure of confidential paths in diagnostics (CONFIRMED, CODE-READY)

Where: [`Redactor.cs`](../src/GanttCreator.Core/Logging/Redactor.cs:18), [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:799).

What happens: the Windows path pattern ends each match at whitespace ([`[^\s]+`](../src/GanttCreator.Core/Logging/Redactor.cs:18)). The export success record interpolates the full path at [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:799). For `C:\Projects\Confidential Arbitration\Claimant Delay Report.png`, only the first segment is masked. The rest reaches the rolling log. [`RollingLog`](../src/GanttCreator.Core/Logging/RollingLog.cs:5) redacts before writing, but the partial match leaks the suffix. The plan's example is correct.

Fix (smallest scope): drop the `path=` field from the record at [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:799). Keep target, dimensions, dropped-row count, and elapsed time. Harden [`Redactor`](../src/GanttCreator.Core/Logging/Redactor.cs:51) tests for spaces, UNC shares, and quoted paths as defence in depth. Behaviour change: one log field removed. No user-visible change.

Tests: [`RedactorTests`](../tests/GanttCreator.Core.Tests/Logging/RedactorTests.cs) cases for spaced and UNC paths, plus one assertion that the emitted export record contains no path segment. Every new rejection-style assertion ships in the same diff, per [`AGENTS.md`](../AGENTS.md).

### CR07 — Establish a deterministic PNG operation lifecycle and cleanup outcome (CONFIRMED, CODE-READY)

Where: [`AtomicPngFileWriter.cs`](../src/GanttCreator.Raster/AtomicPngFileWriter.cs:201), [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:1009).

What happens: [`DeleteTempQuietly()`](../src/GanttCreator.Raster/AtomicPngFileWriter.cs:201) swallows every deletion failure, by its own doc comment at [`AtomicPngFileWriter.cs`](../src/GanttCreator.Raster/AtomicPngFileWriter.cs:196). A leftover temp file is never reported. In [`StartChunkedRender()`](../src/GanttCreator.AddIn/ExportPngCommand.cs:918), the session is created at [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:934), but the first post at [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:1009) sits outside any try block. If that post throws, [`Fail()`](../src/GanttCreator.AddIn/ExportPngCommand.cs:944) never runs and the session is not disposed. No single-active-export guard was found in [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs) (ledger item 8). [`MaxTotalPixels`](../src/GanttCreator.Raster/ExportSize.cs:54) is 100,000,000, as the plan states.

Fix (smallest scope): wrap the first post so a throw routes through [`Fail()`](../src/GanttCreator.AddIn/ExportPngCommand.cs:944). Surface a temp-cleanup failure as a typed secondary outcome in [`AtomicPngFileWriter`](../src/GanttCreator.Raster/AtomicPngFileWriter.cs:201) without replacing the primary outcome, and without logging the path (CR06). Confirm first whether ribbon enablement already blocks re-entry; add a single-active guard only if it does not. Behaviour change: failure reporting only. The atomic write guarantee at [`AtomicPngFileWriter.cs`](../src/GanttCreator.Raster/AtomicPngFileWriter.cs:190) is unchanged.

Tests: first-post failure injection in [`ExportPngChunkedTests`](../tests/GanttCreator.AddIn.Tests/ExportPngChunkedTests.cs); temp-delete refusal through the existing seam at [`AtomicPngFileWriter.cs`](../src/GanttCreator.Raster/AtomicPngFileWriter.cs:205) in [`AtomicPngFileWriterTests`](../tests/GanttCreator.Raster.Tests/AtomicPngFileWriterTests.cs); second-invocation refusal if a guard is added.

### CR08 — Prove live responsiveness and cancellation (PARTIALLY-TRUE, NEEDS-ARCHITECT)

Where: [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:981), [`R9.1-cancellation-live.md`](../docs/evidence/R9.1-cancellation-live.md:8).

What matches: the encode is still one synchronous call inside the chunk at [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:981). A primitive count is not a time bound. The live record at [`R9.1-cancellation-live.md`](../docs/evidence/R9.1-cancellation-live.md:44) shows a 2,077 × 45,027 px export at about 6.6 seconds with no cancel performed.

What does not match: commit `8d1a00e0` landed after the baseline. It forces repaints, names the stage, and honours a cancel pressed during encode before clipboard delivery. The blank-dialog half of F10 is fixed in code. The plan does not know about this commit.

Conflict to resolve: the owner waived the live-cancel observations on 2026-12-11 at [`R9.1-cancellation-live.md`](../docs/evidence/R9.1-cancellation-live.md:18). CR08 asks for a live cancel click and a responsiveness criterion. Whether the waiver still stands, and what the criterion is, is an owner decision. The live part is UNVERIFIABLE-OFFICE-ONLY here.

Overlap: [`R9.1-cancellation-deadline.md`](../docs/work-items/R9.1-cancellation-deadline.md). Reopen or amend that item; do not run CR08 as a parallel track.

### CR09 — Resolve the Fix transaction boundary before changing recovery ordering (PARTIALLY-TRUE, NEEDS-ARCHITECT)

Where: [`RepairConfigCommand.cs`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:192), [`R9.4-shape-ownership-repair.md`](../docs/work-items/R9.4-shape-ownership-repair.md:191).

What matches: [`Recover()`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:192) runs before [`checker.Check()`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:207). A later refusal therefore follows a committed structural recovery. The code order in the plan is correct.

What does not match: the plan says the R9.4 work item promises zero mutations before the full integrity outcome. The work item actually carves recovery out. At [`R9.4-shape-ownership-repair.md`](../docs/work-items/R9.4-shape-ownership-repair.md:191) it states that recovery keeps its separate confirmation and position, and that the zero-mutation rule governs the configuration repair and the duplicate delete. That is close to the plan's Option A, already adopted in text. The remaining defect is narrower: terminal wording must never claim the whole operation changed nothing when recovery committed. [`BuildSummaryWithRecovery()`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:462) already prefixes recovery outcomes, so the gap may be test coverage, not design.

Disposition: NEEDS-ARCHITECT to confirm Option A is the intended reading and to pin the combined recovery-plus-refusal case with a test. Do not reorder [`Recover()`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:192) before that decision. No code change is ready yet.

### CR10 — Consolidate responsibility boundaries only where justified (PARTIALLY-TRUE, REJECT)

Where: measured line counts in this session — [`RibbonStateService.State.cs`](../src/GanttCreator.AddIn/RibbonStateService.State.cs) 2,485 lines, [`RibbonStateService.cs`](../src/GanttCreator.AddIn/RibbonStateService.cs) 1,630, [`GanttRibbon.Callbacks.cs`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs) 2,236, [`GanttRefreshOrchestrator.cs`](../src/GanttCreator.Office/GanttRefreshOrchestrator.cs) 1,950, [`SceneBuilder.cs`](../src/GanttCreator.Core/Scene/SceneBuilder.cs) 1,963, [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs) 1,199.

What matches: five of six counts match the plan exactly. [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs) grew from the plan's 1,164 to 1,199 after commit `8d1a00e0`.

Why REJECT as a standalone item: the plan itself says to close CR10 with evidence if CR01–CR07 establish the separation, and forbids refactoring to reduce line count. File length alone is not a defect with a breaking input. Revisit only the state-lifetime residue left after CR01, CR03, CR04, CR05, and CR07 land. That residue is already tracked inside those items.

### CR11 — Establish cross-renderer fidelity acceptance evidence (PARTIALLY-TRUE, NEEDS-ARCHITECT)

Where: [`PowerPointPasteValidator.cs`](../src/GanttCreator.Core/Export/PowerPointPasteValidator.cs:122).

What matches: [`Validate()`](../src/GanttCreator.Core/Export/PowerPointPasteValidator.cs:122) checks count at [`PowerPointPasteValidator.cs`](../src/GanttCreator.Core/Export/PowerPointPasteValidator.cs:152), group type, and bounds. It does not compare per-shape position, fill, stroke, label, or z-order. The plan's F15 description is accurate.

What already exists: host-free equivalence coverage at [`EquivalenceThinSliceTests`](../tests/GanttCreator.Core.Tests/Scene/EquivalenceThinSliceTests.cs:34), [`RepresentativeAcceptanceFixtureTests`](../tests/GanttCreator.Core.Tests/Scene/RepresentativeAcceptanceFixtureTests.cs:26), and [`GoldenRasterRepresentativeTests`](../tests/GanttCreator.Raster.Tests/GoldenRasterRepresentativeTests.cs:53). These pin the scene and the raster output. They do not compare four live outputs from one fixture (ledger item 7).

Why NEEDS-ARCHITECT: the live comparison needs approved tolerances and a host matrix. The validator's existing tolerance at [`PowerPointPasteValidator.cs`](../src/GanttCreator.Core/Export/PowerPointPasteValidator.cs:100) covers bounds only. Per-shape tolerances are a new contract decision. The live runs are UNVERIFIABLE-OFFICE-ONLY here. Do not broaden the production validator without evidence of an actual mismatch, as the plan itself states.

Overlap: R8.4 representative baselines and R7.3 paste validation. Extend those; do not build a second geometry engine.

## Prioritized CODE-READY list

Only these items proceed to implementation. Each states the smallest coherent diff, the required tests, and the gate. Order is by harm, not by ease.

1. **CR06 — path disclosure in diagnostics.** Diff: [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:799) (drop the `path=` field) and [`RedactorTests`](../tests/GanttCreator.Core.Tests/Logging/RedactorTests.cs) (spaced, UNC, and quoted path cases). Layer: AddIn plus Core tests. Gate: targeted tests, then [`verify-quick.ps1`](../scripts/verify-quick.ps1).
2. **CR03 — deferred and partial repair reporting.** Diff: [`RepairConfigCommand.cs`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:239) (remedy on the empty-plan path) and [`RepairConfigCommand.cs`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:392) (return refused count; report it in summary and trace). Layer: AddIn only. Tests: the five cases in the CR03 detail above, in [`RepairConfigCommandShapeTests.cs`](../tests/GanttCreator.AddIn.Tests/RepairConfigCommandShapeTests.cs). Gate: targeted tests, then [`verify-quick.ps1`](../scripts/verify-quick.ps1).
3. **CR07 — PNG lifecycle and cleanup outcome.** Diff: [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:1009) (first post routes through [`Fail()`](../src/GanttCreator.AddIn/ExportPngCommand.cs:944)) and [`AtomicPngFileWriter.cs`](../src/GanttCreator.Raster/AtomicPngFileWriter.cs:201) (typed secondary cleanup outcome, no path logged). First confirm whether re-entry is already blocked (ledger item 8); add a guard only if it is not. Tests: [`ExportPngChunkedTests`](../tests/GanttCreator.AddIn.Tests/ExportPngChunkedTests.cs) post-failure injection and [`AtomicPngFileWriterTests`](../tests/GanttCreator.Raster.Tests/AtomicPngFileWriterTests.cs) delete-refusal. Gate: targeted tests, then [`verify-quick.ps1`](../scripts/verify-quick.ps1).

Verification-only follow-up, not a code change: strengthen CR02's test with a stateful fake that shifts indices on delete, in [`RepairConfigCommandShapeTests.cs`](../tests/GanttCreator.AddIn.Tests/RepairConfigCommandShapeTests.cs:408). The live copy case stays owed to [`verify-office.ps1`](../scripts/verify-office.ps1).

## NEEDS-ARCHITECT list

1. **CR01** — workbook-session identity for chart-keyed accepted facts. Blocks CR04 and CR05. Decision needed: the session key source, its behaviour for copied workbooks, and its reset points (rename, delete, close, teardown).
2. **CR04** — origin-workbook binding for deferred PNG preference writes. Depends on the CR01 session key. The skip-on-unproved-origin fallback is the safe default until then.
3. **CR05** — pending-work survival across navigation. Same-workbook per-chart slots are definable now; completing work for an inactive workbook needs an owner ruling.
4. **CR08** — live responsiveness criterion, and whether the 2026-12-11 waiver at [`R9.1-cancellation-live.md`](../docs/evidence/R9.1-cancellation-live.md:18) still stands after commit `8d1a00e0`.
5. **CR09** — confirm Option A (separate recovery transaction, as already written at [`R9.4-shape-ownership-repair.md`](../docs/work-items/R9.4-shape-ownership-repair.md:191)) or direct Option B. Pin the combined case with a test either way.
6. **CR11** — per-shape fidelity tolerances and the host matrix for a four-output live comparison. Production validator stays structural until a mismatch is measured.

## REJECT / STALE list

- **CR02 (STALE/ALREADY-FIXED):** descending-index deletion landed in commit `4393ab46` at [`RepairConfigCommand.cs`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:398). No new code change. Residual: stateful-fake test and live case only.
- **CR10 (REJECT as a standalone refactor):** line counts are confirmed, but length is not a defect. The plan's own exit condition applies — close with evidence after CR01–CR07, and track any residue inside those items.

## Plan sections that are not CR items

- Section 5 (cross-feature matrix) restates CR01–CR11 combinations. It adds no new claim, so it carries no separate classification. Its scenarios become acceptance tests inside the CR items above.
- Section 6 (release gates) is partly stale. Commits after the baseline landed R10.1 (`883bf23d`), R10.2 (`29ec2da3`), R10.3 (`d35af466`), R10.4 (`8eddfb92`), and R10.5 (`2cc3171e`), per the observed `git log`. The plan's statements that signing and clean-machine evidence were outstanding need rechecking against [`docs/STATUS.md`](../docs/STATUS.md) and [`SUPPORTED-OFFICE-MATRIX.md`](../docs/SUPPORTED-OFFICE-MATRIX.md) before anyone acts on them. Do not treat Section 6 as a defect list.

## Unknowns and blockers

- Blocker for CR01, CR04, CR05: no workbook-session identity exists in [`GanttChartRef`](../src/GanttCreator.Core/GanttChartRef.cs:20), and the persisted [`WorkbookId`](../src/GanttCreator.Core/GanttCatalogues.cs:117) collides across copied workbooks. One architect decision unblocks all three.
- Unknown: whether a second PNG export can start while one runs (ledger item 8). CR07's first step settles it by tracing ribbon enablement during a modeless export.
- Unknown: whether Excel permits a workbook switch mid-export on the macro queue (ledger item 9). The CR04 controlled-queue test proves the code path either way.
- Unknown: whether any four-output fidelity comparison already exists outside the searched test names (ledger item 7). A full test inventory would settle it; CR11's architect step should confirm before building new coverage.
- Not run: [`verify-quick.ps1`](../scripts/verify-quick.ps1), [`verify.ps1`](../scripts/verify.ps1), [`verify-office.ps1`](../scripts/verify-office.ps1), and all targeted tests. Reason: review-only task with no code change. No pass is claimed.

NEXT: code mode takes CR06, then CR03, then CR07, each as its own commit with tests in the same diff. Architect mode takes the CR01 session-key decision, which unblocks CR04 and CR05. The owner confirms CR08's criterion and CR09's Option A reading. This mode re-reviews after each slice.

## Validation (second pass)

- Date: 2026-12-12. Independent re-derivation against HEAD `06c73b2fde86f56ce3668cfedc2fe6d14849abff`.
- Method: read [`GanttCreator_Remediation_Work_Plan.md`](GanttCreator_Remediation_Work_Plan.md) and this review in full. Re-read every cited source, test, and doc line. Observed `git log` and `git show` output for commits `4393ab46` and `8d1a00e0`. Counted lines with `findstr`. No test or gate was run.
- Gates: `Not run` — [`verify-quick.ps1`](../scripts/verify-quick.ps1), [`verify.ps1`](../scripts/verify.ps1), [`verify-office.ps1`](../scripts/verify-office.ps1). Reason: validation changes no code.

VERDICT: Ship with fixes — all eleven classifications stand. Two dispositions change. CR05 splits. CR09 moves to code-ready verification.

SCOPE: CR01–CR11 only. Live Excel and PowerPoint behaviour excluded.

COUNTS: 6 AGREE, 3 AGREE-WITH-CORRECTION, 2 DISAGREE on disposition, 0 classification overturns.

TOP RISK: The CR01 session decision still blocks CR04. CR05a no longer waits for it.

### Per-item verdicts

| Item | First-pass claim | Validation verdict | Evidence (re-derived) |
|---|---|---|---|
| CR01 | CONFIRMED, NEEDS-ARCHITECT | AGREE | One flag, one warning list, one validation list, one timestamp: [`ChartRenderCurrent`](../src/GanttCreator.AddIn/RibbonStateService.cs:100), [`_lastSuccessfulSceneWarnings`](../src/GanttCreator.AddIn/RibbonStateService.cs:127). [`MarkChartRenderCurrent()`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:1279) takes no chart. Postlude publishes with no chart key: [`MarkChartRenderCurrent()`](../src/GanttCreator.AddIn/RefreshSheetCommand.cs:410). [`GanttChartRef`](../src/GanttCreator.Core/GanttChartRef.cs:32) has no workbook member. [`ShapeDeltaCache`](../src/GanttCreator.Office/ShapeDeltaCache.cs:23) keys by chart id only. |
| CR02 | STALE/ALREADY-FIXED, REJECT | AGREE | Global descending delete: [`OrderByDescending()`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:398). Commit `4393ab46` observed by `git show --stat`. Test records order only: [`Two_proven_duplicates_of_one_survivor_are_deleted_in_descending_index_order`](../tests/GanttCreator.AddIn.Tests/RepairConfigCommandShapeTests.cs:408) with a callback at [`RepairConfigCommandShapeTests.cs`](../tests/GanttCreator.AddIn.Tests/RepairConfigCommandShapeTests.cs:423). No shifting collection. |
| CR03 | PARTIALLY-TRUE, CODE-READY | AGREE-WITH-CORRECTION | Empty-plan exit before remedy: [`RepairConfigCommand.cs`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:239). Refused path already carries remedy: [`DeferredDuplicateRemedy`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:337). Deferred count increments at [`ShapeOwnershipRepair.cs`](../src/GanttCreator.Core/ConfigIntegrity/ShapeOwnershipRepair.cs:182). Corrections below. |
| CR04 | CONFIRMED, NEEDS-ARCHITECT | AGREE | Origin chart captured: [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:390). Shared delegate passed: [`PersistPngExportFolder`](../src/GanttCreator.AddIn/ExportPngCommand.cs:422). Writer resolves active workbook: [`ActiveWorkbook`](../src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:409) in [`WriteSettings()`](../src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:399). |
| CR05 | CONFIRMED, NEEDS-ARCHITECT | DISAGREE (split) | Sheet activation cancels pending work: [`OnSheetActivated()`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2314). Single pending slot: [`_pendingChart`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:95). Type heal takes no chart: [`_typeHeal`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:586), and [`RunForExcel()`](../src/GanttCreator.AddIn/TypeChangeHealCommand.cs:37) resolves the active chart at [`TypeChangeHealCommand.cs`](../src/GanttCreator.AddIn/TypeChangeHealCommand.cs:52). Split below. |
| CR06 | CONFIRMED, CODE-READY | AGREE-WITH-CORRECTION | Regex stops at whitespace: [`WindowsPathPattern()`](../src/GanttCreator.Core/Logging/Redactor.cs:18). Export record leaks path: [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:799). First pass missed three more sites. Correction below. |
| CR07 | CONFIRMED, CODE-READY | AGREE-WITH-CORRECTION | Cleanup swallows failures: [`DeleteTempQuietly()`](../src/GanttCreator.Raster/AtomicPngFileWriter.cs:201). First post outside any try: [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:1009). No guard found in [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs). CR04 dependency correction below. |
| CR08 | PARTIALLY-TRUE, NEEDS-ARCHITECT | AGREE | Encode is one synchronous call: [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:981). Commit `8d1a00e0` observed by `git show --stat`. Owner waiver stands in text: [`R9.1-cancellation-live.md`](../docs/evidence/R9.1-cancellation-live.md:18). Live size recorded at [`R9.1-cancellation-live.md`](../docs/evidence/R9.1-cancellation-live.md:44). |
| CR09 | PARTIALLY-TRUE, NEEDS-ARCHITECT | DISAGREE (disposition) | [`Recover()`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:192) runs before [`Check()`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:207). But [`R9.4-shape-ownership-repair.md`](../docs/work-items/R9.4-shape-ownership-repair.md:191) already carves recovery out. Option A is adopted text. Overturn below. |
| CR10 | PARTIALLY-TRUE, REJECT | AGREE | Line counts re-counted: 2,485 / 1,630 / 2,236 / 1,950 / 1,963 / 1,199. Five match the plan. [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs) grew after `8d1a00e0`. Length alone breaks no input. |
| CR11 | PARTIALLY-TRUE, NEEDS-ARCHITECT | AGREE | Validator checks count and bounds only: [`Validate()`](../src/GanttCreator.Core/Export/PowerPointPasteValidator.cs:122), [`PowerPointPasteValidator.cs`](../src/GanttCreator.Core/Export/PowerPointPasteValidator.cs:152). Bounds tolerance stated at [`PowerPointPasteValidator.cs`](../src/GanttCreator.Core/Export/PowerPointPasteValidator.cs:100). Host-free coverage exists: [`EquivalenceThinSliceTests`](../tests/GanttCreator.Core.Tests/Scene/EquivalenceThinSliceTests.cs:34). |

### Corrections and overturns

#### CR03 scope correction (still CODE-READY)

Two paths the first pass did not name must enter the same diff.

1. Declined confirmation: [`DeleteProvenDuplicates()`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:392) runs only when confirmation passes, at [`RepairConfigCommand.cs`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:309). A declined user gets no duplicate-specific wording. Add a declined-confirmation test.
2. Silent branch: a same-tag group whose tag is absent from the accepted scene hits [`ShapeOwnershipRepair.cs`](../src/GanttCreator.Core/ConfigIntegrity/ShapeOwnershipRepair.cs:186) and continues. It is neither deferred nor unexplained. Add a test and disposition it in the diff: deferred, unexplained, or proven-unreachable with a stated reason.

No contract decision is needed. Message and trace text only. Mutation rules unchanged.

#### CR06 scope correction (still CODE-READY, still first)

[`AtomicPngFileWriter.cs`](../src/GanttCreator.Raster/AtomicPngFileWriter.cs:146) writes `path=` on success. [`Record()`](../src/GanttCreator.Raster/AtomicPngFileWriter.cs:268) writes `path=` at [`AtomicPngFileWriter.cs`](../src/GanttCreator.Raster/AtomicPngFileWriter.cs:271) and [`AtomicPngFileWriter.cs`](../src/GanttCreator.Raster/AtomicPngFileWriter.cs:276). Same spaced-path leak through [`Redactor`](../src/GanttCreator.Core/Logging/Redactor.cs:51). Drop `path=` at all four sites. Keep stage, dimensions, bytes, exception type, and HRESULT.

Dispositioned, not leaks: [`InitialiseSheetCommand.cs`](../src/GanttCreator.AddIn/InitialiseSheetCommand.cs:130) prints an enum, [`WorkbookInitialisePath`](../src/GanttCreator.Office/WorkbookInitialiseOutcome.cs:93). [`PinnedFontSource.cs`](../src/GanttCreator.Raster/PinnedFontSource.cs:72) prints a font file path. Inspect it in the diff. Change it only if a test proves a user-identifying segment survives.

#### CR07 slice correction (CR07a CODE-READY, CR07b waits for CR04)

The plan orders CR07 after CR04. The first pass omitted that dependency.

- CR07a, code-ready now: route a first-post throw through [`Fail()`](../src/GanttCreator.AddIn/ExportPngCommand.cs:944) so [`RasterRenderSession`](../src/GanttCreator.AddIn/ExportPngCommand.cs:934) disposes. Surface temp-cleanup failure as a typed secondary outcome at [`AtomicPngFileWriter.cs`](../src/GanttCreator.Raster/AtomicPngFileWriter.cs:201), never replacing the primary outcome, never logging the path. Trace ribbon enablement first. Add a single-active guard only if re-entry is reachable.
- CR07b, blocked on CR04: originating-workbook closure handling during export. Do not code it before the CR04 proof decision.

#### CR05 split (DISAGREE with wholesale NEEDS-ARCHITECT)

- CR05a, CODE-READY: same-workbook survival only. Stop cancelling on sheet activation at [`RibbonStateService.State.cs`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2316). Keep cancellation on workbook change at [`RibbonStateService.State.cs`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2359) and [`RibbonStateService.State.cs`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2391). Replace the single slot at [`GanttRefreshScheduler.cs`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:95) with per-chart pending state. Pass the captured chart to Type heal. Run [`ChartStillExists()`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:615) before heal, not only before render. No contract change: [`AGENTS.md`](../AGENTS.md) already requires coalesced refresh for chart-affecting edits and forbids render on navigation.
- CR05b, NEEDS-ARCHITECT: completing work for an inactive workbook, or dispositioning it without retargeting. The plan itself requires owner direction here.

Downstream effect: CR05a leaves the CR01 critical path. It can sequence with CR06 and CR03. CR05b joins the CR01 decision.

#### CR09 overturn (NEEDS-ARCHITECT → CODE-READY verification)

[`R9.4-shape-ownership-repair.md`](../docs/work-items/R9.4-shape-ownership-repair.md:191) states recovery keeps its separate confirmation and position. The zero-mutation rule governs configuration repair and duplicate delete. That is the plan's Option A, already adopted in an approved work item. No new decision is needed to start.

Code-ready slice: one combined test — structural recovery commits, then a later Refuse finding stops all plan mutation. Assert exact before/after state and terminal wording. [`BuildSummaryWithRecovery()`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:462) already prefixes recovery outcomes. Fix wording only if the test exposes a false "unchanged" claim.

Escalation rule: if the test shows mutation beyond the [`R9.4-shape-ownership-repair.md`](../docs/work-items/R9.4-shape-ownership-repair.md:191) carve-out, stop. That becomes an architect decision. Do not reorder [`Recover()`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:192) in any case.

Downstream effect: CR09 no longer blocks CR03 planning. CR03 keeps its no-reorder constraint.

#### CR01 narrowing (still NEEDS-ARCHITECT)

Workbook-switch invalidation already exists. [`OnWorkbookActivated()`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2357) and [`OnWorkbookStateChanged()`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2389) clear the shared facts and call [`ResetDeltaCache()`](../src/GanttCreator.AddIn/RefreshSheetCommand.cs:166). The architect question narrows to one point: publish-time proof for a deferred pass that completes after a switch. Ratify invalidate-on-switch, or retain per-workbook entries keyed by a session identity. The same answer binds [`ShapeDeltaCache`](../src/GanttCreator.Office/ShapeDeltaCache.cs:23).

### Insufficient-evidence sub-parts (unchanged, labelled)

- CR02 post-delete proxy access: not re-read in [`ExcelShapeWriter.Identity.cs`](../src/GanttCreator.Office/ExcelShapeWriter.Identity.cs). The plan requires a change there only if verified. Status: INSUFFICIENT-EVIDENCE. It does not reopen CR02 code.
- CR07 re-entry: no guard found in [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs). Ribbon enablement during a modeless export was not traced. Status: unknown. CR07a step one settles it.
- CR11 absence claim: no four-output live comparison was found under the searched names. A full test inventory was not run. Status: inference. The architect step confirms inventory before building coverage.

### Missed-item check

- No missed CR item. Section 5 of [`GanttCreator_Remediation_Work_Plan.md`](GanttCreator_Remediation_Work_Plan.md) restates CR01–CR11 combinations. It adds no new claim.
- No missed overlap found in [`REMEDIATION-PLAN-A.md`](../docs/REMEDIATION-PLAN-A.md), [`REMEDIATION-PLAN-B.md`](../docs/REMEDIATION-PLAN-B.md), [`REMEDIATION-PLAN-C.md`](../docs/REMEDIATION-PLAN-C.md), or [`REMEDIATION-PLAN-GOLDEN-AND-D.md`](../docs/REMEDIATION-PLAN-GOLDEN-AND-D.md). Search terms: `CR01`, `F01`, `ChartRenderCurrent`, descending duplicate delete. Zero hits. Inference, limited terms.
- Section 6 of the plan is partly stale on code, still open on evidence. [`STATUS.md`](../docs/STATUS.md:5), [`STATUS.md`](../docs/STATUS.md:9), and [`STATUS.md`](../docs/STATUS.md:12) record R10.5, R10.3, and R10.2 agent slices landed. The same lines record blocked complete runs: clean machine, Trust Center gate, packaged-XLL load. First-pass caution stands.
- No invariant violation in the plan found. The plan flags owner approval where behaviour would change: dirty-state semantics in CR01, inactive-workbook completion in CR05, tolerances in CR11.

### Final validated queue

#### CODE-READY (code mode, one item per commit, tests in same diff)

1. **CR06** — drop `path=` at [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:799) and [`AtomicPngFileWriter.cs`](../src/GanttCreator.Raster/AtomicPngFileWriter.cs:146). Tests: spaced, UNC, and quoted paths in [`RedactorTests`](../tests/GanttCreator.Core.Tests/Logging/RedactorTests.cs); no path segment in the emitted export or png-write records. Gate: targeted tests, then [`verify-quick.ps1`](../scripts/verify-quick.ps1).
2. **CR03** — remedy on the empty-plan path at [`RepairConfigCommand.cs`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:239); refused and declined counts in summary and trace from [`DeleteProvenDuplicates()`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:392). Tests: exact copy with no scene and empty findings; tag absent from scene; mixed findings; all refused; one refused and one removed; declined confirmation. Harness: [`RepairConfigCommandShapeTests.cs`](../tests/GanttCreator.AddIn.Tests/RepairConfigCommandShapeTests.cs).
3. **CR05a** — same-workbook pending survival and captured-chart Type heal. Tests: edit A, activate B before debounce and after enqueue; edit A then B in one window; Type edit on A then navigate; chart deleted before callback. Harness: [`GanttRefreshSchedulerTests`](../tests/GanttCreator.AddIn.Tests/GanttRefreshSchedulerTests.cs). Priority change: inserted ahead of CR07a. Reason: dropped accepted work is silent data loss on a common input. A first-post throw needs a rare host failure.
4. **CR07a** — first-post disposal via [`Fail()`](../src/GanttCreator.AddIn/ExportPngCommand.cs:944); typed secondary cleanup outcome at [`AtomicPngFileWriter.cs`](../src/GanttCreator.Raster/AtomicPngFileWriter.cs:201); guard only if the ribbon trace proves re-entry. Tests: first-post injection in [`ExportPngChunkedTests`](../tests/GanttCreator.AddIn.Tests/ExportPngChunkedTests.cs); delete-refusal in [`AtomicPngFileWriterTests`](../tests/GanttCreator.Raster.Tests/AtomicPngFileWriterTests.cs).
5. **CR09 verification slice** — combined recovery-plus-refusal test pinning [`R9.4-shape-ownership-repair.md`](../docs/work-items/R9.4-shape-ownership-repair.md:191). Wording fix only if the test fails on wording. Escalate to architect only on mutation beyond the carve-out.

#### NEEDS-ARCHITECT (exact decision questions)

1. **CR01 + CR04 + CR05b (one decision)** — What proves workbook-session identity at deferred completion time? Options: invalidate-on-switch ratified as the boundary, or retain per-workbook entries keyed by a session identity. State the proof for a copied workbook with identical persisted ids, and the reset points: rename, delete, close, teardown. Blocks CR04 and CR05b. CR07b waits behind CR04.
2. **CR08** — Does the 2026-12-11 waiver at [`R9.1-cancellation-live.md`](../docs/evidence/R9.1-cancellation-live.md:18) still stand after commit `8d1a00e0`? If not, what numeric responsiveness criterion must a live export meet?
3. **CR11** — What per-shape tolerances and host matrix govern a four-output live comparison? First confirm no such comparison already exists outside the searched names.

#### CLOSED / REJECTED

- **CR02** — already fixed by commit `4393ab46` at [`RepairConfigCommand.cs`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:398). No new code. Verification only: stateful shifting fake in [`RepairConfigCommandShapeTests.cs`](../tests/GanttCreator.AddIn.Tests/RepairConfigCommandShapeTests.cs:408), plus the live copy case under [`verify-office.ps1`](../scripts/verify-office.ps1).
- **CR10** — rejected as a standalone refactor. The plan's own exit condition applies at [`GanttCreator_Remediation_Work_Plan.md`](GanttCreator_Remediation_Work_Plan.md):267. Residue is tracked inside CR01, CR03, CR04, CR05, and CR07a. Revisit only after those land.

NEXT: code mode takes CR06, CR03, CR05a, CR07a, then the CR09 test slice. Architect mode takes the single CR01/CR04/CR05b session decision. The owner answers CR08 and CR11. This mode re-reviews after each slice.

## Final verification (post-implementation)

- Date: 2026-12-12. Final verifier, review only. No production code, test, or doc was changed by this pass except this appended section.
- Inputs read in full: [`GanttCreator_Remediation_Work_Plan.md`](GanttCreator_Remediation_Work_Plan.md), this review including the Validation second pass, and [`GanttCreator_Remediation_Work_Plan-ARCHITECTURE.md`](GanttCreator_Remediation_Work_Plan-ARCHITECTURE.md). Contract: [`AGENTS.md`](../AGENTS.md).
- Scope verified: the staged diff only. Observed `git status --short`: 23 staged files, 1,670 insertions, 272 deletions. The two untracked plan files are not part of the diff. Excluded: live Excel and PowerPoint behaviour. No live gate was run.

VERDICT: Ship as staged. No blocking defect was found in the staged diff.

SCOPE: 23 staged files against CR01–CR11 as sliced in the validated queue and [`GanttCreator_Remediation_Work_Plan-ARCHITECTURE.md`](GanttCreator_Remediation_Work_Plan-ARCHITECTURE.md) §1–§3.

COUNTS: 9 VERIFIED, 4 VERIFIED-WITH-DEFECTS, 0 NOT-VERIFIED. Defects below are non-blocking. Each fails in the safe direction or is a test gap with a live run still owed.

TOP RISK: The refresh postlude proof is stricter than the architecture decision. It can drop accepted-fact publication for the origin chart after same-workbook navigation. It cannot publish foreign facts.

### Per-item verdicts

| Item | Verdict | Evidence in the staged diff |
|---|---|---|
| CR06 | VERIFIED | `path=` dropped at [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:860) and in [`AtomicPngFileWriter.cs`](../src/GanttCreator.Raster/AtomicPngFileWriter.cs:293). Font path replaced by a presence flag at [`PinnedFontSource.cs`](../src/GanttCreator.Raster/PinnedFontSource.cs:72). [`WindowsPathPattern()`](../src/GanttCreator.Core/Logging/Redactor.cs:18) now matches quoted and spaced paths. Four new facts in [`RedactorTests.cs`](../tests/GanttCreator.Core.Tests/RedactorTests.cs:171) plus the no-path record fact in [`AtomicPngFileWriterTests.cs`](../tests/GanttCreator.Raster.Tests/AtomicPngFileWriterTests.cs:34). |
| CR03 | VERIFIED | Empty-plan remedy at [`RepairConfigCommand.cs`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:241). [`DeleteProvenDuplicates()`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:392) returns removed and refused counts. Declined wording at [`RepairConfigCommand.cs`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:320). Tag-absent group now defers at [`ShapeOwnershipRepair.cs`](../src/GanttCreator.Core/ConfigIntegrity/ShapeOwnershipRepair.cs:188). Tests cover empty plan, tag-absent, declined, and mixed refused/removed at [`RepairConfigCommandShapeTests.cs`](../tests/GanttCreator.AddIn.Tests/RepairConfigCommandShapeTests.cs:444). |
| CR05a | VERIFIED | Per-chart pending bursts at [`GanttRefreshScheduler.cs`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:94). Sheet activation no longer cancels at [`RibbonStateService.State.cs`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2336). Workbook-change cancellation kept at [`RibbonStateService.State.cs`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2379). Captured chart passed to heal at [`TypeChangeHealCommand.cs`](../src/GanttCreator.AddIn/TypeChangeHealCommand.cs:37), with existence checked before heal at [`GanttRefreshScheduler.cs`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:692). |
| CR07a | VERIFIED | First-post throw routes through [`Fail()`](../src/GanttCreator.AddIn/ExportPngCommand.cs:1015) at [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:1083). Session-creation throw contained at [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:1005). [`CleanupFailure`](../src/GanttCreator.Raster/PngWriteOutcome.cs:20) added; primary outcome preserved at [`AtomicPngFileWriter.cs`](../src/GanttCreator.Raster/AtomicPngFileWriter.cs:64). Single-active guard [`AlreadyRunning`](../src/GanttCreator.AddIn/ExportPngCommand.cs:175) acquired at [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:573) and released first in [`Complete()`](../src/GanttCreator.AddIn/ExportPngCommand.cs:586). |
| CR09 | VERIFIED | Verification only, as claimed. Combined recovery-plus-refusal fact at [`RepairConfigCommandShapeTests.cs`](../tests/GanttCreator.AddIn.Tests/RepairConfigCommandShapeTests.cs:611). It proves recovery commits and no plan mutation follows. Recovery order is unchanged at [`RepairConfigCommand.cs`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:194). No mutation beyond the Option A carve-out was shown. |
| CR01 | VERIFIED-WITH-DEFECTS | Chart-keyed facts at [`RibbonStateService.cs`](../src/GanttCreator.AddIn/RibbonStateService.cs:94). Generation at [`RibbonStateService.cs`](../src/GanttCreator.AddIn/RibbonStateService.cs:115), advanced only at [`RibbonStateService.State.cs`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2385), [`RibbonStateService.State.cs`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2431), and teardown at [`RibbonStateService.State.cs`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2496). No retained per-workbook entries. No persisted session key. Core unchanged in this item. Defect D1 below. |
| CR04 | VERIFIED-WITH-DEFECTS | Origin generation captured at [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:405). [`PersistFolder()`](../src/GanttCreator.AddIn/ExportPngCommand.cs:407) proves generation and chart identity in the same STA turn, then calls [`PersistPngExportFolder()`](../src/GanttCreator.AddIn/ExportPngCommand.cs:420). No fallback workbook. Defect D2 below. |
| CR05b | VERIFIED | Generation proof before heal and render at [`GanttRefreshScheduler.cs`](../src/GanttRefreshScheduler.cs:678). Workbook-switch drop fact at [`GanttRefreshSchedulerTests.cs`](../tests/GanttCreator.AddIn.Tests/GanttRefreshSchedulerTests.cs:1132). Inactive-workbook work is dropped, never retargeted. |
| CR07b | VERIFIED-WITH-DEFECTS | Committed delivery and one terminal outcome survive a simulated switch at [`ExportPngChunkedTests.cs`](../tests/GanttCreator.AddIn.Tests/ExportPngChunkedTests.cs:427). Guard release after completion is proven at [`ExportPngChunkedTests.cs`](../tests/GanttCreator.AddIn.Tests/ExportPngChunkedTests.cs:380). Defect D2 below covers the weak switch simulation. |
| CR08 | VERIFIED | Host-free slice only, as claimed. Cancel-during-encode fact at [`ExportPngChunkedTests.cs`](../tests/GanttCreator.AddIn.Tests/ExportPngChunkedTests.cs:194). Per-chunk repaint and stage-sequence fact at [`ExportPngChunkedTests.cs`](../tests/GanttCreator.AddIn.Tests/ExportPngChunkedTests.cs:233). No production threshold was invented. No chunk-size change is in the diff. Live part remains waived and `Not run` per [`GanttCreator_Remediation_Work_Plan-ARCHITECTURE.md`](GanttCreator_Remediation_Work_Plan-ARCHITECTURE.md) §2. |
| CR11 | VERIFIED-WITH-DEFECTS | Host-free slice only, as claimed. Tolerances reuse [`GeometryMatchTolerancePt`](../src/GanttCreator.Core/Scene/HostOwnedGeometry.cs:56) and [`HostResizeTolerancePt`](../src/GanttCreator.Core/Scene/HostOwnedGeometry.cs:49) in [`CrossRendererFidelityTests.cs`](../tests/GanttCreator.Core.Tests/Scene/CrossRendererFidelityTests.cs:19). Production [`Validate()`](../src/GanttCreator.Core/Export/PowerPointPasteValidator.cs:122) has an empty staged diff. Entity-guide amendment at [`07-GANTT-ENTITY-GUIDE.md`](../docs/07-GANTT-ENTITY-GUIDE.md:916). Live four-output run is `Not run`. The constants fact at [`CrossRendererFidelityTests.cs`](../tests/GanttCreator.Core.Tests/Scene/CrossRendererFidelityTests.cs:23) only pins two literals. It proves little. The per-primitive comparison at [`CrossRendererFidelityTests.cs`](../tests/GanttCreator.Core.Tests/Scene/CrossRendererFidelityTests.cs:28) is the real evidence. |
| CR02-verif | VERIFIED | Stateful shifting-collection fact at [`RepairConfigCommandShapeTests.cs`](../tests/GanttCreator.AddIn.Tests/RepairConfigCommandShapeTests.cs:555). The fake removes by index and checks the positional proof on each delete. No production change to deletion order. Live copy case remains owed. |
| CR10 | VERIFIED | Closed with no standalone refactor. No unrelated restructuring was found in the staged diff. Residue stays tracked inside CR01, CR04, and CR05. |

### Defects (all non-blocking)

#### D1. Postlude proof requires the active chart, not existence in the workbook (CR01)

Where: [`FinishRefresh()`](../src/GanttCreator.AddIn/RefreshSheetCommand.cs:401), proof at [`RefreshSheetCommand.cs`](../src/GanttCreator.AddIn/RefreshSheetCommand.cs:416).

What happens: the architecture decision defines proof as generation unchanged and the captured chart still existing in the active workbook. The code instead requires [`ActiveChartIdEquals()`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:1289) to be true when a locator exists.

Why it matters: edit chart A, navigate to chart B in the same workbook, and the queued pass renders A. The postlude then drops A's accepted facts because B is active. The render is correct. The ribbon facts for A stay stale until the next pass.

Proof: fact. The proof lines were read in this pass. The scheduler renders the captured chart after navigation at [`GanttRefreshScheduler.cs`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:727). The postlude then applies the stricter test.

Fix: prove existence by chart identity in the active workbook. Do not require the origin chart to be active. Behaviour change: accepted facts publish for the origin chart after same-workbook navigation. No foreign publish becomes possible, because facts stay chart-keyed.

Improved code:

```csharp
bool proofOk = generation is null || generation.Value == stateService.WorkbookGeneration;
if (proofOk && chart is not null && stateService.HasChartLocator)
{
    proofOk = stateService.ChartExistsInActiveWorkbook(chart);
}
```

#### D2. CR04 live delegate and CR07b switch simulation are not proven host-free (CR04, CR07b)

Where: [`PersistFolder()`](../src/GanttCreator.AddIn/ExportPngCommand.cs:407) and [`A_workbook_switch_mid_export_still_delivers_and_persists_once_at_delivery()`](../tests/GanttCreator.AddIn.Tests/ExportPngChunkedTests.cs:427).

What happens: the production delegate resolves the active chart through COM. No host-free test exercises it. The CR07b fact sets a local `switched` flag that production code never reads. It proves one delivery and one persist call. It does not prove skip-on-switch.

Why it matters: a wiring error in the live delegate would stay hidden until a human host run. The failure direction is a skipped preference write, not a wrong-workbook write, because the proof runs before the write in the same turn.

Proof: fact. The test body was read in this pass. The delegate body was read in this pass.

Fix: keep the code. Add the controlled-queue live case to the Office gate record. Do not claim the host-free fact proves the switch case. Behaviour change: none.

### Risk adjudication

| Risk | Verdict | Evidence |
|---|---|---|
| (a) Generation increments drop legitimate deferred work | REAL-NONBLOCKING | [`AdvanceWorkbookGeneration()`](../src/GanttCreator.AddIn/RibbonStateService.cs:119) is called only from workbook activation, workbook state change, and teardown. Those handlers already cancelled pending work and cleared facts before this change. The new dropping is limited to postlude publication and preference persistence. It fails safe and leaves a trace. Live rename and `SaveAs` behaviour is still unknown. Defer to the Office gate. |
| (b) CR04 COM delegate untested host-free | REAL-NONBLOCKING | See D2. Code inspected at [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:407). Live controlled-queue test owed. |
| (c) Abandoned chunked export holds the single-active guard | NOT-A-DEFECT | [`Complete()`](../src/GanttCreator.AddIn/ExportPngCommand.cs:586) releases the guard before any other work. First-post and session-creation failures route to the same terminal path. The synchronous-head catch at [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:546) clears and rethrows. A guard held past process teardown has no reachable user. Residual risk is accepted. |
| (d) Postlude proof only when a locator is present | NOT-A-DEFECT | Production sets the locator at [`GanttRibbon.cs`](../src/GanttCreator.AddIn/GanttRibbon.cs:50). Without a locator, the generation proof still applies at [`RefreshSheetCommand.cs`](../src/GanttCreator.AddIn/RefreshSheetCommand.cs:416). The stricter active-chart half is defect D1, not a missing-proof hole. |

### Scope and invariant checks

- No scope creep found. Core changes are limited to [`Redactor.cs`](../src/GanttCreator.Core/Logging/Redactor.cs:18) and [`ShapeOwnershipRepair.cs`](../src/GanttCreator.Core/ConfigIntegrity/ShapeOwnershipRepair.cs:188). Core gained no Office dependency.
- No persisted session key was added. No per-workbook entry is retained across a workbook switch. [`ClearAcceptedFacts()`](../src/GanttCreator.AddIn/RibbonStateService.cs:148) runs at each workbook boundary.
- No test was deleted. Removed test lines are signature adaptations for the heal delegate and one trace-string update at [`RepairConfigCommandTests.cs`](../tests/GanttCreator.AddIn.Tests/RepairConfigCommandTests.cs:237). No threshold was loosened.
- Every new refusal path has a positive test in the same diff: generation refusal, workbook-changed burst drop, already-running refusal, cleanup failure, deferred duplicate remedy, and declined confirmation.
- [`STATUS.md`](../docs/STATUS.md) is not in the staged diff. The ADR-DRAFT in [`GanttCreator_Remediation_Work_Plan-ARCHITECTURE.md`](GanttCreator_Remediation_Work_Plan-ARCHITECTURE.md) §1.7 was not turned into a file. Checklist sections A–N are not claimed. These match the implementer claims.

### Gates run by this verifier

- `git diff --cached --check`: observed clean. Exit code 0.
- AddIn targeted suites ([`GanttRefreshSchedulerTests`](../tests/GanttCreator.AddIn.Tests/GanttRefreshSchedulerTests.cs), [`ExportPngChunkedTests`](../tests/GanttCreator.AddIn.Tests/ExportPngChunkedTests.cs), [`RefreshSheetCommandTests`](../tests/GanttCreator.AddIn.Tests/RefreshSheetCommandTests.cs), [`RibbonStateSnapshotTests`](../tests/GanttCreator.AddIn.Tests/RibbonStateSnapshotTests.cs), [`RepairConfigCommandShapeTests`](../tests/GanttCreator.AddIn.Tests/RepairConfigCommandShapeTests.cs)): observed 111 passed, 0 failed.
- Core targeted suites ([`RedactorTests`](../tests/GanttCreator.Core.Tests/RedactorTests.cs), [`ShapeOwnershipClassifierTests`](../tests/GanttCreator.Core.Tests/ShapeOwnershipClassifierTests.cs), [`CrossRendererFidelityTests`](../tests/GanttCreator.Core.Tests/Scene/CrossRendererFidelityTests.cs)): observed 59 passed, 0 failed.
- Raster targeted suite ([`AtomicPngFileWriterTests`](../tests/GanttCreator.Raster.Tests/AtomicPngFileWriterTests.cs)): observed 20 passed, 0 failed.
- Full [`verify-quick.ps1`](../scripts/verify-quick.ps1): not re-run. Targeted results do not contradict the implementer claim of 6,625 tests passing. The implementer reported attempt 1 failed on CRLF line endings and attempt 2 passed. That history is the implementer's claim, not re-observed here.
- [`verify-office.ps1`](../scripts/verify-office.ps1): `Not run`. Live CR04, CR08, CR11, and CR02 cases remain owed to a human host.

NEXT: the commit owner lands the staged diff as-is, updates [`STATUS.md`](../docs/STATUS.md), and tracks D1 plus the live Office cases as follow-up. Code mode takes D1 when the refresh postlude is next touched. This mode re-reviews D1 after that change.

## Outstanding-items verification

VERDICT: CLOSED-WITH-DEFECTS (non-blocking list below; no blocking defect found).
SCOPE: commits `5ed8f630` (23 files) and `46de106f` (5 files), checked against [`GanttCreator_Remediation_Work_Plan.md`](GanttCreator_Remediation_Work_Plan.md), the Final verification above, and [`GanttCreator_Remediation_Work_Plan-ARCHITECTURE.md`](GanttCreator_Remediation_Work_Plan-ARCHITECTURE.md) §1.3, §1.7, §3. Excluded: live Excel and PowerPoint behaviour. Full [`verify.ps1`](../scripts/verify.ps1) and [`verify-quick.ps1`](../scripts/verify-quick.ps1) were not re-run. Targeted tests did not contradict the claims.
COUNTS: 0 blockers, 0 high, 2 medium (process and evidence limits), 0 low.

TOP RISK: No product-code risk blocks closure. The residual risk is process. One large commit hides per-CR review boundaries.

| # | Item | Verdict | Evidence |
|---|------|---------|----------|
| 1 | D1 identity proof | VERIFIED | [`FinishRefresh()`](../src/GanttCreator.AddIn/RefreshSheetCommand.cs:401) |
| 2 | D2 extraction and CR07b test | VERIFIED-WITH-DEFECTS | [`CreateOriginBoundPersistFolder()`](../src/GanttCreator.AddIn/ExportPngCommand.cs:397) |
| 3 | CR11 constants test | VERIFIED | [`The_acceptance_tolerances_reuse_the_existing_constants()`](../tests/GanttCreator.Core.Tests/Scene/CrossRendererFidelityTests.cs:20) |
| 4 | ADR-0088 | VERIFIED | [`0088-workbook-session-boundary.md`](../docs/adr/0088-workbook-session-boundary.md:1) |
| 5 | [`STATUS.md`](../docs/STATUS.md:1) entry | VERIFIED | [`STATUS.md`](../docs/STATUS.md:1) |
| 6 | Two-commit grouping | VERIFIED-WITH-DEFECTS | Commit `5ed8f630` body; [`AGENTS.md`](../AGENTS.md) one-concern rule |

### 1. D1 identity proof (VERIFIED)

Where: [`FinishRefresh()`](../src/GanttCreator.AddIn/RefreshSheetCommand.cs:421) and [`ChartExistsInActiveWorkbook()`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:1298).
What happens: generation must match first. Then the captured chart must exist by [`GanttChartId`](../src/GanttCreator.Core/GanttChartId.cs) in the active workbook. The origin chart need not be active.
Why it matters: same-workbook navigation now publishes the origin chart. A foreign chart still drops. Facts stay chart-keyed.
Proof: fact. [`ActiveChartIdEquals()`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:1298) has zero hits in `src/` and `tests/`. The live caller captures generation at [`RefreshSheetCommand.cs`](../src/GanttCreator.AddIn/RefreshSheetCommand.cs:331) and passes it at [`RefreshSheetCommand.cs`](../src/GanttCreator.AddIn/RefreshSheetCommand.cs:376). A locator exception returns `false` at [`RibbonStateService.State.cs`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:1306). The method has no `await` between proof and publish. Publish is gated at [`RefreshSheetCommand.cs`](../src/GanttCreator.AddIn/RefreshSheetCommand.cs:432).
Tests: navigation publishes at [`RefreshSheetCommandTests.cs`](../tests/GanttCreator.AddIn.Tests/RefreshSheetCommandTests.cs:377). Foreign chart drops at [`RefreshSheetCommandTests.cs`](../tests/GanttCreator.AddIn.Tests/RefreshSheetCommandTests.cs:416). Stale generation drops at [`RefreshSheetCommandTests.cs`](../tests/GanttCreator.AddIn.Tests/RefreshSheetCommandTests.cs:301). Both directions are asserted.
Note: with no locator, only the generation proof applies at [`RefreshSheetCommand.cs`](../src/GanttCreator.AddIn/RefreshSheetCommand.cs:419). This matches the improved code in D1 above. Risk (d) above already judged this not a defect. Production sets the locator.

### 2. D2 extraction and CR07b test (VERIFIED-WITH-DEFECTS)

Where: [`CreateOriginBoundPersistFolder()`](../src/GanttCreator.AddIn/ExportPngCommand.cs:397), live wiring at [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:450).
What happens: the delegate checks generation equality first. It then checks active-chart identity. It traces the skip and writes nothing on failure. It persists only on proof. The body is synchronous. There is no async gap.
Proof: inference. The parent of `5ed8f630` is `06c73b2f`. That parent had no CR04 proof at all. The pre-extraction staged version is not in git history. Equivalence is therefore judged against the semantics recorded in D2 above. Order, trace text `persist skipped reason=workbook-changed`, and persist-only-on-proof all match. New null guards at [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:405) are unreachable from the live wiring at [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs:450).
Tests: the CR07b fact at [`ExportPngChunkedTests.cs`](../tests/GanttCreator.AddIn.Tests/ExportPngChunkedTests.cs:430) drives the switch through the production factory probes at [`ExportPngChunkedTests.cs`](../tests/GanttCreator.AddIn.Tests/ExportPngChunkedTests.cs:442). The `switched` flag is now read by those probes. Persist is skipped. The committed write stands. The positive control is at [`ExportPngChunkedTests.cs`](../tests/GanttCreator.AddIn.Tests/ExportPngChunkedTests.cs:479), not line 470 as claimed. Line 470 is an assert inside the CR07b fact.
Defect (non-blocking): the live COM probes themselves ([`ResolveActiveChart()`](../src/GanttCreator.AddIn/RefreshSheetCommand.cs:454) wiring) remain host-free only through injected lambdas. The controlled-queue live case stays owed. [`STATUS.md`](../docs/STATUS.md:1) states this correctly.

### 3. CR11 constants test (VERIFIED)

Where: [`CrossRendererFidelityTests.cs`](../tests/GanttCreator.Core.Tests/Scene/CrossRendererFidelityTests.cs:20) and [`CrossRendererFidelityTests.cs`](../tests/GanttCreator.Core.Tests/Scene/CrossRendererFidelityTests.cs:34).
What happens: the fact asserts [`PowerPointPasteExpectation.TolerancePt`](../src/GanttCreator.Core/Export/PowerPointPasteExpectation.cs:32) defaults to [`GeometryMatchTolerancePt`](../src/GanttCreator.Core/Scene/HostOwnedGeometry.cs:56). It asserts both tolerances are finite and positive. It asserts host-resize is wider. The second fact asserts beyond-tolerance geometry fails the comparison helper.
Proof: fact. [`WithinTolerance()`](../tests/GanttCreator.Core.Tests/Scene/CrossRendererFidelityTests.cs:121) is a test-local helper, at line 121 not 118 as claimed. [`PowerPointPasteValidator.Validate()`](../src/GanttCreator.Core/Export/PowerPointPasteValidator.cs:122) has an empty diff in `5ed8f630`. This matches ARCHITECTURE §3.2 and §3.4. Production stays structural. The rejection proven is the test-side helper rejection. It is not a production-validator rejection. [`STATUS.md`](../docs/STATUS.md:1) words this correctly.

### 4. ADR-0088 (VERIFIED)

Where: [`0088-workbook-session-boundary.md`](../docs/adr/0088-workbook-session-boundary.md:3).
What happens: status is Draft pending owner acceptance. Decision points 1 to 4 match §1.7 at [`GanttCreator_Remediation_Work_Plan-ARCHITECTURE.md`](GanttCreator_Remediation_Work_Plan-ARCHITECTURE.md:102). Context, consequences, and rejected alternatives also match §1.7.
Proof: fact. Directory listing shows `0087` as the prior maximum and `0088` as the new file. The index row is at [`DECISIONS.md`](../docs/DECISIONS.md:80). No acceptance is claimed.

### 5. [`STATUS.md`](../docs/STATUS.md:1) entry (VERIFIED)

Where: [`STATUS.md`](../docs/STATUS.md:1).
What happens: the entry names D1, D2, and the CR11 strengthening. It records targeted 32/32 and 3/3. It records [`verify-quick.ps1`](../scripts/verify-quick.ps1) PASS. It lists CR02-live, CR04-live, CR08-live (waived), and CR11-live as owed. It states [`verify-office.ps1`](../scripts/verify-office.ps1) was not run.
Proof: fact for the text. The targeted counts were re-observed by this verifier (see Gates). The [`verify-quick.ps1`](../scripts/verify-quick.ps1) counts were not re-observed. The entry does not mention [`verify.ps1`](../scripts/verify.ps1) or the mutation gate. Those implementer claims are therefore unverified here, not contradicted.

### 6. Two-commit grouping (VERIFIED-WITH-DEFECTS, non-blocking)

Where: commit `5ed8f630` (23 files, CR01–CR11 plus D1/D2) and commit `46de106f` (5 docs files).
What happens: [`AGENTS.md`](../AGENTS.md) requires one concern per commit. CR01–CR11 is more than one concern. The commit body states finer splits were not attempted. It cites interleaved hunks and non-compiling intermediate trees.
Why it matters: a reader cannot review or revert one CR alone. Bisect lands the whole remediation at once.
Proof: fact. The justification is plausible for the shared files ([`GanttRefreshScheduler.cs`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs), [`RibbonStateService.State.cs`](../src/GanttCreator.AddIn/RibbonStateService.State.cs)). It is weaker for single-CR files. The docs split in `46de106f` is clean.
Adjudication: acceptable for closure. Not acceptable as a pattern. Rewriting history would break the no-amend rule in [`AGENTS.md`](../AGENTS.md) without owner instruction. Payback: split future slices before hunks interleave. Behaviour change: none.

### Commit hygiene

- Messages are Conventional: `fix:` and `docs:`. Checklist trailers are present: `B, G, H, I, K` on `5ed8f630`; `G, I` on `46de106f`.
- `git log --oneline -3` shows `46de106f`, `5ed8f630`, `06c73b2f`. No extra commits.
- `git status --short` was empty at inspection and after targeted tests. The clean-tree claim is true.
- `git diff HEAD --check` was clean.
- `commit-msg2.tmp.txt` is not in the repo root. It is not tracked. It is not listed as untracked. No temp file is in either commit.
- No unrelated files were found in the two commits. File lists match the claims (23 and 5).

### Live items

- CR02-live, CR04-live, CR08-live (waived), and CR11-live remain owed. [`STATUS.md`](../docs/STATUS.md:1) and commit `46de106f` both say so.
- No live result is claimed in either commit body, [`STATUS.md`](../docs/STATUS.md:1), or [`0088-workbook-session-boundary.md`](../docs/adr/0088-workbook-session-boundary.md:1). CR08 and CR11 are labelled host-free slices. CR02 is labelled verification only.

### Gates run by this verifier

- AddIn targeted ([`RefreshSheetCommandTests`](../tests/GanttCreator.AddIn.Tests/RefreshSheetCommandTests.cs), [`ExportPngChunkedTests`](../tests/GanttCreator.AddIn.Tests/ExportPngChunkedTests.cs)): observed 32 passed, 0 failed.
- Core targeted ([`CrossRendererFidelityTests`](../tests/GanttCreator.Core.Tests/Scene/CrossRendererFidelityTests.cs)): observed 3 passed, 0 failed.
- [`verify-quick.ps1`](../scripts/verify-quick.ps1): not re-run. [`verify.ps1`](../scripts/verify.ps1): not re-run. Mutation gate: not re-run. Reason: targeted results match the claims. Per instructions, full gates are re-run only on contradiction.
- [`verify-office.ps1`](../scripts/verify-office.ps1): `Not run`. No live host was used.

QUESTIONS
- None blocking. Default if silent: owner acceptance of ADR-0088 stays pending. Live items stay owed.

NEXT: owner accepts or rejects ADR-0088. Human host runs the four live items. Code mode splits future slices before hunks interleave.
