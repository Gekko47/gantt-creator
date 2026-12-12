# GanttCreator remediation — binding architecture decisions (NEEDS-ARCHITECT)

- Date: 2026-12-12
- Scope: exactly the three NEEDS-ARCHITECT decisions from [`GanttCreator_Remediation_Work_Plan-REVIEW.md`](GanttCreator_Remediation_Work_Plan-REVIEW.md) `## Validation (second pass)`. No production code, no tests, no ADR files created by this document.
- Inputs read in full: [`GanttCreator_Remediation_Work_Plan.md`](GanttCreator_Remediation_Work_Plan.md), [`GanttCreator_Remediation_Work_Plan-REVIEW.md`](GanttCreator_Remediation_Work_Plan-REVIEW.md), [`AGENTS.md`](../AGENTS.md), [`docs/02-ARCHITECTURE.md`](../docs/02-ARCHITECTURE.md), [`docs/REPO-MAP.md`](../docs/REPO-MAP.md), [`docs/adr/0078-multi-chart-sheets.md`](../docs/adr/0078-multi-chart-sheets.md), [`docs/work-items/R11.3-multi-chart-sheets.md`](../docs/work-items/R11.3-multi-chart-sheets.md), [`docs/work-items/R9.1-cancellation-deadline.md`](../docs/work-items/R9.1-cancellation-deadline.md), [`docs/evidence/R9.1-cancellation-live.md`](../docs/evidence/R9.1-cancellation-live.md), [`docs/SUPPORTED-OFFICE-MATRIX.md`](../docs/SUPPORTED-OFFICE-MATRIX.md), [`docs/07-GANTT-ENTITY-GUIDE.md`](../docs/07-GANTT-ENTITY-GUIDE.md) (equivalence section).
- Skills: `gantt-creator-contract` (already loaded per task), [`docs/00-PONYTAIL.md`](../docs/00-PONYTAIL.md) read directly (the `00-ponytail` skill name is not registered in this session; canonical doc applied), [`02-architecture`](../.roo/skills/02-architecture/SKILL.md), [`06-llm-protocol`](../.roo/skills/06-llm-protocol/SKILL.md), [`07-entity-guide`](../.roo/skills/07-entity-guide/SKILL.md).
- Gates: `Not run` — no code changed; no test or gate result is claimed.

## Summary table

| Item | Decision (one line) | ADR needed | Unblocked code-ready slice |
|---|---|---|---|
| CR01 + CR04 + CR05b | Ratify invalidate-on-workbook-switch, extended with a publish-time generation proof; no retained per-workbook entries, no persisted session key | **Y — `ADR-DRAFT` in §1.7** | CR01 (chart-keyed accepted facts), CR04 (origin-bound PNG preference write), CR05b (inactive-workbook disposition); CR07b may then assume the CR04 proof |
| CR08 | The 2026-12-11 owner waiver stands, narrowly scoped; it is not live-cancel evidence and does not cover post-`8d1a00e0` behaviour claims | N | Host-free late-cancel/repaint tests only; live cancel remains waived/`Not run` until the owner schedules a human-host run meeting §2.4 |
| CR11 | Test-only per-shape tolerances reusing existing constants; live comparison on the sole `supported` matrix row only; production paste validator stays structural | N (entity-guide amendment in the code slice, not an ADR) | Four-output acceptance coverage built on the existing fixtures/integration tests inventoried in §3.1 |

CODE-READY items are not redesigned here: CR06 → CR03 → CR05a → CR07a → CR09 verification slice (per the validated queue). Constraints this document places on them are noted in §1.6 and §4 only.

---

## 1. CR01 + CR04 + CR05b — workbook-session identity and publish-time proof

### 1.1 Facts established from current code

- [`GanttChartRef`](../src/GanttCreator.Core/GanttChartRef.cs:20) carries only chart id, sheet name, table name — no workbook member. [`ShapeDeltaCache`](../src/GanttCreator.Office/ShapeDeltaCache.cs:23) keys buckets by [`GanttChartId`](../src/GanttCreator.Core/GanttChartId.cs) only.
- The persisted [`WorkbookId`](../src/GanttCreator.Core/GanttCatalogues.cs:117) (`ConfigWorkbookIdKey`) is written into `tblGanttConfig` and therefore copied verbatim into a copied workbook; it cannot separate two open copies.
- Workbook-switch invalidation already exists: [`OnWorkbookActivated()`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2357) and [`OnWorkbookStateChanged()`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2389) call [`CancelPendingRefresh()`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2359), [`ResetDeltaCache()`](../src/GanttCreator.AddIn/RefreshSheetCommand.cs:166), and clear [`ChartRenderCurrent`](../src/GanttCreator.AddIn/RibbonStateService.cs:100), the scene-id set, warnings, validation issues, and timestamp.
- The gap is publish-time: [`FinishRefresh()`](../src/GanttCreator.AddIn/RefreshSheetCommand.cs:391) publishes via [`MarkChartRenderCurrent()`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:1279) and [`SetCurrentScenePrimitiveIds()`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:1294) with no chart argument and no check that the workbook/chart the pass started for is still the active one. A deferred pass completing after a switch can therefore republish foreign facts after the switch cleared them.
- [`ExportPngCommand.RunForExcel()`](../src/GanttCreator.AddIn/ExportPngCommand.cs:390) captures the origin chart but passes the shared [`PersistPngExportFolder`](../src/GanttCreator.AddIn/ExportPngCommand.cs:422) delegate; [`ExcelConfigCatalogueWriter.WriteSettings()`](../src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:399) resolves [`ActiveWorkbook`](../src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:409) at write time.
- [`TypeChangeHealCommand.RunForExcel()`](../src/GanttCreator.AddIn/TypeChangeHealCommand.cs:37) resolves the active chart at [`TypeChangeHealCommand.cs:52`](../src/GanttCreator.AddIn/TypeChangeHealCommand.cs:52) instead of receiving the scheduler's captured chart; the scheduler invokes [`_typeHeal`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:586) with no chart while the render path passes the captured chart and checks [`ChartStillExists()`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:615).
- [`GanttRefreshScheduler`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:95) holds a single [`_pendingChart`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:95) slot (CR05a replaces it; not redesigned here).

### 1.2 Options considered

| Option | Verdict | Reason |
|---|---|---|
| A. Retain per-workbook accepted-fact entries keyed by a new session identity | **Rejected** | Excel exposes no reliable session key: persisted [`WorkbookId`](../src/GanttCreator.Core/GanttCatalogues.cs:117) collides in copies; workbook `Name`/`FullName` collide for unsaved duplicates and change on rename/`SaveAs`; retaining a COM `Workbook` proxy as a dictionary key fights the one-ownership-helper release discipline and leaks RCWs. Retention also resurrects stale facts for a workbook edited in the meantime, and needs close/teardown eviction rules for every entry. Largest diff, most new state — fails the [`00-ponytail`](../docs/00-PONYTAIL.md) ladder when a smaller correct option exists. |
| B. Ratify invalidate-on-switch (already in code) and add a publish-time proof based on a workbook-activation generation | **Accepted** | Reuses the existing reset points at [`RibbonStateService.State.cs:2359`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2359) / [`RibbonStateService.State.cs:2391`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2391); no persisted schema change; no new key source to invent; conservative failure mode (skip/refuse) matches the plan's safe fallback. |
| C. Add a workbook member to [`GanttChartRef`](../src/GanttCreator.Core/GanttChartRef.cs:20) in Core | **Rejected** | [`GanttChartRef`](../src/GanttCreator.Core/GanttChartRef.cs:20) is the persisted, Office-free chart identity (ADR-0078 D1/D2/D4). A session-ephemeral workbook member would conflate persisted identity with session identity, force the locator to mint session values, and break every existing constructor/test for no behavioural gain. Core must stay Office-free ([`AGENTS.md`](../AGENTS.md) invariant). |
| D. Key accepted facts by persisted [`WorkbookId`](../src/GanttCreator.Core/GanttCatalogues.cs:117) + [`GanttChartId`](../src/GanttCreator.Core/GanttChartId.cs) | **Rejected** | Fact: the persisted id is copied with the workbook, so two open copies share the key — exactly the collision CR01/CR04 must exclude. |

### 1.3 Decision

**Identity model.** There is no new persisted identity and no retained per-workbook store. The workbook-session boundary is an in-memory, monotonically increasing **workbook-activation generation** owned by the AddIn layer (the composition that already owns [`OnWorkbookActivated()`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2357) / [`OnWorkbookStateChanged()`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2389)).

- The generation increments on every workbook activation, workbook-state change, workbook close path already routed through those handlers, and add-in teardown. It never decrements and is never persisted.
- Deferred work (scheduler burst, refresh postlude, PNG completion) captures `(generation, GanttChartRef)` at origin time. [`GanttChartRef`](../src/GanttCreator.Core/GanttChartRef.cs:20) is unchanged.
- **Publish-time proof** = generation unchanged **and** the captured chart still exists in the active workbook, checked on Excel's STA at the moment of publication via the existing identity-based existence check ([`ChartStillExists()`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:615) semantics: same [`GanttChartId`](../src/GanttCreator.Core/GanttChartId.cs), not same sheet name). Sheet rename passes (identity is stable, ADR-0078 D2); workbook rename/`SaveAs` passes (same open workbook instance, generation unchanged); switching away and back fails (generation changed twice) — deliberately conservative.
- Proof points, in order: (1) scheduler macro entry, before Type heal; (2) before render; (3) at [`FinishRefresh()`](../src/GanttCreator.AddIn/RefreshSheetCommand.cs:391) publication; (4) at PNG preference persistence. There must be **no asynchronous gap** between proof (4) and the write: proof and write happen in the same STA turn, so [`ActiveWorkbook`](../src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:409) resolution inside [`WriteSettings()`](../src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:399) is then provably the origin workbook. Code mode may instead add a target-aware writer overload; either shape is acceptable provided the no-gap rule holds. Retaining a COM workbook proxy across the deferred gap is forbidden.
- [`ShapeDeltaCache`](../src/GanttCreator.Office/ShapeDeltaCache.cs:23) keeps its chart-id buckets; its workbook boundary remains the existing [`ResetDeltaCache()`](../src/GanttCreator.AddIn/RefreshSheetCommand.cs:166) on workbook change, now backed by the generation proof preventing a stale commit after the reset. No second cache is created (CR10 residue rule).

**Where it lives.** Generation and proof live in AddIn (session/UI composition). Office adapters receive an explicit [`GanttChartRef`](../src/GanttCreator.Core/GanttChartRef.cs:20) as today and gain no session state. Core gains nothing. This preserves the dependency graph in [`docs/REPO-MAP.md`](../docs/REPO-MAP.md): AddIn → Core/Office/Raster; Office → Core; Core → none.

**Failure/refusal semantics.**

- Proof failure at (1)/(2): drop the burst with the existing typed trace pattern (`reason=chart-deleted` / new `reason=workbook-changed`); no Type heal, no render, no retargeting to the active chart. This is the CR05b disposition for inactive-workbook work: **never complete render or Type-normalisation for an inactive workbook**. The edit remains in the table; the ribbon snapshot (a projection of the table, owner ruling 2026-11-27) republishes on activation, and the next chart-affecting edit or explicit Refresh re-renders. Workbook-change cancellation at [`RibbonStateService.State.cs:2359`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2359) and [`RibbonStateService.State.cs:2391`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2391) stays in force (CR05a keeps it); only sheet-activation cancellation is removed by CR05a.
- Proof failure at (3): treat the pass as refused for publication purposes — do not set render-current, scene ids, warnings, or timestamp for the now-active chart; the sheet-fact republication still occurs per the owner ruling. A refused pass never replaces the target chart's last accepted scene.
- Proof failure at (4) (CR04): skip the preference write entirely — neither the persisted workbook row nor the shared session preference is updated — emit a typed diagnostic, and preserve the export's own success when the file/clipboard delivery already committed. Never fall back to the active or first workbook; never activate a workbook to write preferences.
- [`TypeChangeHealCommand.RunForExcel()`](../src/GanttCreator.AddIn/TypeChangeHealCommand.cs:37) must receive the captured chart (and generation) from the scheduler instead of resolving the active chart at [`TypeChangeHealCommand.cs:52`](../src/GanttCreator.AddIn/TypeChangeHealCommand.cs:52); the active-chart resolution is deleted from that path, not supplemented. (The scheduler-side plumbing is CR05a; the proof obligation at (1) is this decision's.)

**CR01 shape under this decision.** Accepted facts (render-current, scene ids, warnings, validation issues, timestamp) become chart-keyed within the current generation: lookup takes the resolved chart, publication takes the pass's chart (never the active chart at postlude time), and absence (never rendered / invalidated) is distinct from a successfully rendered empty scene. [`ShapeDeltaCache.SnapshotFor()`](../src/GanttCreator.Office/ShapeDeltaCache.cs:51) / [`CommitFor()`](../src/GanttCreator.Office/ShapeDeltaCache.cs:66) remain the accepted-scene authority; the ribbon facts mirror that authority per chart rather than duplicating a cache. Success-only semantics are unchanged; no dirty-state semantics are introduced (that would need separate owner approval per the plan).

**Migration/back-compat.** None. No schema change, no [`WorkbookId`](../src/GanttCreator.Core/GanttCatalogues.cs:117) change, no workbook rewrite on open. Existing workbooks, copied workbooks, and the default-chart bucket behave as today within a single workbook session.

**What CR07b may assume once CR04 lands.** Origin-workbook closure or switch during a chunked PNG export is dispositioned solely by the generation proof at (4): preference persistence is skipped, a committed file result stands, an uncommitted operation terminates through CR07a's single terminal outcome with the guard released, and no callback writes to a successor workbook. CR07b needs no identity mechanism of its own.

### 1.4 Rationale tied to invariants

- One-or-more chart sheets plus one VeryHidden config sheet ([`AGENTS.md`](../AGENTS.md), ADR-0078): unchanged; no helper sheet, no schedule data moved.
- Core Office-free: generation lives in AddIn; [`GanttChartRef`](../src/GanttCreator.Core/GanttChartRef.cs:20) untouched.
- Scene-first / strict ownership proof: a missing or foreign accepted scene defers proof (Fix) rather than authorising mutation — preserved.
- Navigation never renders; explicit Refresh never suspended: preserved. CR05b completes nothing for an inactive workbook, so no render is caused by navigation or by a workbook switch.
- Ribbon snapshot is a projection of the table; render facts success-only: preserved at proof point (3).

### 1.5 Affected files/layers (names only)

- AddIn: [`RibbonStateService.cs`](../src/GanttCreator.AddIn/RibbonStateService.cs), [`RibbonStateService.State.cs`](../src/GanttCreator.AddIn/RibbonStateService.State.cs), [`RefreshSheetCommand.cs`](../src/GanttCreator.AddIn/RefreshSheetCommand.cs), [`GanttRefreshScheduler.cs`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs), [`TypeChangeHealCommand.cs`](../src/GanttCreator.AddIn/TypeChangeHealCommand.cs), [`ExportPngCommand.cs`](../src/GanttCreator.AddIn/ExportPngCommand.cs), [`RepairConfigCommand.cs`](../src/GanttCreator.AddIn/RepairConfigCommand.cs) (consumer of chart-keyed scene ids).
- Office: [`ShapeDeltaCache.cs`](../src/GanttCreator.Office/ShapeDeltaCache.cs) (no key change; commit gating only), [`ExcelConfigCatalogueWriter.cs`](../src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs) (only if code mode chooses the target-aware overload).
- Core: none.
- Docs in the code slice: [`docs/work-items/R11.3-multi-chart-sheets.md`](../docs/work-items/R11.3-multi-chart-sheets.md) implementation record; [`docs/STATUS.md`](../docs/STATUS.md) per protocol.

### 1.6 Acceptance tests code mode must add

- Render A; switch to unrendered B: B exposes no A warnings/validation/timestamp/scene-ids/render-current; Fix on B defers; PNG on B takes its own preflight path.
- Deferred pass for A completes while B is active (generation changed): A receives nothing publishable into B's facts; B's displayed state stays B's; trace names the drop reason.
- Two open copies with identical persisted ids: no cross-workbook lookup, commit, or preference write in either direction.
- Switch A → B → A during a deferred burst: proof fails (generation changed); work is dropped, not retargeted; explicit Refresh on A afterwards renders correctly.
- Sheet rename and workbook rename/`SaveAs` with unchanged generation: proof passes; chart identity (not name) governs.
- Chart deleted / workbook closed / add-in disposed before callback: no stale COM call, no fallback target.
- CR04: controlled macro queue — begin file export from A, activate B before completion: B's config and session preferences unchanged; A-to-A export still persists the folder; failed/cancelled file output records no success preference; valid output file remains success when persistence is skipped.
- CR05b/Type heal: Type edit on A, workbook switch before debounce: only the drop trace fires; no heal write lands in B; same-workbook navigation case is CR05a's test, not this one's.
- Positive tests for every new validator/refusal introduced (generation-proof refusal, publish refusal): each constructs the bad input (stale generation / missing chart) and asserts the refusal path, in the same diff, per [`AGENTS.md`](../AGENTS.md).

### 1.7 `ADR-DRAFT` (required; text drafted here, file NOT created)

> **ADR-DRAFT — Workbook-session boundary for accepted render facts and deferred work**
> Status: Draft (pending owner acceptance; drafted 2026-12-12 by architect decision for CR01+CR04+CR05b)
> Extends: ADR-0078 D7 (session state keyed by chart), D10 (refresh captures chart at event time).
>
> **Context.** Accepted render facts, the shape-delta cache, deferred PNG preference writes, and pending refresh/Type-heal work all cross asynchronous gaps (debounce timer, macro queue, chunked export) during which the active workbook can change. The persisted `WorkbookId` is copied with a workbook and cannot separate two open copies; Excel exposes no session key.
>
> **Decision.** (1) The workbook-session boundary is an in-memory workbook-activation generation owned by the AddIn layer, incremented on workbook activation/state-change/close/teardown and never persisted. (2) Deferred work captures `(generation, GanttChartRef)`; publication requires generation unchanged and the captured chart still existing (by `GanttChartId`) in the active workbook, proven on the STA with no asynchronous gap before any write. (3) Proof failure drops or refuses the work with a typed trace; it never retargets to the active workbook/chart and never completes render or Type-normalisation for an inactive workbook. (4) `GanttChartRef` and Core are unchanged; `ShapeDeltaCache` keeps chart-id buckets reset on workbook change.
>
> **Consequences.** Switching away and back invalidates in-flight deferred work even when returning to the origin workbook; the user re-runs Refresh. No schema migration. CR07b inherits this disposition for origin-workbook closure during PNG export.
>
> **Alternatives rejected.** Retained per-workbook entries keyed by a session identity (no reliable key source; stale resurrection; RCW lifetime); persisted `WorkbookId` as session key (collides in copies); workbook `Name`/`FullName` as key (unsaved collisions, rename instability); workbook member on `GanttChartRef` (conflates persisted with ephemeral identity, burdens Core).

### 1.8 Risks / unknowns

- Unknown (live): whether Excel permits a workbook switch mid-export on the macro queue at all (review ledger item 9). The controlled-queue test proves the code path either way; the live interleaving stays owed to [`verify-office.ps1`](../scripts/verify-office.ps1).
- Risk: generation increments on workbook-state events that fire spuriously could drop legitimate same-workbook work. Mitigation is the acceptance test for rename/`SaveAs` and the existing handler set; code mode must not add new increment points beyond §1.3 without amending this decision.
- Sequencing: CR01, CR04, CR05b unblocked together by this decision. CR05a does not wait for it. CR07b waits behind CR04 only.

---

## 2. CR08 — waiver vs criterion for live cancellation

### 2.1 Facts

- [`docs/evidence/R9.1-cancellation-live.md:18`](../docs/evidence/R9.1-cancellation-live.md:18): owner acceptance 2026-12-11 waives the live-cancel observations (work-item fields 2–6 and every unexercised cancellation path) and states explicitly: “No Cancel invocation, cancellation outcome or cancel duration is claimed by this acceptance; it is a waiver, not evidence.”
- The recorded live runs ([`R9.1-cancellation-live.md:44`](../docs/evidence/R9.1-cancellation-live.md:44)): 600 rows / 1,233 shapes, 2,077 × 45,027 px, ≈6.6 s; the owner saw the progress window load but it closed too quickly to interact with; no cancel was performed.
- [`docs/work-items/R9.1-cancellation-deadline.md`](../docs/work-items/R9.1-cancellation-deadline.md) requires a live Excel-UI cancel with six recorded observations (fields 1–6) and defines cancellation as cooperative checkpoints only — the Skia encode cannot be interrupted ([`R9.1-cancellation-deadline.md:34`](../docs/work-items/R9.1-cancellation-deadline.md:34)).
- Commit `8d1a00e0` landed after the plan baseline (per the validated review): it forces progress-dialog repaints, names the stage, and honours a cancel pressed during encode before clipboard delivery. The blank-dialog half of F10 is fixed in code; no live run of the new behaviour is recorded. This architect session did not re-observe that commit's diff beyond the review's evidence.

### 2.2 Options considered

| Option | Verdict | Reason |
|---|---|---|
| A. Waiver stands as-is; CR08 closed with no further work | **Rejected** | The waiver predates `8d1a00e0`. It waives observations of the old behaviour; it cannot silently extend to cover the new repaint/late-cancel code paths, which are exactly what CR08 asks about. |
| B. Waiver rescinded; live cancel becomes a release blocker now | **Rejected** | Contradicts the owner's recorded 2026-12-11 ruling without new owner input. An architect decision does not override an owner waiver. |
| C. Waiver stands within its recorded scope; post-`8d1a00e0` behaviour is covered host-free now and live only under the exact evidence in §2.4 if the owner ever claims it | **Accepted** | Honours the waiver's text, keeps “waiver ≠ evidence” intact, and gives code mode a decidable target. |

### 2.3 Decision

**The criterion stands as written in [`R9.1-cancellation-deadline.md`](../docs/work-items/R9.1-cancellation-deadline.md); the live-observation part is waived, narrowly.** Specifically:

- **Scope of waiver:** the six live observations and unexercised-path table in [`R9.1-cancellation-live.md`](../docs/evidence/R9.1-cancellation-live.md:18) for the recorded host/scene/commit. R9.1 remains closed on that basis. No live-cancel, responsiveness, or cancel-duration claim may be made from that record, then or now.
- **Not waived:** host-free cancellation/deadline correctness (already the R9.1 test suite's job), and any future claim that the `8d1a00e0` repaint/late-cancel behaviour works live. Those paths are new code with no live evidence; the waiver does not reach them.
- **No numeric responsiveness threshold is invented here.** R9.1 defines a 5-minute cooperative deadline budget, not a responsiveness bound, and a primitive count is not a time bound. If the owner wants a numeric criterion (e.g. maximum time from Cancel click to terminal outcome at a named checkpoint), that is an owner decision to record in the R9.1 work item; code mode must not tune chunk size or thresholds to meet an invented number.
- **Expiry/conditions:** the waiver is revisited if (a) the owner wishes to claim live cancellation works, (b) the progress-form/encode path changes materially again, or (c) R9.1 is reopened for any reason. Until then CR08's live part is `Not run — waived per R9.1 evidence`, stated exactly that way in handoffs.

### 2.4 Exact evidence/test that would satisfy the criterion (if ever claimed live)

A new human-host record appended to (not replacing) [`docs/evidence/R9.1-cancellation-live.md`](../docs/evidence/R9.1-cancellation-live.md) containing all six R9.1 fields: (1) Excel/Windows build, x64; (2) composition size, primitive count, render time before cancel — from a scene large/slow enough that the progress form remains interactive long enough for a deliberate click (a ≈6.6 s export that finishes before interaction is not cancellation evidence, per the plan); (3) exact key/mouse sequence used to press Cancel; (4) time-to-cancel response observed in the UI; (5) post-cancel assertions — no file created/replaced, no temp residue (or CR07 cleanup refusal recorded), clipboard unchanged, no owned shape/cell changed, form closed, operation guard released, subsequent export succeeds; (6) a second cancel at a different named checkpoint (render vs encode), with the checkpoint named in the technical record. If the operation commits before the cancel is processed, the truthful outcome is success, recorded as such — never a claimed cancellation. Host-free tests must additionally cover: cancel during encode honoured before delivery (the `8d1a00e0` path), stage naming/repaint seam, and cancellation precedence at every checkpoint including just before delivery.

### 2.5 Affected files/layers; acceptance tests; risks

- Layers: AddIn/Raster tests only for the code-ready slice ([`ExportPngChunkedTests`](../tests/GanttCreator.AddIn.Tests/ExportPngChunkedTests.cs), [`PngEncodeCancellationTests`](../tests/GanttCreator.Raster.Tests/PngEncodeCancellationTests.cs)); docs: R9.1 work item/evidence annotation in the code slice. No production change is authorised by this decision.
- Positive tests: any new refusal/checkpoint behaviour added by the slice ships its bad-input test in the same diff.
- Risk/unknown: whether a supported-host scene can be made slow enough for a deliberate live Cancel click is unknown; that is precisely why the live part stays waived rather than blocking. Sequencing: CR08 host-free slice may proceed after CR07a; the live part unblocks nothing and blocks nothing.

---

## 3. CR11 — per-shape tolerances and host matrix

### 3.1 Inventory confirmation (what actually exists)

Confirmed in current tree (searched `tests/` for equivalence/fidelity/four-output terms; listed [`tests/GanttCreator.Office.IntegrationTests/`](../tests/GanttCreator.Office.IntegrationTests/)):

- **Host-free scene/raster equivalence:** [`EquivalenceThinSliceTests`](../tests/GanttCreator.Core.Tests/Scene/EquivalenceThinSliceTests.cs:34), [`RepresentativeAcceptanceFixtureTests`](../tests/GanttCreator.Core.Tests/Scene/RepresentativeAcceptanceFixtureTests.cs:26), [`SceneProfileEquivalenceTests`](../tests/GanttCreator.Core.Tests/Scene/SceneProfileEquivalenceTests.cs:29), [`GoldenRasterRepresentativeTests`](../tests/GanttCreator.Raster.Tests/GoldenRasterRepresentativeTests.cs:53) (`Category=FontProbe`), and the 13-row field catalogue in [`EquivalenceFields`](../tests/GanttCreator.Core.Tests/Scene/EquivalenceFields.cs:24) guarded against [`docs/07-GANTT-ENTITY-GUIDE.md`](../docs/07-GANTT-ENTITY-GUIDE.md) by [`EntityGuideDriftGuardTests`](../tests/GanttCreator.Core.Tests/Scene/EntityGuideDriftGuardTests.cs:4).
- **Live single-output integration:** [`CopyEditableIntegrationTests`](../tests/GanttCreator.Office.IntegrationTests/CopyEditableIntegrationTests.cs:40), [`PowerPointPasteSpecialIntegrationTests`](../tests/GanttCreator.Office.IntegrationTests/PowerPointPasteSpecialIntegrationTests.cs:36), [`SendToPowerPointIntegrationTests`](../tests/GanttCreator.Office.IntegrationTests/SendToPowerPointIntegrationTests.cs:29), [`FullSceneStagingIntegrationTests`](../tests/GanttCreator.Office.IntegrationTests/FullSceneStagingIntegrationTests.cs), [`StagedGroupingIntegrationTests`](../tests/GanttCreator.Office.IntegrationTests/StagedGroupingIntegrationTests.cs), plus per-renderer render tests ([`ShapeRenderIntegrationTests`](../tests/GanttCreator.Office.IntegrationTests/ShapeRenderIntegrationTests.cs), [`TextRenderIntegrationTests`](../tests/GanttCreator.Office.IntegrationTests/TextRenderIntegrationTests.cs), [`StyleRenderIntegrationTests`](../tests/GanttCreator.Office.IntegrationTests/StyleRenderIntegrationTests.cs), [`PolygonRenderIntegrationTests`](../tests/GanttCreator.Office.IntegrationTests/PolygonRenderIntegrationTests.cs)).
- **No four-output comparison from one fixture exists** under any searched name (zero hits for four-output/cross-renderer/fidelity-comparison terms). The review's ledger item 7 inference is upgraded to: not found in the searched inventory; a test outside those names cannot be excluded, but none of the listed integration classes performs the four-way comparison.
- **Production validator is structural only:** [`PowerPointPasteValidator.Validate()`](../src/GanttCreator.Core/Export/PowerPointPasteValidator.cs:122) checks count (`1 + N`), exactly one `msoGroup`, finite positive bounds within [`PowerPointPasteExpectation.TolerancePt`](../src/GanttCreator.Core/Export/PowerPointPasteExpectation.cs:32) (default [`GeometryMatchTolerancePt`](../src/GanttCreator.Core/Scene/HostOwnedGeometry.cs:56) = 0.01 pt). It does not compare per-shape position/fill/stroke/label/z-order.
- **Inventory contradiction with the plan, recorded:** the plan's reference fixture is assumed to exercise panel shapes and procurement hatch. Per [`docs/07-GANTT-ENTITY-GUIDE.md:850`](../docs/07-GANTT-ENTITY-GUIDE.md:850) and [`docs/07-GANTT-ENTITY-GUIDE.md:874`](../docs/07-GANTT-ENTITY-GUIDE.md:874), the committed golden contains **no panel primitives** (panel theme optional, reference build omits it) and the reference style set resolves hatch to `None` for every style. CR11 must therefore use a panel-bearing build (as [`EquivalenceThinSliceTests`](../tests/GanttCreator.Core.Tests/Scene/EquivalenceThinSliceTests.cs:34) already does via `BuildSceneWithPanel`) and must treat hatch host representation as `unknown` (guide: unresolved until the R4.6/R8.3 proof), not as a pass/fail item.

### 3.2 Decision — tolerances (test acceptance only; production validator unchanged)

All tolerances reuse existing constants; no new numeric tolerance is invented. “Exact” means string/colour-token equality or the scene-to-scene epsilon as stated.

| Family | Position/size tolerance | Appearance/text/z-order |
|---|---|---|
| Scene-to-scene (Core/Raster host-free) | `GeometryMath.Epsilon` (exact) | Exact fields per [`EquivalenceFields`](../tests/GanttCreator.Core.Tests/Scene/EquivalenceFields.cs:24) |
| Live Excel shapes, non-host-owned (bars, critical rects, labels, panel-export shapes) | [`GeometryMatchTolerancePt`](../src/GanttCreator.Core/Scene/HostOwnedGeometry.cs:56) = 0.01 pt per axis | Fill/stroke colour exact; line width within 0.01 pt; text content exact; alignment exact |
| Host-owned extents (full-height bands/delineators, full-width frame rules) | [`HostResizeTolerancePt`](../src/GanttCreator.Core/Scene/HostOwnedGeometry.cs:49) = 0.5 pt on the stretched axis only; 0.01 pt on position and the other axis | As above |
| Milestone diamond | Bounding box within 0.01 pt; vertices are derived from the box (guide: measured 0.000 EMU, no tolerance of its own) | Fill/stroke exact; non-diamond polygons remain a typed refusal, not a tolerance case |
| Critical interval | 0.01 pt position/size (top edge contractual) | Fill exact (`CriticalFill` or permitted override); no stroke expectation |
| Labels/text boxes | Bounds within 0.01 pt (host-owned rules above excepted) | Text exact; font family/size exact when pinned; the approved fallback to `LabelFontFamily` with reported substitution is an accepted, recorded difference — never silent |
| Z-order (all outputs) | — | Exact sequence equality with scene `BackToFront` order; no tolerance |
| Editable group / PowerPoint children | Group bounds: existing 0.01 pt + recorded aspect delta. Per-child: 0.01 pt relative to group origin (host-owned children: 0.5 pt stretched axis) | Child count/order exact; fill/stroke/text as above; children flattened order = staged order |
| PNG | Dimensions exact; 300 DPI `pHYs` (11811 px/m) exact | Host-free golden: exact bytes/hash (existing golden process). Live PNG vs live Excel: **no pixel comparison** — dimensions/density verified, appearance assessed against the approved composition; font rasterisation differences are accepted differences, recorded per run |

Measurement method: build the approved scene once from the reference fixture; read back (1) live Excel shapes by primitive id, (2) staged editable-group children, (3) PowerPoint paste children via the test harness's paste observation (test-side read-back, not a production-validator change), (4) decoded PNG dimensions/density plus the host-free golden hash. Record per-shape deltas and the maximum delta per family; any delta beyond tolerance is investigated as a defect candidate before any tolerance is revisited. Accepted differences (font fallback, host-owned stretch within 0.5 pt, PNG rasterisation) are listed explicitly in the evidence record.

### 3.3 Decision — host matrix

Per [`docs/SUPPORTED-OFFICE-MATRIX.md`](../docs/SUPPORTED-OFFICE-MATRIX.md), exactly one row is `supported`: `runner-primary` (Windows 11 25H2 26200, Microsoft 365 desktop 16.0.20625.20142, x64). `dev-host` and `clean-win11` are `untested` (the latter an owner-accepted release limitation, OD1); x86, Excel for the web, Excel for Mac, and non-desktop Office are `unsupported`.

- CR11 live comparison runs on `runner-primary` only. `untested` rows are listed in the evidence manifest, never run and never omitted (matrix consumer rule for R10.5).
- The matrix records no separate PowerPoint build; the run must record the actual PowerPoint version/build observed on the host and must not claim support for any other PowerPoint version.
- No tolerance in §3.2 varies by host. A mismatch on `runner-primary` is a finding, not a tolerance adjustment.

### 3.4 Affected files/layers; acceptance tests; risks

- Layers: test-side only — Core/Raster host-free tests, Office integration tests, plus the entity-guide equivalence amendment and R8.4/R7.3 work-item records in the code slice. Production [`PowerPointPasteValidator`](../src/GanttCreator.Core/Export/PowerPointPasteValidator.cs:122) is **not** broadened without a measured mismatch (plan's own constraint, endorsed here).
- Acceptance tests code mode must add: the four-output comparison over a fixture exercising expanded/collapsed hierarchy, overlapping planned/actual bars, independently dated critical rectangles, milestone geometry/labels, labelled full-height delineators, fills/strokes/z-order, visible/hidden columns including zero-visible-columns, representative text and the font-fallback case; second-chart run proving no staging residue, no extra worksheet, no source/other-chart mutation, protection restored on success and failure. Positive tests for any new test-side validator (e.g. a delta-threshold checker) in the same diff.
- Risks/unknowns: procurement hatch live representation remains `unknown` per the guide — excluded from pass/fail until proven; PowerPoint child read-back fidelity beyond bounds is unmeasured until this slice runs (that is the slice's purpose). Sequencing: CR11 is last; it depends on CR01–CR07 behaviour being stable, and unblocks nothing else.

---

## 4. Constraints on CODE-READY items (note only; no redesign)

- CR05a must keep workbook-change cancellation at [`RibbonStateService.State.cs:2359`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2359) / [`RibbonStateService.State.cs:2391`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2391) and must pass the captured chart to Type heal (§1.3 proof point 1 will later gate it).
- CR07a must not invent its own origin-workbook handling; CR07b inherits §1.3 proof point (4).
- CR03's deferred-proof remedy depends on CR01's chart-keyed accepted scene: “no accepted scene for the target chart” means absent under the current generation, per §1.3.
- CR06 and the CR09 verification slice are unconstrained by these decisions.

## 5. Conflicts found

None between [`AGENTS.md`](../AGENTS.md), [`docs/02-ARCHITECTURE.md`](../docs/02-ARCHITECTURE.md), ADR-0078, and the validated review queues. Two recorded tensions, resolved above without silent choice: (a) the plan's CR11 fixture assumption vs the guide's panel/hatch exclusions (§3.1); (b) the R9.1 waiver vs post-baseline commit `8d1a00e0` (§2.3). The stale “only explicit Refresh rebuilds” line in `.github/copilot-instructions.md` (noted in the index rule) was not relied on.

## 6. Handoff

```text
Outcome: Binding decisions for CR01+CR04+CR05b, CR08, CR11 written; no code changed.
Changed: plans/GanttCreator_Remediation_Work_Plan-ARCHITECTURE.md (new, only file)
Proof: Not run — design-only task; no command/test output claimed.
Office/manual: Not run — no live host used; CR08 live part remains waived, CR11 live runs owed to verify-office.ps1 on runner-primary.
Risk: Generation-proof may drop legitimate work if workbook-state events fire spuriously; mitigated by §1.6 rename/SaveAs tests.
Deferred: CR09 Option A confirmation and all CODE-READY implementation (CR06, CR03, CR05a, CR07a, CR09 slice) — unchanged queues.
Next: Code mode implements CR01/CR04/CR05b under §1 (ADR-DRAFT needs owner acceptance); CR08 host-free slice after CR07a; CR11 last.
```
