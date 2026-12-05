# Remove the post-paste PowerPoint scale-up — end-to-end review and change plan

VERDICT: Do not start with code. The scale-up is the approved R7.4 slide fit and one owner ruling. Record a new work item and ADR first, then remove it in four small slices.

SCOPE: the Send to PowerPoint transfer chain and every production type, test, and doc the R7.4 fit owns.
Excluded on purpose: paste validation (R7.3), residue cleanup (R7.5), PNG export (R8), Copy Editable (R6), and the Excel staging composition (R6.5).

COUNTS: 1 blocker, 3 high, 3 medium, 2 low.

TOP RISK: The "scale-up" is not a stray resize. It is the recorded R7.4 slide fit, and it also centres the group. Removing it changes the product contract, and the pasted chart will no longer fill or centre on the slide.

---

## 1. Flow, end to end

1. The ribbon runs [`SendToPowerPointCommand.RunForExcel()`](../src/GanttCreator.AddIn/SendToPowerPointCommand.cs:201). It builds one [`PowerPointTransferAdapter`](../src/GanttCreator.Office/PowerPointTransferAdapter.cs:680) and passes it as three ports: application, paste, and placement ([lines 263-265](../src/GanttCreator.AddIn/SendToPowerPointCommand.cs:263)).
2. The shared pre-flight reads, validates, measures, and resolves the export. It returns [`EditableExportPreparation`](../src/GanttCreator.AddIn/EditableExportPreflight.cs:106) carrying the zero-origin bounds and `InsetPt` ([construction at 368-376](../src/GanttCreator.AddIn/EditableExportPreflight.cs:368)).
3. The lifecycle composes the shapes, groups them, and copies them. After the verified copy it calls the transfer hook ([lines 359-373](../src/GanttCreator.AddIn/SendToPowerPointCommand.cs:359)).
4. [`TransferStagedGroup()`](../src/GanttCreator.AddIn/SendToPowerPointCommand.cs:435) resolves the target, creates a deck only when none is open, pastes, validates the paste, and then runs the placement stage.
5. The scale-up itself has three parts:
   - [`SlideFit.Fit()`](../src/GanttCreator.Core/Export/SlideFit.cs:105) computes one uniform scale that makes the group fill the slide inside the margins ([lines 141-178](../src/GanttCreator.Core/Export/SlideFit.cs:141)).
   - [`PowerPointPlacementStage.Place()`](../src/GanttCreator.Office/PowerPointPlacementStage.cs:123) reads the slide size, fits, consumes the placement once, and verifies the read-back ([Apply at 156-214](../src/GanttCreator.Office/PowerPointPlacementStage.cs:156)).
   - [`PowerPointTransferAdapter.ApplyPlacementAttempt()`](../src/GanttCreator.Office/PowerPointTransferAdapter.cs:701) writes `Left`, `Top`, `Width`, and `Height` on the pasted `msoGroup` ([lines 757-760](../src/GanttCreator.Office/PowerPointTransferAdapter.cs:757)).

So "the scale-up" is one box write on the pasted group. It resizes **and** moves the group to the centre of the slide.

---

## 2. What is removed, and what must stay

### Remove

Core:
- [`src/GanttCreator.Core/Export/SlideFit.cs`](../src/GanttCreator.Core/Export/SlideFit.cs:1) — `SlideFitRefusal`, `SlideFitOutcome`, `SlideFit`.
- [`src/GanttCreator.Core/Export/SlidePlacement.cs`](../src/GanttCreator.Core/Export/SlidePlacement.cs:1) — `SlidePlacement` and its once-latch.

Office:
- [`src/GanttCreator.Office/IPowerPointPlacementPort.cs`](../src/GanttCreator.Office/IPowerPointPlacementPort.cs:1) — the port plus `PowerPointSlideSizeFacts`, `PowerPointPlacementApplyOutcome`, `PowerPointPlacementObservation`.
- [`src/GanttCreator.Office/PowerPointPlacementStage.cs`](../src/GanttCreator.Office/PowerPointPlacementStage.cs:1) — the stage plus its refusal, delta, and result types.
- [`PowerPointTransferAdapter.ReadSlideSize()`](../src/GanttCreator.Office/PowerPointTransferAdapter.cs:602), `ReadSlideSizeAttempt` (616), `ApplyPlacement` (680), and `ApplyPlacementAttempt` (701).
- [`PowerPointTransferFailureMapper.MapPlacement()`](../src/GanttCreator.Office/PowerPointTransferFailureMapper.cs:200) and its private `HostFailure` use for the placement arm only.

AddIn:
- [`SendToPowerPointRefusal.MissingPowerPointPlacement`](../src/GanttCreator.AddIn/SendToPowerPointCommand.cs:45).
- The [`PowerPointPlacement` request member](../src/GanttCreator.AddIn/SendToPowerPointCommand.cs:151) and its null check ([335-338](../src/GanttCreator.AddIn/SendToPowerPointCommand.cs:335)).
- The third `adapter` argument in [`RunForExcel`](../src/GanttCreator.AddIn/SendToPowerPointCommand.cs:265).
- The placement step in [`TransferStagedGroup`](../src/GanttCreator.AddIn/SendToPowerPointCommand.cs:489).
- `EditableExportPreparation.InsetPt` ([106-111](../src/GanttCreator.AddIn/EditableExportPreflight.cs:106)), `ResolveInsetPt` ([419-428](../src/GanttCreator.AddIn/EditableExportPreflight.cs:419)), and `OuterPaddingToken` ([243](../src/GanttCreator.AddIn/EditableExportPreflight.cs:243)) once the only consumer is gone.

### Keep

- The paste stage, port, validator, and expectation (R7.3). The paste still validates the natural pasted envelope.
- [`PowerPointTransferAdapter.FindGroupById()`](../src/GanttCreator.Office/PowerPointTransferAdapter.cs:787). The residue delete uses it at [line 927](../src/GanttCreator.Office/PowerPointTransferAdapter.cs:927).
- The transfer-failure taxonomy. `TransferSequenceViolated` and `InvalidTransferRequest` are still used by the paste path and the construction guards.
- The residue cleanup and its truthful-message mapping (R7.5).
- The success message text. It is count-only and does not mention placement.

---

## 3. Findings, ranked by harm

| # | Severity | Where | Issue |
|---|----------|-------|-------|
| 1 | P0 | [R7.4 work item](../docs/work-items/R7.4-slide-fit-position.md:55), [roadmap](../docs/03-ROADMAP.md:469) | Removing the fit contradicts an approved work item, the recorded owner ruling D-R7.4, and reading M-7 (uncapped fill-to-frame). A new work item and ADR are required first. |
| 2 | P1 | [SendToPowerPointCommand.cs:504](../src/GanttCreator.AddIn/SendToPowerPointCommand.cs:504) | The success result is built from the placement observation. With no placement there is no `placed` box, so the command must report the validated paste envelope instead. |
| 3 | P1 | [PowerPointAdapterHygieneTests.cs:46](../tests/GanttCreator.Architecture.Tests/PowerPointAdapterHygieneTests.cs:46) | The architecture test asserts every scanned file exists ([70-80](../tests/GanttCreator.Architecture.Tests/PowerPointAdapterHygieneTests.cs:70)). Deleting the two placement files without removing these entries fails the gate. |
| 4 | P1 | [PowerPointTransferAdapter.cs:757](../src/GanttCreator.Office/PowerPointTransferAdapter.cs:757) | The step is not only a scale. It also moves the group to the slide centre. Removing it leaves the group at PowerPoint's paste origin. Confirm that is wanted. |
| 5 | P2 | [SendToPowerPointCommandTests.cs:167](../tests/GanttCreator.AddIn.Tests/SendToPowerPointCommandTests.cs:167) | This is the only test proving a post-paste failure deletes the pasted group. If it is deleted with the placement, keep one positive test that asserts `["paste", "delete"]` on a post-paste failure. |
| 6 | P2 | Test files listed in section 4 | The change touches two test files fully, five partially, and two live gates. Deleting the placement-only tests is safe; rewriting the shared ones is not optional. |
| 7 | P2 | [REPO-MAP.md:64](../docs/REPO-MAP.md:64), [PRODUCTION-FORWARD-TRACE.md:3083](../docs/PRODUCTION-FORWARD-TRACE.md:3083) | The repository map, roadmap, STATUS, decisions register, and the generated forward trace all name the R7.4 types. They will be stale otherwise. |
| 8 | P3 | [EditableExportPreflight.cs:106](../src/GanttCreator.AddIn/EditableExportPreflight.cs:106) | `InsetPt`/`ResolveInsetPt` become dead code. Copy Editable never reads `InsetPt`, so removal is local. |
| 9 | P3 | [PowerPointFixture.cs:690](../tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:690) | `SetSlideSize`, `ReadSlideSize`, and the three `ApplyRoute*` helpers are used only by the deleted gates. Remove them, or keep the size pair only if the soak still asserts slide sizes. |

### Finding 1 detail — the contract blocker

[`docs/03-ROADMAP.md`](../docs/03-ROADMAP.md:469) records R7.4 as complete. It names the D-R7.4 margin rule and reads M-7 as "the uncapped fill-to-frame of D2". The work item says the same at [lines 55-71](../docs/work-items/R7.4-slide-fit-position.md:55). `AGENTS.md` puts the current approved work item above the roadmap and the existing code, and it says to stop when a change would violate an invariant or contradict the acceptance criteria.

Removing the fit is a legitimate product change. It is not a bug fix. Record it as:

- a new work item, for example `docs/work-items/R7.8-remove-post-paste-slide-fit.md`;
- an ADR that supersedes D-R7.4 and states the new rule: "the pasted group is left at PowerPoint's paste origin and natural size";
- a roadmap row that marks R7.4 superseded, not deleted.

Do not silently edit the R7.4 work item. Add a "Superseded by" line at the top and leave the history.

### Finding 2 detail — rebuild the success result

No production code reads `StagingTransferResult.PlacedBounds` today. The only reads are the type's own definition and its `Success` helper ([StagingLifecycle.cs:107-120](../src/GanttCreator.Office/StagingLifecycle.cs:107)). The paste validator guarantees that a successful validation carries the validated facts ([PowerPointPasteValidator.cs:196-200](../src/GanttCreator.Core/Export/PowerPointPasteValidator.cs:196)), and those facts equal the staged envelope within the paste tolerance. So the smallest truthful change is to report the envelope already computed before the paste.

```csharp
// 3. Paste and validate the staged group exactly as before (R7.3).
PowerPointPasteStageResult paste = new PowerPointPasteStage(pastePort).Paste(expectation);
failure = PowerPointTransferFailureMapper.MapPasteStage(paste);
if (failure is not null)
{
    return RefusedAfterPaste(failure, paste.GroupId, pastePort, technicalRecord);
}

// 4. The pasted group stays where PowerPoint put it. R7.4's fit is removed (ADR <new>),
// so no Left/Top/Width/Height write follows the paste. The validated paste bounds equal
// the staged envelope within the paste tolerance, so the envelope is the reported box.
return StagingTransferResult.Success(group.ChildOrder.Count, envelope);
```

This deletes the whole placement block ([lines 489-504](../src/GanttCreator.AddIn/SendToPowerPointCommand.cs:489)) and adds no new validator, so there is no untested rejection path. Behaviour change: the group is no longer resized or centred.

### Finding 4 detail — decide what "remove the scale-up" means

Three readings are possible. Pick one before coding.

1. **No box write at all.** The group stays at PowerPoint's paste origin, at natural size. Smallest diff; matches "remove the scale up process".
2. **Keep the move, drop the resize.** Write `Left`/`Top` only. This still needs the slide size to centre, or a fixed top-left origin.
3. **Keep the fit but cap the scale at 1.** Never upscale, still reposition. This is not a removal; it is a new rule.

The default assumption in this plan is reading 1. Reading 2 or 3 is a different work item with its own tests.

---

## 4. Test inventory

Delete outright (they only prove the fit):

- [`tests/GanttCreator.Core.Tests/Export/SlideFitTests.cs`](../tests/GanttCreator.Core.Tests/Export/SlideFitTests.cs:1) — all of it, including the `SlidePlacement` guards and the once-latch.
- [`tests/GanttCreator.Office.ContractTests/PowerPointPlacementStageTests.cs`](../tests/GanttCreator.Office.ContractTests/PowerPointPlacementStageTests.cs:1) — all of it.
- [`tests/GanttCreator.Office.IntegrationTests/PowerPointSlideFitIntegrationTests.cs`](../tests/GanttCreator.Office.IntegrationTests/PowerPointSlideFitIntegrationTests.cs:1) — the per-size live gate.
- [`tests/GanttCreator.Office.IntegrationTests/PowerPointSlideFitRouteProbeIntegrationTests.cs`](../tests/GanttCreator.Office.IntegrationTests/PowerPointSlideFitRouteProbeIntegrationTests.cs:1) — the route probe.

Trim in shared files:

- [`tests/GanttCreator.Office.ContractTests/PowerPointTransferAdapterTests.cs:125-186`](../tests/GanttCreator.Office.ContractTests/PowerPointTransferAdapterTests.cs:125) — remove the two slide-size facts and the three placement facts. Keep the paste facts.
- [`tests/GanttCreator.Office.ContractTests/PowerPointTransferFailureMapperTests.cs:222-301`](../tests/GanttCreator.Office.ContractTests/PowerPointTransferFailureMapperTests.cs:222) — remove the placement matrix and the fit-refusal test. Remove `PlacementRefused` ([379-388](../tests/GanttCreator.Office.ContractTests/PowerPointTransferFailureMapperTests.cs:379)) if it becomes unused.
- [`tests/GanttCreator.AddIn.Tests/SendToPowerPointCommandTests.cs`](../tests/GanttCreator.AddIn.Tests/SendToPowerPointCommandTests.cs:26) — update the order list ([33-46](../tests/GanttCreator.AddIn.Tests/SendToPowerPointCommandTests.cs:33)), the port-call list ([64-67](../tests/GanttCreator.AddIn.Tests/SendToPowerPointCommandTests.cs:64)), delete `Run_cleans_up_the_pasted_group_when_placement_fails` ([167-186](../tests/GanttCreator.AddIn.Tests/SendToPowerPointCommandTests.cs:167)), the `MissingPowerPointPlacement` inline data ([327](../tests/GanttCreator.AddIn.Tests/SendToPowerPointCommandTests.cs:327)), and the `FakePowerPointPlacement` class ([675-701](../tests/GanttCreator.AddIn.Tests/SendToPowerPointCommandTests.cs:675)). Add or keep one post-paste-failure cleanup test so Finding 5 stays covered.
- [`tests/GanttCreator.AddIn.Tests/EditableExportPreflightTests.cs:200-228`](../tests/GanttCreator.AddIn.Tests/EditableExportPreflightTests.cs:200) — delete the two inset facts.
- [`tests/GanttCreator.Office.IntegrationTests/SendToPowerPointIntegrationTests.cs:174-201`](../tests/GanttCreator.Office.IntegrationTests/SendToPowerPointIntegrationTests.cs:174) — rename `PasteAndPlace` to `Paste` and drop the placement half. Update its callers.
- [`tests/GanttCreator.Office.IntegrationTests/PowerPointTransferSoakIntegrationTests.cs:301-328`](../tests/GanttCreator.Office.IntegrationTests/PowerPointTransferSoakIntegrationTests.cs:301) — same trim. Decide whether the slide-size assertions at [120-123](../tests/GanttCreator.Office.IntegrationTests/PowerPointTransferSoakIntegrationTests.cs:120) still belong.
- [`tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:690-765`](../tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:690) — remove the route helpers. Keep or remove the slide-size pair with the soak decision.

Architecture allowlists:

- [`tests/GanttCreator.Architecture.Tests/PowerPointAdapterHygieneTests.cs:46-47`](../tests/GanttCreator.Architecture.Tests/PowerPointAdapterHygieneTests.cs:46) — remove both entries. The existence test fails otherwise.
- [`tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:545-546`](../tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:545) — remove both entries from `NoDataMutationOfficeFiles` for hygiene.

Do not weaken or skip any remaining test.

---

## 5. Change plan in four slices

### Slice 1 — Governance (no production code)

1. Add the new work item under `docs/work-items/`.
2. Add the ADR that supersedes D-R7.4.
3. Mark R7.4 superseded in [`docs/03-ROADMAP.md`](../docs/03-ROADMAP.md:469) and record the new row.
4. Add the line to [`docs/STATUS.md`](../docs/STATUS.md:1).

Acceptance: the human has approved reading 1, 2, or 3 from Finding 4, and the ADR names the chosen behaviour.

### Slice 2 — Production removal

1. Delete the Core and Office types in the Remove list.
2. Cut the placement step out of [`TransferStagedGroup`](../src/GanttCreator.AddIn/SendToPowerPointCommand.cs:435) and return `Success(count, envelope)` (Finding 2).
3. Remove the placement port from the request, the DI call, and the missing-dependency guard.
4. Remove `MapPlacement`.
5. Remove `InsetPt`/`ResolveInsetPt`/`OuterPaddingToken` and the constructor argument.
6. Keep `FindGroupById`, the paste path, the residue cleanup, and the failure kinds.

Acceptance: `dotnet build` is clean; no placement type is referenced from `src/`.

### Slice 3 — Tests

1. Delete the four fit-only test files.
2. Trim the shared files in section 4.
3. Keep one test that a post-paste failure deletes the group.
4. Add one test that a successful send performs **no** box write. The fake placement port is gone, so assert on the paste port's end state or the reported bounds.

Acceptance: the targeted suites pass, and the send path has no test that expects a resize.

### Slice 4 — Docs and gates

1. Update [`docs/REPO-MAP.md`](../docs/REPO-MAP.md:64) — replace the R7.4 entry-points paragraph.
2. Regenerate or edit [`docs/PRODUCTION-FORWARD-TRACE.md`](../docs/PRODUCTION-FORWARD-TRACE.md:3083).
3. Update the architecture allowlists.
4. Run the gates:

```text
dotnet test tests/GanttCreator.Core.Tests --filter Export
dotnet test tests/GanttCreator.Office.ContractTests --filter PowerPoint
dotnet test tests/GanttCreator.AddIn.Tests --filter SendToPowerPoint
pwsh -NoProfile -File scripts/verify-quick.ps1
pwsh -NoProfile -File scripts/verify.ps1
pwsh -NoProfile -File scripts/verify-office.ps1   # human host; record Not run if unavailable
```

Acceptance: every gate green, or `Not run` with the reason. The live gate must show the group at its natural size after the paste.

---

## 6. Questions

- Does "remove the scale-up" also mean "do not move the group"? The default in this plan is yes: no box write at all. If you want a centred group at natural size, say so; that is reading 2 and needs the slide size kept.
- Should 4:3 slides, where the staged composition already overflows text, keep the current composition? Removing the fit does not change composition; the overflow stays and is no longer masked by the downscale.

## 7. Next owner

Architect mode records the work item and ADR (Slice 1). Code mode then runs slices 2 to 4. Re-review after Slice 2 for the success-bounds change, and after Slice 3 for coverage of the post-paste cleanup path.
