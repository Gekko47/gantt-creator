# Whole-repository review and Phase 9/10 reassessment

VERDICT: Ship with fixes.
SCOPE: Whole repository at commit `99294645bac63843cd025c415ef3accc1ca97b84` (subject `perf(powerpoint): refuse an empty clipboard before the paste call and read only usable target facts`). Source, tests, scripts, docs, and the verifier-produced publish directory. Excluded: live Office (`Category=OfficeIntegration`), `TransferSoak`, `FontProbe`, manual accessibility, disconnected-machine, signing/Trust Center, clean-VM, current GitHub CI status, and human exploratory acceptance — none were run in this review.
COUNTS: 0 blockers, 4 high, 6 medium, 5 low.
TOP RISK: A throwing shape-ownership scan during staging cleanup can leave Excel's application state suppressed, because the scan runs before the state scope is disposed.
VERDICT BASIS: no P0 is proven. The top risk is an inference from reading three files, not an observed failure. Under the rule that a blocker must be a fact, the verdict is Ship with fixes.

## Evidence base (observed, not assumed)

Full verifier (`pwsh -NoProfile -File scripts/verify.ps1`), PASS in 424.2 s, recorded at [`scripts/_artifacts/verify.txt`](../scripts/_artifacts/verify.txt:1):

- Host-free tests: 6,242 passed, 0 failed, 0 skipped (Core 2,808; Raster 129; Office non-category 39; Architecture 162; Office contract 1,989; AddIn 1,115) — [`verify.txt:125`](../scripts/_artifacts/verify.txt:125).
- Script tests: 357 passed, 0 failed, across 17 files.
- Release build: 0 warnings, 0 errors.
- Coverage vs target — [`verify.txt:159`](../scripts/_artifacts/verify.txt:159):

| Project | Line | Line target | Branch | Branch target | Result |
|---|---:|---:|---:|---:|---|
| AddIn | 71.99% | 75% | 67.21% | 65% | line below target (warning) |
| Office | 79.38% | 80% | 70.64% | 70% | line below target (warning) |
| Raster | 83.38% | 90% | 72.14% | 85% | both below target (warning) |
| Core | 97.85% | 95% | 90.88% | 90% | both meet target |

- Changed-Core mutation gate: changed-file score 100% (2/2 killed) against an 80% threshold; whole report 9,527 mutants (1,483 compile-error), only changed files judged — not a whole-Core score.

Targeted Pester (`mutation-gate`, `step-parity`, `ci-parity`): 104 passed, 0 failed, 8.42 s (subset of the 357, not additive).

Artifact inspection (read-only):

- Publish directory [`src/GanttCreator.AddIn/bin/Release/net10.0-windows/publish/`](../src/GanttCreator.AddIn/bin/Release/net10.0-windows/publish/) holds both packed XLLs, managed assemblies, interop assemblies, and `runtimes/` native assets. No SBOM, checksum manifest, signature, or notices artifact is present.
- `GanttCreator.AddIn.dll` FileVersion `0.0.0.0`, ProductVersion `0.0.0+local.99294645...` (observed via `VersionInfo`).
- CI actions use mutable tags (`actions/checkout@v7`, `actions/setup-dotnet@v6`, `actions/cache@v6`, `actions/upload-artifact@v7`) — [`ci.yml:35`](../.github/workflows/ci.yml:35).

Repository scale, measured this session: 830 C# files, 227,328 lines under `src/` and `tests/`, excluding `obj/` and `bin/`.

COVERAGE OF THIS REVIEW: about 30 files read, most only in part. Files read in full or near-full are named in the findings. Everything else was located by search and skimmed, not read. This is a risk-based sample, not a full-file audit, and it cannot prove the absence of a defect in the roughly 800 files not opened.

FILES THAT SHOULD HAVE BEEN READ IN FULL, and were not (measured line counts, `src/` only, `obj/` and `bin/` excluded):

| File | Lines | Why it is load-bearing |
|---|---:|---|
| [`RibbonStateService.cs`](../src/GanttCreator.AddIn/RibbonStateService.cs:1) | 3,478 | The ribbon snapshot projection and chart-keyed session state; the largest file and the one every command touches. |
| [`GanttRibbon.cs`](../src/GanttCreator.AddIn/GanttRibbon.cs:1) | 2,649 | Every command entry point and the callback surface. |
| [`ExcelConfigCatalogueWriter.cs`](../src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:1) | 1,862 | Writes the VeryHidden configuration; carries the most `CA1031` suppressions. |
| [`ExcelWorkbookInitialiser.cs`](../src/GanttCreator.Office/ExcelWorkbookInitialiser.cs:1) | 1,726 | Sheet adoption and table creation; the R2.2 contract. |
| [`ExcelGanttRowInserter.cs`](../src/GanttCreator.Office/ExcelGanttRowInserter.cs:1) | 1,700 | Row insert, parent inference, matrix writes. |
| [`SceneBuilder.cs`](../src/GanttCreator.Core/Scene/SceneBuilder.cs:1) | 1,694 | The scene the renderers consume; the Core contract centre. |
| [`ExcelWorkbookRecovery.cs`](../src/GanttCreator.Office/ExcelWorkbookRecovery.cs:1) | 1,647 | Table rebuild and adoption behind R9.3. |
| [`GanttRefreshOrchestrator.cs`](../src/GanttCreator.Office/GanttRefreshOrchestrator.cs:1) | 1,641 | Read in part only; findings 2 and 6 come from it. |
| [`GanttRowValidator.cs`](../src/GanttCreator.Core/GanttRowValidator.cs:1) | 1,254 | Every validation refusal the user sees. |
| [`ActivityPasteParser.cs`](../src/GanttCreator.Core/Paste/ActivityPasteParser.cs:1) | 976 | The paste parser with its own hardening row (R2.12). |
| [`FrameBandsBuilder.cs`](../src/GanttCreator.Core/Scene/FrameBandsBuilder.cs:1) | 920 | Chart frame geometry. |
| [`LabelPlanner.cs`](../src/GanttCreator.Core/Scene/LabelPlanner.cs:1) | 809 | Label boxes and date labels. |
| [`PowerPointTransferAdapter.cs`](../src/GanttCreator.Office/PowerPointTransferAdapter.cs:1) | 697 | The PowerPoint paste-and-verify path. |

Also unread but required for the Phase 9/10 verdicts: [`ExcelShapeGrouper.cs`](../src/GanttCreator.Office/ExcelShapeGrouper.cs:1), [`StagedShapeGrouper.cs`](../src/GanttCreator.Office/StagedShapeGrouper.cs:1), [`EditablePanelStagingComposer.cs`](../src/GanttCreator.Office/EditablePanelStagingComposer.cs:1) (the staging chain behind finding 1), and the Office integration tests behind R9.3/R9.4/R9.7.

## Findings

| # | Severity | Where | Issue |
|---|----------|-------|-------|
| 1 | P1 | [`StagingLifecycle.cs:277`](../src/GanttCreator.Office/StagingLifecycle.cs:277) | Cleanup ownership scan can throw before the application-state scope is disposed. Inference, not observed. |
| 2 | P1 | [`GanttRefreshOrchestrator.cs:769`](../src/GanttCreator.Office/GanttRefreshOrchestrator.cs:769) | Zero-measurement pass returns success and marks the old chart current. |
| 3 | P1 | [`AtomicPngFileWriter.cs:35`](../src/GanttCreator.Raster/AtomicPngFileWriter.cs:35) | Temp-file delete failure in `finally` can supersede a typed refusal. |
| 4 | P2 | [`verify.ps1:197`](../scripts/verify.ps1:197) | Coverage below target is a warning by documented deferral, not a gate/doc conflict. |
| 5 | P1 | [`scan-vulnerable-packages.ps1:13`](../scripts/scan-vulnerable-packages.ps1:13) | Vulnerability scan is informational and cannot fail the build. |
| 6 | P2 | [`IGanttRefreshOrchestrator.cs:176`](../src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:176) | `LeftPartiallyApplied` ignores StyleKey writes; no production consumer. |
| 7 | P2 | [`Ribbon.xml`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml) | Accessibility is partially pinned; no live assistive-technology evidence. |
| 8 | P2 | [`03-ROADMAP.md:577`](../docs/03-ROADMAP.md:577) | Phase 10 ordering and "final phase" framing are stale; R10.1 is sequenced too late. |
| 9 | P2 | [`02-ARCHITECTURE.md:92`](../docs/02-ARCHITECTURE.md:92) | 14-column prose is obsolete (schema is 18 columns). The `:238` post-paste claim is withdrawn: the text matches R7.8. |
| 10 | P2 | [`ci.yml:35`](../.github/workflows/ci.yml:35) | CI actions are pinned to mutable tags, not immutable commit SHAs. |
| 11 | P3 | [`publish-addin.ps1:8`](../scripts/publish-addin.ps1:8) | Header cites "step 10" for verify-quick and verify; the current verifier has 14 steps. |
| 12 | P3 | [`AGENTS.md:7`](../AGENTS.md:7) | Skill-routing order conflicts with the index-first rule. |
| 13 | P3 | [`GanttCreator.AddIn.csproj:39`](../src/GanttCreator.AddIn/GanttCreator.AddIn.csproj:39) | Native-asset comment predates the embedded-native pack log. |
| 14 | P3 | [`GanttRefreshScheduler.cs:329`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:329) | A command refresh whose chart probe throws is silently dropped, not retried. |
| 15 | P3 | [`AGENTS.md:7`](../AGENTS.md:7) | "Never disable analyzers" reads as a ban on the 163 inline `CA1031` suppressions the code relies on. |

### 1. Staging cleanup can leave application state suppressed (P1, inference)

Where: [`StagingLifecycle.Run()`](../src/GanttCreator.Office/StagingLifecycle.cs:277) disposes the state scope only after a second ownership scan; [`Cleanup()`](../src/GanttCreator.Office/StagingLifecycle.cs:492) runs an unguarded scan; production [`ListOwned()`](../src/GanttCreator.Office/ExcelShapeWriter.Identity.cs:55) reads COM counts, indexers, names, and alternative text directly.

What happens: if either scan throws, control leaves the outer `finally` before the scope is disposed. Screen updating, events, alerts, status text, or selection can stay suppressed for the session.

Why it matters: this breaks the stated state-restoration invariant. The user sees a frozen or non-updating Excel until restart.

Proof: inference (read of the three files; no test run). Existing tests do not inject a throwing ownership scan; the failure path is untested. A throwing-scan test would settle it.

Fix: dispose the state scope in its own `finally` that does not depend on the scan, and guard the cleanup scan so a scan failure cannot skip restoration.

```csharp
try
{
    // copy, transfer, cleanup — cleanup failure is recorded, not rethrown past the scope
}
finally
{
    stateScope.Dispose();   // always runs, even if a scan above threw
}
```

Behaviour change: none. The happy path is unchanged; only the throwing-scan path now restores state.

### 14. A command refresh can be dropped when the chart probe throws (P3)

Where: [`ScheduleCommandRefresh`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:329) writes `chart ?? ResolveActiveChart()`; [`ResolveActiveChart`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:342) returns null on any exception; [`RunTimerElapsed`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:602) drops a null-chart burst.

What happens: a command that could not name its chart, on a host where the locator throws, schedules a refresh that is then dropped. The drop is traced, so it is visible, but the command's own pass never runs.

Why it matters: low harm. The user can press Refresh again. The cost is one silent no-op per occurrence.

Proof: fact (three reads). No test covers a throwing locator on the command path.

Fix: none required. If wanted, retry the resolve once on the macro thread before dropping.

### 15. The analyzer-suppression rule is ambiguous (P3)

Where: [`AGENTS.md:7`](../AGENTS.md:7) says "Never disable analyzers"; the code carries about 163 inline `#pragma warning disable CA1031` sites, each with a written reason, for example [`CommandBoundary.cs:216`](../src/GanttCreator.AddIn/CommandBoundary.cs:216).

What happens: a reader cannot tell whether the inline suppressions are sanctioned or a violation.

Why it matters: recurring cost only. Every new reviewer re-litigates it.

Proof: fact (search + reads). [`docs/04-TEST-STRATEGY.md:203`](../docs/04-TEST-STRATEGY.md:203) governs project-level `NoWarn` only, and [`tests/Directory.Build.props:42`](../tests/Directory.Build.props:42) removes CA1031 from tests, so the inline production pattern is the de facto contract.

Fix: one sentence in `AGENTS.md` naming inline, justified, single-site suppression as the approved form.

### 2. Zero-measurement refresh marks the old chart current (P1)

Where: [`GanttRefreshOrchestrator`](../src/GanttCreator.Office/GanttRefreshOrchestrator.cs:769) returns success with zero shapes when requested columns measure zero; [`RefreshSheetCommand.FinishRefresh`](../src/GanttCreator.AddIn/RefreshSheetCommand.cs:401) marks every successful outcome current.

What happens: the old visible chart can remain while state says it is current, suppressing later freshness refreshes.

Why it matters: the user believes the chart reflects the table when it does not.

Proof: fact for the success-and-current path (both files read, contract tests pin both behaviours). Not proven: stale PNG pixels — PNG export builds a separate composition.

Fix: treat a zero-measurement pass as a distinct outcome that does not mark the chart current, or render an explicit empty state.

Behaviour change: yes. Before: zero-measurement success marks current. After: it does not. State the before/after in the work item.

### 3. PNG temp-delete failure can supersede a typed refusal (P1)

Where: [`AtomicPngFileWriter.Write()`](../src/GanttCreator.Raster/AtomicPngFileWriter.cs:35) ends with `finally { if (tempCreated) File.Delete(tempPath); }`.

What happens: a cleanup deletion failure throws out of the `finally`, replacing a typed return from an earlier failure.

Why it matters: the caller loses the typed refusal and sees an unexpected exception.

Proof: fact (file read). [`PngWriteSeam`](../src/GanttCreator.Raster/PngWriteSeam.cs:11) has no deletion seam, so the path is not directly injectable; existing tests do not cover deletion failure.

Fix: wrap the cleanup delete in a swallowed-and-recorded guard so it cannot replace the method's return.

```csharp
finally
{
    if (tempCreated)
    {
        try { File.Delete(tempPath); }
        catch (Exception cleanup) { /* record, never supersede the return */ }
    }
}
```

Behaviour change: none. The typed return stands; cleanup failure is recorded.

### 4. Coverage gate is warning-only (P2, documented deferral)

Where: [`scripts/verify.ps1:197`](../scripts/verify.ps1:197) states "Enforcement stays deferred (docs/04-TEST-STRATEGY.md): a below-target row is a warning."

What happens: a run with real misses (Raster line 83.38% vs 90%, branch 72.14% vs 85%) still returns PASS.

Why it matters: "green" overstates coverage, but this is a recorded deferral, not a gate/doc conflict. [`docs/05-GIT-QUALITY.md:140`](../docs/05-GIT-QUALITY.md:140) says only "configured coverage thresholds" and does not claim enforcement.

Proof: fact (observed run + both files). My first draft called this a doc/gate conflict; that claim is withdrawn.

Fix: none required for correctness. If the team wants enforcement, flip the step and update `docs/04-TEST-STRATEGY.md` in the same change.

Behaviour change: none proposed.

### 5. Vulnerability scan cannot fail the build (P1)

Where: [`scripts/scan-vulnerable-packages.ps1:13`](../scripts/scan-vulnerable-packages.ps1:13) is explicitly informational.

What happens: a known vulnerability produces output but no non-zero exit.

Why it matters: R10.7's "vulnerability scan" acceptance is not enforceable as written.

Proof: fact (file read). No vulnerability was observed.

Fix: add a fail-on-vulnerability mode and wire it into the release gate, or restate R10.7 to record the scan as advisory.

Behaviour change: if enforcing, a vulnerable run turns red — intended.

### 6. `LeftPartiallyApplied` ignores StyleKey writes (P2)

Where: [`IGanttRefreshOrchestrator.cs:176`](../src/GanttCreator.Office/IGanttRefreshOrchestrator.cs:176).

What happens: StyleKey cells are written before later refusal points, but the property omits them.

Why it matters: the outcome/diagnostic contract is inaccurate. No production consumer was found, so this is a latent defect, not a live wrong branch.

Proof: fact (file read + repository-wide search found no production consumer).

Fix: include the StyleKey count, or delete the property if nothing consumes it.

### 7. Accessibility is partially pinned (P2)

Where: [`GanttRibbonXmlTests.cs:945`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:945) pins keytip/screentip/supertip/label for every actionable control; resource backing and high-contrast handling exist in [`PlotDatePickerForm.cs:153`](../src/GanttCreator.AddIn/PlotDatePickerForm.cs:153), [`RibbonGlyphEnvironment.cs:47`](../src/GanttCreator.AddIn/RibbonGlyphEnvironment.cs:47), [`RibbonGlyphTheme.cs:60`](../src/GanttCreator.AddIn/RibbonGlyphTheme.cs:60).

What happens: the static metadata is covered; the complete error-dialog resource inventory and live assistive-technology review are not.

Why it matters: R9.5 cannot be declared complete on static tests alone.

Proof: fact for the static pins; the live review is Not run.

Fix: keep the static pins; add the live keyboard/screen-reader/high-contrast pass as R9.5's required host gate.

### 8–13. Roadmap and documentation drift (P2/P3)

- Phase 10 is labelled the final phase, but Phase 11 exists and changes production/schema — a candidate tagged before Phase 11 is invalidated by it ([`03-ROADMAP.md:577`](../docs/03-ROADMAP.md:577)).
- R10.1 (support matrix) is sequenced after R9.7 and R10.5, which consume it; move it earlier.
- [`02-ARCHITECTURE.md:92`](../docs/02-ARCHITECTURE.md:92) and R9.6 retain the 14-column/forbidden-Duration premise; current source is schema 34 with 18 columns and a required read-only-visible Duration ([`GanttTableColumns.cs:316`](../src/GanttCreator.Core/GanttTableColumns.cs:316)).
- [`02-ARCHITECTURE.md:238`](../docs/02-ARCHITECTURE.md:238) still prescribes post-paste positioning that R7.8 removed.
- CI actions use mutable tags ([`ci.yml:35`](../.github/workflows/ci.yml:35)).
- [`publish-addin.ps1:1`](../scripts/publish-addin.ps1:1) header step numbers, [`AGENTS.md:7`](../AGENTS.md:7) routing order, and [`GanttCreator.AddIn.csproj:39`](../src/GanttCreator.AddIn/GanttCreator.AddIn.csproj:39) native-asset comment are stale.

## Phase 9 — item-by-item revision

### R9.1 Cancellation and deadline — MODIFY (rescope)

Objective: a long refresh or export can be cancelled without freezing the Excel host, and every terminal path reports a truthful outcome.

Implementation approach: split work into COM and non-COM phases; only non-COM phases are cancellable. Add named checkpoints with deadlines, a cancellation UX, and a completion state that distinguishes cancelled, refused, and completed.

Technical considerations: `CancellationToken` alone does not make COM cancellable; the STA/main-thread rule forbids `Task.Run` around COM. Finding 1 is a prerequisite fix. Deadlines use a monotonic clock, not `DateTime.Now`.

Dependencies: Finding 1; R9.7 for the failure matrix.

Acceptance criteria: a test that cancels at each named checkpoint and asserts no partial output and restored state; a test that a deadline trips and reports the named checkpoint; `verify.ps1` green.

Justification: retained and rescoped because the current guide's "staging cleanup and atomic writing already guarantee their halves" premise is false under Findings 1 and 3.

### R9.2 Structured diagnostics — RETAIN (residual)

Objective: every terminal path leaves one correlated technical record with build/version context and no workbook content or secrets.

Implementation approach: consume the existing rolling log and redaction abstractions; add operation-ID correlation for expected refusals; add stage/build fields; add real-flow redaction tests.

Technical considerations: reuse [`CommandBoundary`](../src/GanttCreator.AddIn/CommandBoundary.cs:33) and the rolling log; do not add a second logging path.

Dependencies: none.

Acceptance criteria: a test that a refusal carries the operation ID and build; a redaction test over real-shaped records (descriptions, dates) proving they are absent; one live provoked error recorded.

Justification: retained as residual; the abstractions exist and must not be rebuilt.

### R9.3 Corrupted settings recovery — RETAIN (verification)

Objective: missing, corrupt, and version-mismatched configuration is detected and repaired or refused with the worksheet data matrix unchanged.

Implementation approach: extend the three live fixtures to the full matrix — older-additive recovery, newer-version refusal, failed recovery, and a full worksheet-matrix before/after assertion.

Technical considerations: [`AdditiveSchemaUpgrade`](../src/GanttCreator.Core/ConfigIntegrity/AdditiveSchemaUpgrade.cs:80) allows only a one-version additive gap; newer versions are refused. Schema 34 is current.

Dependencies: none.

Acceptance criteria: each fixture asserts the full worksheet matrix unchanged, including the failed-recovery case; `verify-office.ps1` green.

Justification: retained as verification; repair is substantially implemented but the full matrix is unproven.

### R9.4 Shape ownership repair — RETAIN (rescope)

Objective: damaged ownership evidence is repaired deterministically without touching user content.

Implementation approach: keep the existing detection; add deterministic duplicate disposition, report-only missing-mark handling, orphan handling, idempotence, sentinel preservation, and command-plan integration.

Technical considerations: detection already exists in [`ExcelConfigIntegrityChecker`](../src/GanttCreator.Office/ExcelConfigIntegrityChecker.cs:1); do not rebuild it. The repair command flow is [`RepairConfigCommand`](../src/GanttCreator.AddIn/RepairConfigCommand.cs:84).

Dependencies: R9.7 for the damage matrix.

Acceptance criteria: a duplicate-mark fixture with a deterministic winner; an idempotence test (repair twice, second is a no-op); a sentinel-preservation test; a live damage/repair inspection.

Justification: retained and rescoped; the greenfield-detection premise is obsolete.

### R9.5 Accessibility labels — RETAIN (narrow)

Objective: every actionable control is keyboard-reachable and announced, and error surfaces are resource-backed and high-contrast safe.

Implementation approach: keep the static pins; add the complete error-dialog resource inventory; add the live keyboard/screen-reader/high-contrast pass.

Technical considerations: [`GanttRibbonXmlTests.cs:945`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:945) already covers keytip/screentip/supertip/label for all actionable kinds. Resource backing exists in the dialog and glyph classes.

Dependencies: none.

Acceptance criteria: a test enumerating every error dialog and asserting a resource string; a live assistive-technology review recorded.

Justification: retained and narrowed; repeating R5.9 layout work is excluded.

### R9.6 Legacy mapping docs — MODIFY (obsolete premises)

Objective: the manual legacy-mapping guidance matches the current 18-column table and schema 34.

Implementation approach: regenerate the mapping from [`GanttTableColumns.cs:316`](../src/GanttCreator.Core/GanttTableColumns.cs:316) and [`GanttSchemaVersion.cs:21`](../src/GanttCreator.Core/GanttSchemaVersion.cs:21); delete the 14-column and forbidden-Duration claims from R9.6 and [`02-ARCHITECTURE.md:92`](../docs/02-ARCHITECTURE.md:92).

Technical considerations: Duration is required and read-only-visible; the analyst reads it and the add-in writes it. No automatic importer; no CPM semantics.

Dependencies: none.

Acceptance criteria: a docs test that the mapping column count and order match `GanttTableSchema.Default`; `check-md-links` green.

Justification: modified because the current premises are directly false against source.

### R9.7 Crash recovery matrix — RETAIN (raise priority)

Objective: every stage × failure cell is tested or justified N/A, with cleanup, preserved content, restored state, one user message, one technical record, and zero residue.

Implementation approach: build the matrix; add the confirmed staging, PNG-cleanup, refresh-current, and partial-write cases after their owning fixes.

Technical considerations: each cell asserts the six outcomes; the matrix consolidates the owning fixes' tests.

Dependencies: Findings 1, 2, 3; R10.1 for the machine dimension.

Acceptance criteria: the matrix with every cell marked tested or N/A-with-reason; `verify.ps1` and `verify-office.ps1` green.

Justification: retained and raised in priority because it is the cross-cutting gate item-level gates miss.

### R9.8 Offline audit — RETAIN

Objective: the product makes no network call, and a standing guard proves it.

Implementation approach: add a network-API architecture guard with a positive control; inspect package behaviour; run disconnected-machine acceptance; assemble Phase 9 evidence.

Technical considerations: the guard lives in the Architecture test project; the positive control is a synthetic call the guard must catch.

Dependencies: R10.7 for the final package set.

Acceptance criteria: the guard test with its positive control; a disconnected-machine run recorded; Phase 9 evidence assembled.

Justification: retained; no standing guard was found.

## Phase 10 — item-by-item revision

### R10.1 Supported Office matrix — MODIFY (move earlier)

Objective: the supported Office/Windows matrix is defined from recorded host builds, with an explicit unsupported list.

Implementation approach: move the row before R9.7 and R10.5; validate the matrix with a schema test and a malformed-row positive.

Technical considerations: distinguish supported, tested, and unsupported; x86 is unsupported unless the human approves it.

Dependencies: Phase-4+ host records.

Acceptance criteria: the matrix validated with its positive; the unsupported list non-empty; `verify-office.ps1` record step.

Justification: moved earlier because R9.7, Phase 9, and R10.5 consume it.

### R10.2 Release packaging — RETAIN

Objective: two clean Release builds produce identical artifacts or explained variances, checksums are published, and the packaged XLL loads.

Implementation approach: add the two-build comparison harness, the checksum manifest, and version injection (FileVersion is `0.0.0.0` today).

Technical considerations: the shared build/publish scripts exist and are extended, not replaced.

Dependencies: none.

Acceptance criteria: the comparison harness green with its positive; the manifest produced; the packaged-XLL load recorded.

Justification: retained; deterministic compilation exists but the comparison, manifest, and version identity do not.

### R10.3 Code signing — RETAIN

Objective: a secret-free signing hook signs the packaged artifacts and verifies chain and timestamp.

Implementation approach: environment-supplied certificate; immediate verification; production-like Trust Center load.

Technical considerations: invalid configured credentials must fail, not skip.

Dependencies: R10.2; D-G5 certificate procurement (human).

Acceptance criteria: the secret-free contract with its positives; the signed-candidate load recorded.

Justification: retained; no signing harness exists.

### R10.4 Install instructions — RETAIN

Objective: install, update, rollback, and uninstall are proven on a clean VM with no residual configuration.

Implementation approach: name the deployment mechanism; version-exact steps; the four-phase rehearsal.

Technical considerations: `_GanttCreatorConfig` is workbook content, not machine config; the doc says so.

Dependencies: R10.2, R10.3.

Acceptance criteria: the four-phase rehearsal recorded; the version-command assertion.

Justification: retained; no installer or rehearsal exists.

### R10.5 Full suite run — MODIFY (contradictory)

Objective: the complete matrix × gates product runs green with a signed evidence manifest.

Implementation approach: resolve the warning-only coverage (Finding 4) and the informational vulnerability scan (Finding 5) before this row can pass; add explicit FontProbe/performance/soak/offline/security/SBOM evidence.

Technical considerations: a missing gate is a blocker, not a note; the manifest is signed and checksum-linked.

Dependencies: R10.1–R10.4, R10.7.

Acceptance criteria: every matrix row × gate recorded; the signed manifest produced; zero waivers.

Justification: modified because it currently depends on gates that cannot fail (Findings 4 and 5) and on R10.7 evidence it does not list.

### R10.6 Exploratory workflow — RETAIN (add earlier pass)

Objective: a human runs the full workflow on the installed candidate and every finding is dispositioned.

Implementation approach: keep the final installed-candidate demonstration; add an earlier time-boxed pass to reduce late rerun cost.

Technical considerations: the pass is human by definition; no agent substitution.

Dependencies: R10.4.

Acceptance criteria: the run and demonstration recorded; every finding dispositioned; limitations updated.

Justification: retained with an added earlier pass.

### R10.7 SBOM and freeze — RETAIN

Objective: dependencies are frozen, notices are complete, an SBOM validates, and the packaged inventory matches the approved list.

Implementation approach: generate and validate the SBOM; generate and review notices; record vulnerability and licence results; cross-check the packaged files against the inventory with a mismatch positive.

Technical considerations: the vulnerability scan is informational today (Finding 5); the native/runtime inventory must match.

Dependencies: R10.2, R9.8.

Acceptance criteria: locked restore green; SBOM validated with its positive; the inventory confirmed on the candidate.

Justification: retained; pins exist but the SBOM, notices, and enforcement do not.

### R10.8 Release candidate — RETAIN (fix framing)

Objective: the candidate is tagged only after a human go/no-go with commit, version, checksums, evidence, and clean tree verified.

Implementation approach: keep the per-item checklist; correct the "final phase" framing; rebaseline if Phase 11 changes land.

Technical considerations: agents verify, humans decide and tag.

Dependencies: R10.1–R10.7.

Acceptance criteria: the checklist complete with artifacts referenced; the per-limitation decisions recorded; the tag created on instruction.

Justification: retained with corrected framing; Phase 11 invalidates a candidate tagged before it.

## Recommended sequence

1. Fix Findings 1 and 3 (invariant breaks).
2. Decide Findings 2, 4, 5; align gate and docs.
3. Move R10.1 earlier; regenerate R9.6 from current schema.
4. Run R9.7/R9.8 with the new cases; complete R9.2–R9.5 residual scopes.
5. R10.2 → R10.3 → R10.7 → R10.4 → R10.6 → R10.5 → R10.8, with Phase 11 changes rebaselining the candidate.

## Not run (with reason)

- `Category=OfficeIntegration`, `TransferSoak`, `FontProbe` — need a live Office host.
- Manual keyboard, screen-reader, high-contrast — need a human.
- Disconnected-machine, signing/Trust Center, clean-VM — need external resources.
- Current GitHub CI status — not queried.

NEXT: code mode takes Findings 1 and 3 as one slice each; architect mode revises R9.1, R9.6, R10.1, and R10.5; the human decides Findings 2, 4, and 5.