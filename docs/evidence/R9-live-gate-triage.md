# R9 live-gate triage — 2026-12-11

Status: **diagnosis only**. No product code, test, work item, `docs/STATUS.md`, or skill was
changed. This record classifies the ten failures from the live Office gate and ranks the
fixes; it does not implement them.

- Repository: `c:/repos/gantt-creator`
- Branch / HEAD: `main` / `e98269f8`
- Gate command: `pwsh -NoProfile -File scripts/verify-office.ps1 -DeadlineSeconds 1500`
- Gate result: exit 1
- Summary line: `Failed!  - Failed: 10, Passed: 136, Skipped: 1, Total: 147, Duration: 13 m 24 s - GanttCreator.Office.IntegrationTests.dll (net10.0)`
- Report: [`scripts/_artifacts/verify-office.txt`](../../scripts/_artifacts/verify-office.txt)
- Archived trx: [`scripts/_artifacts/office-evidence/office-20261211-113919881-office-shard-0.trx`](../../scripts/_artifacts/office-evidence/office-20261211-113919881-office-shard-0.trx)
- Leak gate: `Reference-count signal: 87 of 87 teardown(s) reported an application reference count, and 0 left one behind.`
- Host: Excel `16.0`, build `20625`, x64, en-US.

## 1. Method

1. Read every failed `<UnitTestResult>` from the trx: exact `testName`, first assertion,
   `ErrorInfo.Message`, `ErrorInfo.StackTrace`, and `StdOut`.
2. Re-ran each failing class **alone** with
   `dotnet test tests/GanttCreator.Office.IntegrationTests -c Release --no-build --filter "FullyQualifiedName~<class>"`.
   Every failure reproduced with the same assertion and the same line, so none of the ten is
   an ordering or shared-state artefact.
3. Read the test body and the production path it exercises, then probed the live host with
   Excel COM where the host's representation was part of the question (defined-name text,
   list-row deletion, status-bar round-trip, copy/paste naming).

Isolation results:

| Class | Total | Passed | Failed | Skipped | Same failures as the shard? |
| --- | --- | --- | --- | --- | --- |
| `CorruptedSettingsRecoveryIntegrationTests` | 7 | 5 | 2 | 0 | Yes — same two, same lines |
| `ShapeOwnershipRepairIntegrationTests` | 5 | 3 | 2 | 0 | Yes — same two, same lines |
| `ExportCrashRecoveryMatrixTests` | 22 | 15 | 6 | 1 | Yes — same six, same lines |

No class passed in isolation. The failure set is deterministic.

## 2. The ten failures

| # | Test (fully qualified, from the trx) | First failing assertion | Expected → actual | Classification | Root cause | Fix size |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | `GanttCreator.Office.IntegrationTests.CorruptedSettingsRecoveryIntegrationTests.An_additive_schema_upgrade_changes_only_the_settings_rows` | `Assert.Null(repaired.Refusal)` at line 228 | `null` → `CatalogueWriteRefused` | **Test-fixture defect** | Deleting two `tblGanttSettings` rows shifts `tblGanttConfig` up into the settings rewrite extent; the additive writer's table add is refused as an overlap and mapped to `CatalogueWriteRefused`. A real one-step-old workbook has no shifted table. | S |
| 2 | `GanttCreator.Office.IntegrationTests.CorruptedSettingsRecoveryIntegrationTests.A_second_run_after_a_successful_repair_performs_no_mutation` | `Assert.Empty(second.Findings)` at line 254 | empty → one `PlotAnchorDisagreement` | **Product defect** | The checker and the repairer look up the sheet-scoped anchor by comparing `Name.Name` with the local name; the host returns the qualified text, so the checker reports a false finding and the repairer's `Names.Add` is a silent no-op. | S |
| 3 | `GanttCreator.Office.IntegrationTests.ShapeOwnershipRepairIntegrationTests.The_live_copy_records_the_copy_name_suffix_and_the_copied_alternative_text` | `Assert.StartsWith(expectedPrefix, copy.Name)` at line 121 | `"G-…:bar ("` → `"G-…:bar"` | **Product defect** | The duplicate proof assumes Excel renames a pasted shape to `"{name} ({n})"`. On this host the pasted copy keeps the original custom name exactly. | L |
| 4 | `GanttCreator.Office.IntegrationTests.ShapeOwnershipRepairIntegrationTests.A_copied_owned_shape_is_repaired_to_one_survivor_and_the_second_run_is_clean` | `Assert.Single(assessment.Duplicates)` at line 168 | one duplicate → empty collection | **Product defect** (same root as #3) | The copy has the same name as the survivor, so it fails `TryParseCopyName`, and the whole-set survivor-uniqueness rule rejects the name pair. The duplicate proof cannot recognise the real host's copy. | L |
| 5 | `GanttCreator.Office.IntegrationTests.ExportCrashRecoveryMatrixTests.Row_01_staging_create_host_refusal_cleans_up_and_preserves_the_sheet` | `Assert.Equal(before.StatusBar, after.StatusBar)` in the helper at line 769 | `"False"` → `"FALSE"` | **Harness defect** | The snapshot helper compares `Convert.ToString(Application.StatusBar)`. Excel reports the automatic state as Boolean `False` before any text is set and as the string `"FALSE"` after a set-then-restore. Same semantic state, different representation. | S |
| 6 | `GanttCreator.Office.IntegrationTests.ExportCrashRecoveryMatrixTests.Row_05_grouping_refusal_cleans_children_in_reverse_order` | same helper, line 769 | `"False"` → `"FALSE"` | **Harness defect** | Same as #5. | S |
| 7 | `GanttCreator.Office.IntegrationTests.ExportCrashRecoveryMatrixTests.Row_07_clipboard_busy_leaves_zero_residue` | same helper, line 769 | `"False"` → `"FALSE"` | **Harness defect** | Same as #5. | S |
| 8 | `GanttCreator.Office.IntegrationTests.ExportCrashRecoveryMatrixTests.Row_19_locked_png_target_is_left_unchanged` | `Assert.Contains("open in another program", writeOutcome.TechnicalRecord)` at line 358 | phrase not found in `"png-write stage=replace path=C:\Users\ros…"` | **Test defect** | The phrase is in `ActionableMessage`; `TechnicalRecord` is the structural record `png-write stage=… path=… exception=IOException hresult=0x80070020`. The assertion targets the wrong field. | XS |
| 9 | `GanttCreator.Office.IntegrationTests.ExportCrashRecoveryMatrixTests.Row_24_cancelled_write_leaves_no_temp_and_no_target` | `Assert.Equal(ExportPngRefusal.WriteRefused, outcome.Refusal)` at line 402 | `WriteRefused` → `null` | **Test defect** | R9.1's decision table says a user cancel at any checkpoint produces the silent `ExportPngOutcome.CancelledOutcome`; the command does exactly that for `PngWriteRefusal.Cancelled`. The row asserts a refusal the documented contract does not require. | XS |
| 10 | `GanttCreator.Office.IntegrationTests.ExportCrashRecoveryMatrixTests.Row_26_state_restore_failure_is_reported_and_restored` | `Assert.Contains(records, "could not restore an Excel application setting")` at line 506 | one record → `[]` | **Harness defect** | `OfficeFixture` sets `ScreenUpdating = false` for every test. The scope captures a restore only when it changes a setting from `true` to `false`, so `SuppressScreenUpdating()` is a no-op and the injected `SetScreenUpdating(true)` failure never runs. | S |

Summary by class of cause: **3 product defects** (#2, #3, #4 — #3 and #4 share one root),
**3 test defects** (#1, #8, #9), **4 harness defects** (#5, #6, #7, #10).

## 3. `PlotAnchorDisagreement` and the two R9.3 cases

### 3.1 The anchor defect (product)

[`ExcelWorkbookInitialiser.WritePlotAnchorName`](../../src/GanttCreator.Office/ExcelWorkbookInitialiser.cs)
(lines 1687–1693) writes the sheet-scoped name with
`target.Names.Add("GanttCreator.PlotAnchor", "='Gantt Data'!$S$2")`. That part is correct.

The host's read-back is the trap. A live probe on Excel 16.0 build 20625 shows:

```text
Name=['Gantt Data'!GanttCreator.PlotAnchor]
RefersTo=[='Gantt Data'!$S$2]
SheetNamesCount=1 WorkbookNamesCount=1
```

A sheet-scoped name read from `Worksheet.Names` (and also from `Workbook.Names`) reports its
`Name` as the **sheet-qualified** text, even though `Names.Item("GanttCreator.PlotAnchor")`
resolves the same name by its local text.

Both adapters compare the wrong text:

- [`ExcelConfigIntegrityChecker.FindName`](../../src/GanttCreator.Office/ExcelConfigIntegrityChecker.cs)
  (lines 416–429) tests `candidate.Name == "GanttCreator.PlotAnchor"` (ordinal-ignore-case).
  The qualified text never matches, so `anchor` is `null` and line 169 adds a
  `PlotAnchorDisagreement` finding to **every freshly initialised workbook**.
- [`ExcelPlotAnchorRepairer.FindName`](../../src/GanttCreator.Office/ExcelPlotAnchorRepairer.cs)
  (lines 80–93) has the identical comparison. It also sees `null`, then calls
  `names.Add(localName, refersTo)`. A second add of the same local name on this host returns
  success, leaves the collection count at 1, and does not rewrite `RefersTo`; the repair
  therefore reports `Ok` while changing nothing.

The contract already supplies the correct predicate:
[`GanttWorkbookContract.IsPlotAnchorName`](../../src/GanttCreator.Core/GanttWorkbookContract.cs)
(line 77) explicitly accepts both the local and the `'Sheet'!Name` forms, and
[`ExcelWorkbookRecovery`](../../src/GanttCreator.Office/ExcelWorkbookRecovery.cs) uses it. The
checker and repairer are the two outliers.

Blast radius evidence: the *passing* test
`CorruptedSettingsRecoveryIntegrationTests.A_corrupt_catalogue_is_repaired_without_touching_visible_data`
prints `Findings: CatalogueTableCorrupt(tblGanttTypes), PlotAnchorDisagreement` on a workbook
whose only injected damage was a renamed type column. The healthy anchor is reported as
damaged.

Coverage gap: `ConfigRepairIntegrationTests.Repair_restores_visibility_plot_anchor_and_typeoptions`
([`ConfigRepairIntegrationTests.cs`](../../tests/GanttCreator.Office.IntegrationTests/ConfigRepairIntegrationTests.cs),
lines 44–74) deletes the name before repairing, so it exercises the `Names.Add` branch and
passes. It never exercises a present anchor, and it never re-checks after repair.

### 3.2 The additive failure is independent, not downstream

The additive case's `CatalogueWriteRefused` happens **before** the anchor repair step:

1. [`ExcelConfigRepairer`](../../src/GanttCreator.Office/ExcelConfigRepairer.cs) runs the
   additive write first (lines 174–201) and returns `CatalogueWriteRefused` at line 191 when
   it fails.
2. The anchor repair is the later block at lines 247–259.

The additive failure has its own cause:

- The test deletes the last two `tblGanttSettings` rows and stamps the stored version to
  `CurrentSchemaVersion - 1` (33) at
  [`CorruptedSettingsRecoveryIntegrationTests.cs`](../../tests/GanttCreator.Office.IntegrationTests/CorruptedSettingsRecoveryIntegrationTests.cs)
  lines 213–219.
- `ListRow.Delete()` deletes worksheet rows and shifts everything below up. A live probe shows
  `tblGanttConfig` moving from `$A$104:$B$108` to `$A$102:$B$105` after two deletes.
- `UpgradeAdditiveSchema` rewrites all 32 approved settings rows at `SettingsAnchor`
  `A70` ([`GanttCatalogues.cs`](../../src/GanttCreator.Core/GanttCatalogues.cs) line 75;
  the 32 entries are lines 367–505). Header row 70 plus 32 body rows is `A70:B102`
  ([`ExcelConfigCatalogueWriter.cs`](../../src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs),
  `WriteOrReplaceTable` lines 1560–1606, table add at line 1605).
- `A70:B102` now overlaps the shifted config table at `A102`. A live probe reproduces the
  host refusal verbatim: `A table can't overlap another table.` The writer's broad catch
  (lines 847–853) maps that to `HostRejected`, and the repairer maps any failed write to
  `CatalogueWriteRefused`.

A real one-step-old workbook is not in that state:

- Schema 34 changes the styles catalogue (Delineator `RequiresStyleKey`), not the settings
  keys ([`GanttSchemaVersion.cs`](../../src/GanttCreator.Core/GanttSchemaVersion.cs) line 342;
  the version notes are lines 28–34 and 303–317). A real v33 workbook therefore has the same
  32 settings keys and its `tblGanttConfig` still starts at `A104`.
- A live probe of the real layout (`tblGanttSettings` `A70:B102`, `tblGanttConfig`
  `A104:B108`) deletes and re-adds the settings table successfully; the config table does not
  move when a **table object** is deleted, only when list **rows** are deleted.
- The test's version/key combination is also impossible: it leaves 30 keys while stamping
  version 33, but a real v33 workbook has 32.

**Verdict for the pair:** the two failures share the *symptom* `PlotAnchorDisagreement` but
have independent causes. Case #2 is the anchor identity product defect. Case #1 is a
test-fixture defect in the way the older workbook is constructed. Fixing the anchor lookup
alone will not make #1 pass; fixing the fixture alone will make #1 pass (the anchor repair
still no-ops, but the test does not re-check the anchor), while #2 needs the anchor fix.

## 4. Shape ownership: the copy-name assumption is falsified

The live probe of the exact host operation (`Shape.Copy()` then `Worksheet.Paste()`) records:

```text
original name      : G-0123456789abcdef0123456789abcde1:bar
copy name          : G-0123456789abcdef0123456789abcde1:bar
original alt text  : GanttCreator.Owned.v1:618D93565845CFC4
copy alt text      : GanttCreator.Owned.v1:618D93565845CFC4
Excel version      : 16.0
Excel build        : 20625
```

An independent COM probe (two shape objects, paste, then enumerate) shows both entries with
the same name and tag; `Shapes.Item(name)` resolves the first entry and deletes it. Excel
preserves the custom name instead of appending ` (2)`.

The R9.4 work item records both premises as inferences that this live proof has now
falsified: "Excel shape names are unique within a worksheet" and "Excel's copy name is
`<survivorName> (<n>)` with n >= 2"
([`R9.4-shape-ownership-repair.md`](../work-items/R9.4-shape-ownership-repair.md), lines
678–680), with the decision rule that the arm must not ship until the observed form is
frozen (lines 619–621).

The production proof requires the suffix:

- [`ShapeOwnershipClassifier`](../../src/GanttCreator.Core/ConfigIntegrity/ShapeOwnershipRepair.cs)
  lists the five conditions at lines 56–73; condition 1 is the `"{survivorName} ({n})"`
  form, parsed by `TryParseCopyName` at lines 246–277.
- A same-name copy has no `" ("` separator, so it never becomes a candidate. Independently,
  the survivor-uniqueness rule (lines 117–134 and 181–186) rejects any name carried twice,
  so even a loosened parser could not select a survivor by name.

Latent severity: [`ExcelShapeWriter.DeleteDuplicateOwnedShape`](../../src/GanttCreator.Office/ExcelShapeWriter.Identity.cs)
(lines 55–118) resolves the target with `FindShapeByName(shapes, shapeName)` (line 94) and
checks only that the found shape's tag equals the survivor's. With two same-named shapes the
first entry is the survivor, so a finding that ever reached this method would delete the
**survivor**, not the copy. Any repair needs a positional identity (collection index) or a
copy path that produces a distinguishable name; this is a design change, not a parser edit.

This defect is R9.4, not R9.3. It does not block the R9.3 definition of done.

## 5. The four export harness failures

### 5.1 Status bar representation (Rows 01, 05, 07)

[`ExportCrashRecoveryMatrixTests.CaptureApplicationState`](../../tests/GanttCreator.Office.IntegrationTests/ExportCrashRecoveryMatrixTests.cs)
(lines 738–759) converts `Application.StatusBar` with `Convert.ToString`; the assertion helper
compares the two strings at line 769.

Live probe:

```text
initial type=System.Boolean text=[False]
after text type=System.String text=[Rendering the Gantt chart...]
after bool-false type=System.String text=[FALSE]
DisplayStatusBar=True
```

The product is behaving as designed:
[`ExcelApplicationStateScope.SetStatusBarText`](../../src/GanttCreator.Office/ExcelApplicationStateScope.cs)
(lines 164–197) captures the original value object and restores it; its comment already says
`StatusBar` "does not round-trip cleanly" (lines 177–182). Setting `StatusBar = False` restores
Excel's automatic text; the getter then reports the string `"FALSE"`. The snapshot helper is
representation-sensitive, so it fails on a semantically identical state. This is a harness
defect, not a product change.

### 5.2 Row 19 — the assertion targets the wrong field

[`AtomicPngFileWriter`](../../src/GanttCreator.Raster/AtomicPngFileWriter.cs) returns the
phrase "open in another program" in `ActionableMessage` (line 173) and a structural
`TechnicalRecord` (line 174) built by `Record` (lines 268–276):
`png-write stage=replace path=… exception=IOException hresult=0x80070020`. The test asserts
the human phrase against `TechnicalRecord` (line 358). The writer's record is correct for its
stated purpose; the test's field choice is wrong. The matrix row's own wording ("the writer's
technical record contains the locked-target fact") is satisfied by `hresult=0x80070020`.

### 5.3 Row 24 — the assertion contradicts R9.1

The writer aborts at the `png.write.before` checkpoint and returns
`PngWriteRefusal.Cancelled` (lines 64–67 and 242–253). The command maps that to
`ExportPngOutcome.CancelledOutcome`, whose `Refusal` is `null`
([`ExportPngCommand.cs`](../../src/GanttCreator.AddIn/ExportPngCommand.cs) lines 753–759).

R9.1 is explicit: "User presses Cancel at any checkpoint | `OperationCheckpointDecision.Cancelled`;
`ExportPngOutcome.CancelledOutcome`; no file, no clipboard write"
([`R9.1-cancellation-deadline.md`](../work-items/R9.1-cancellation-deadline.md) line 380).
R9.7 row 24 requires only the writer's `Cancelled`/`DeadlineExceeded` outcome
([`R9.7-crash-recovery-matrix.md`](../work-items/R9.7-crash-recovery-matrix.md) line 120).
Production matches both; the integration row's `ExportPngRefusal.WriteRefused` expectation
is the outlier. This is a test defect, not a product defect.

### 5.4 Row 26 — the injected restore failure is unreachable

[`OfficeFixture.InitializeAsync`](../../tests/GanttCreator.Office.IntegrationTests/OfficeFixture.cs)
sets `app.ScreenUpdating = false` for every test (lines 812–815; it also sets
`DisplayAlerts = false`).

[`ExcelApplicationStateScope.SuppressBooleanSetting`](../../src/GanttCreator.Office/ExcelApplicationStateScope.cs)
(lines 128–155) captures a restore only when the setting is currently `true`. With
`ScreenUpdating` already `false`, `SuppressScreenUpdating()` writes nothing and registers no
restore. `RestoreFailingScope.SetScreenUpdating` throws only when restoring `true`
([`ExportCrashRecoveryMatrixTests.cs`](../../tests/GanttCreator.Office.IntegrationTests/ExportCrashRecoveryMatrixTests.cs)
lines 905–917), so it is never called and `records` stays empty. The test's later assertion
that `ScreenUpdating` is `false` passes for the wrong reason. This is a harness defect: the
injection precondition (a setting that is on) is never established.

## 6. Fix ranking (not implemented)

Ranked by blast radius first, then by whether the fix unblocks the R9.3 definition of done.

| Rank | Fix | Type | Blast radius | R9.3 impact | Size |
| --- | --- | --- | --- | --- | --- |
| 1 | Make the checker and the repairer identify the plot anchor with `GanttWorkbookContract.IsPlotAnchorName` (or `Names.Item(localName)`), keeping the TypeOptions lookup on the workbook-scoped path | Product | Every integrity check and `Fix` pass; today every healthy workbook reports a false finding and `Fix` never clears it | Unblocks #2 | S — two lookups plus positive/negative unit tests |
| 2 | Rebuild the additive fixture from a real one-step-old state: stamp version 33 without deleting settings rows (or restore the table anchors after the deletes) | Test | One row | Unblocks #1 | S — test body change |
| 3 | Redesign the duplicate proof and delete path for host-preserved names (positional identity or a distinguishable copy name); do not merely loosen `TryParseCopyName` | Product | R9.4 duplicate repair; a naive fix can delete the survivor | None | L — needs a decision plus tests |
| 4 | Normalise automatic-status-bar representations in the snapshot helper (Boolean `False`, `"FALSE"`, null/empty all mean "no custom text") | Harness | Rows 01, 05, 07 | None | S — one helper |
| 5 | In Row 19, assert the phrase on `ActionableMessage` and/or `hresult=0x80070020` on `TechnicalRecord` | Test | Row 19 | None | XS |
| 6 | In Row 24, assert the documented silent `CancelledOutcome` plus the writer's `Cancelled`, keeping the residue checks | Test | Row 24 | None | XS |
| 7 | In Row 26, establish the injection precondition (`ScreenUpdating = true` before the scope, restored in `finally`) or inject on a setting the fixture leaves on | Harness | Row 26 | None | S |

R9.3 definition-of-done dependency: ranks **1 and 2** are both required. Rank 1 is also a
real product bug with the widest blast radius in the list. Rank 3 is the most serious product
defect after rank 1 but belongs to R9.4.

## 7. What is still unproven

- No live run of a genuine v33 workbook against the v34 additive upgrade. The success of the
  real layout is inferred from the fixed anchors, the 32-key count, and the COM probe, not
  from an end-to-end test.
- The anchor-lookup fix was not implemented, so it is unproven that `IsPlotAnchorName` clears
  the finding in a live workbook and that no other caller depends on the current `null`
  answer.
- `Name.Name`'s qualified form was probed on Excel 16.0 build 20625 en-US only. Another build
  or locale is not proven.
- The status-bar `False` → `"FALSE"` representation was probed on build 20625 only.
- Shape copy/paste name preservation was proven for one rectangle on build 20625. Grouped
  shapes, other shape types, and other Excel builds are unproven.
- No design exists yet for distinguishing two genuinely identical-named owned shapes; the
  current delete-by-name path has not been exercised with such a pair (the classifier stops
  before the delete).
- The additive writer's rollback after the overlap exception was not observed: the test fails
  at the refusal assertion before inspecting mutations, and the config sheet's post-rollback
  state was not captured.
- The gate's 136 passes were not audited for tests that silently depend on the anchor bug.
  `ConfigRepairIntegrationTests.Repair_restores_visibility_plot_anchor_and_typeoptions` is one
  known gap: it deletes the name first, so it only proves the `Names.Add` branch.
- Whether any production path relies on the current false `PlotAnchorDisagreement` (for
  example, a repair count) was not audited.

## 8. Explicit non-actions

- No failing test was weakened, skipped, or deleted.
- No product, test, work-item, `STATUS`, or skill file was changed.
- The only edits in this session are this record and two mechanical `:line` suffix removals
  in [`R9.2-live-error-log.md`](R9.2-live-error-log.md), which made
  `scripts/check-md-links.ps1` green again.
