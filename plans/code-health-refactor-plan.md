# Code-health refactor plan — behaviour-preserving

Status: **PLAN ONLY — nothing in this document authorises an implementation change.**
Scope: 16 files (9 production, 6 C# test files, 1 Pester script). Every phase below is a
**pure code-health refactor**: no behaviour change, no schema change, no new dependency, no
public API change, no analyzer suppression, no catch-and-ignore, no test deletion or
weakening, no threshold loosening.

Driving skill: `00-ponytail` (smallest diff that proves one behaviour, after reading the real
flow). Governing contract: [`AGENTS.md`](../AGENTS.md), [`docs/02-ARCHITECTURE.md](../docs/02-ARCHITECTURE.md),
entity contracts in [`docs/07-GANTT-ENTITY-GUIDE.md](../docs/07-GANTT-ENTITY-GUIDE.md), test
policy in [`docs/04-TEST-STRATEGY.md](../docs/04-TEST-STRATEGY.md).

## Non-negotiables this plan is bound by

- `Core` ([`src/GanttCreator.Core`](../src/GanttCreator.Core)) has **no** Office, Excel-DNA,
  SkiaSharp, clipboard, file-dialog, or UI dependency. Refactors of
  [`SceneBuilder.cs`](../src/GanttCreator.Core/Scene/SceneBuilder.cs) and
  [`GanttRowValidator.cs`](../src/GanttCreator.Core/GanttRowValidator.cs) must not add one.
- Scene-first: all positioning comes from the scene model; renderers consume, never recalculate.
  No refactor may move geometry out of the scene builders.
- One or more visible chart sheets plus exactly one `xlSheetVeryHidden` `_GanttCreatorConfig`.
  No refactor may change which sheet holds what.
- Deterministic identifiers, ordering, culture, time, and rounding. Any extracted helper must
  preserve the exact `StringComparer.Ordinal` / `GanttCatalogues` / rounding behaviour already
  at the call site.
- No analyzer suppression. The existing `#pragma warning disable IDE0060` sites in
  [`GanttRibbon.cs`](../src/GanttCreator.AddIn/GanttRibbon.cs:1480) — five single-line sites at
  :1480/:2045/:2118/:2153/:2310 plus one block at :1503 restored at :1525 — are the approved
  pattern and must be carried verbatim onto any moved member, with their written reasons.
- COM: Excel/PowerPoint calls on the STA/main thread; no `Task.Run` around COM; no chained proxy
  expressions; every proxy released through the ownership helper. The `internal virtual` COM
  accessors in [`ExcelConfigCatalogueWriter.cs`](../src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:1663)
  are the test seam and must keep their signatures.

## Method — how "behaviour preserved" is proven

For every phase the proof is the same three-part gate, run in order:

1. **Targeted tests** for the touched project(s) — `dotnet test <project>` (Core / Raster /
   Office.ContractTests / AddIn.Tests / Architecture.Tests) or `Invoke-Pester` for the script.
2. **`pwsh -NoProfile -File scripts/verify-quick.ps1`** (every-commit gate, accepts staged
   changes).
3. **`pwsh -NoProfile -File scripts/verify.ps1`** (branch-final gate, clean tree, after the
   last commit).
4. **Move-only diff review** — before committing, read the full `git diff` for the phase and
   confirm it is move-only: no changed literal, comparer, call order, condition, or default.
   A single changed character in a pinned string, `StringComparer`, `DateOnly`, rounding, or
   boolean condition is a stop condition. The golden scene tests
   (`GanttCreator.Raster.Tests` golden scene tests) and the architecture guards
   (`PlotGeometryAuthorityTests`, `SheetLayoutAuthorityTests`, `MetricTokenAuthorityTests`,
   `NoSheetActivationTests`, `RefreshOrchestratorAuthorityTests`,
   `StatusBarVisibilityAuthorityTests`, `ProtectionGuardFirstTests`) must stay green and are the
   named move-only tripwires for every phase.
5. **Update [`docs/STATUS.md`](../docs/STATUS.md)** in the same phase commit.

A phase is only "green and committable" when 1–4 pass with **identical test counts** to the
   recorded baseline (Phase 0). Any test-count change is a stop condition, not a success.
Golden images are **not** touched by this plan; if a phase appears to require a golden update,
that is a stop condition (golden updates need human review and a dedicated commit per
`04-test-strategy`).

## Evidence base (measured 2026-12-07)

| File | Lines | Key structural facts |
|---|---|---|
| [`src/GanttCreator.Core/Scene/SceneBuilder.cs`](../src/GanttCreator.Core/Scene/SceneBuilder.cs) | 1857 | static class, 16 methods; `TryBuild` at :358; `BuildFramePanelAndScene` :936 (~220 lines); `BuildLabels` :1288 (~200 lines); `BuildOverlaysAndMilestones` :775; `BuildDelineators` :1157; `BuildSplitters` :1788 |
| [`src/GanttCreator.Core/GanttRowValidator.cs`](../src/GanttCreator.Core/GanttRowValidator.cs) | 1345 | static class, 14 methods; `Validate` :50; `ValidateFields` :210 (~320 lines); `ClassifyCellState` :162; cross-row passes :918/:1053/:1136/:1248 |
| [`src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs`](../src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs) | 2033 | ~55 methods; 5 public `Write*` entry points (:107/:202/:399/:505/:765); ~16 `internal virtual` COM accessors :1663–2028 |
| [`src/GanttCreator.Office/ExcelGanttRowInserter.cs`](../src/GanttCreator.Office/ExcelGanttRowInserter.cs) | 1894 | primary constructor; `Insert` :80; many private helpers; COM-heavy |
| [`src/GanttCreator.Office/GanttRefreshOrchestrator.cs`](../src/GanttCreator.Office/GanttRefreshOrchestrator.cs) | 1783 | `Refresh` :265; `RunRefresh` :314 (~780 lines); ~12 trace/merge helpers :1099–1770 |
| [`src/GanttCreator.Office/ExcelWorkbookInitialiser.cs`](../src/GanttCreator.Office/ExcelWorkbookInitialiser.cs) | 1872 | primary constructor; init + repair paths; COM-heavy |
| [`src/GanttCreator.AddIn/GanttRibbon.cs`](../src/GanttCreator.AddIn/GanttRibbon.cs) | 2875 | ~200 members; every callback is a `public` thin overload delegating to an `internal static` overload (e.g. :88/:103, :1003/:1153); FIVE single-line `#pragma warning disable IDE0060` sites :1480/:2045/:2118/:2153/:2310 plus one block disable at :1503 restored at :1525 wrapping three getters |
| [`src/GanttCreator.AddIn/RibbonStateService.cs`](../src/GanttCreator.AddIn/RibbonStateService.cs) | 3833 | session singleton; cached `RibbonState`; many getters/setters; largest production file |
| [`src/GanttCreator.AddIn/ThemeSettingsForm.cs`](../src/GanttCreator.AddIn/ThemeSettingsForm.cs) | 3387 | WinForms `partial class`; UI construction + event handlers |
| [`tests/GanttCreator.Core.Tests/Scene/SceneBuilderTests.cs`](../tests/GanttCreator.Core.Tests/Scene/SceneBuilderTests.cs) | 2852 | one sealed class, large arrange/act scaffolding |
| [`tests/GanttCreator.Core.Tests/GanttRowValidatorTests.cs`](../tests/GanttCreator.Core.Tests/GanttRowValidatorTests.cs) | 2397 | one class, many `[Fact]`/`[Theory]` with repeated DTO builders |
| [`tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs`](../tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs) | 1598 | architecture guard tests over source text |
| [`tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs) | 1194 | `[Collection("diagnostics-service")]`; ribbon XML assertions |
| [`tests/GanttCreator.Office.ContractTests/ExcelSceneBuildRequestFactoryTests.cs`](../tests/GanttCreator.Office.ContractTests/ExcelSceneBuildRequestFactoryTests.cs) | 2166 | Moq PIA contract tests; repeated request/measurement builders |
| [`tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs`](../tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs) | 2360 | Moq PIA contract tests; repeated dependency fakes |
| [`scripts/ci-parity.Tests.ps1`](../scripts/ci-parity.Tests.ps1) | 1133 | Pester 6; CI-parity pins (W8/W11/W13/W14) |

## Phasing overview

```mermaid
flowchart TD
    P0[Phase 0 - Baseline capture, no code change] --> P1
    P1[Phase 1 - Test file grouping into partials, no behaviour] --> P2
    P2[Phase 2 - Shared test builders/fixtures, tests only] --> P3
    P3[Phase 3 - Core: split long private methods, pure move] --> P4
    P4[Phase 4 - Office: group COM accessors + long methods] --> P5
    P5[Phase 5 - AddIn: split god classes into partials by feature] --> P6
    P6[Phase 6 - Pester ci-parity: group + extract helpers] --> DONE[All gates green, identical test counts]
```

Each phase is green and committable with a Conventional Commit prefix (`test:` for Phases 1–2,
`refactor:` for Phases 3–6). **Phase 2 depends on Phase 1 landing first** — it reuses the
partial-file layout Phase 1 creates; Phases 3–6 are independent of each other's diffs and are
ordered by risk (lowest first).

**Every phase checklist (Phases 0–6) ends with the same two items:** (a) targeted tests plus
`verify-quick.ps1` green with identical counts to the Phase 0 baseline; (b) update
[`docs/STATUS.md`](../docs/STATUS.md) in the phase commit.

---

## Phase 0 — Baseline capture (no code change)

**Change:** none to product/test code. Record, in the commit message / PR body, the current
green evidence: `verify-quick.ps1` pass, per-project test counts, `verify.ps1` coverage
percentages. This is the yardstick every later phase must match.

**Why behaviour preserved:** no code touched.

**Acceptance:** the recorded counts exist and are reproducible.

**Risk/unknown:** none. If the tree is not already green, stop — a refactor cannot be proven
behaviour-preserving against a red baseline.

---

## Phase 1 — Test-file grouping (test-only, mechanical)

**Files:** the six C# test files. `ci-parity.Tests.ps1` is handled in Phase 6.

**Current health issue (evidence):** each target test file is a single very large class
(SceneBuilderTests 2852 lines, GanttRowValidatorTests 2397, ExcelSceneBuildRequestFactoryTests
2166, GanttRefreshOrchestratorTests 2360, ProtectionGuardFirstTests 1598, GanttRibbonXmlTests
1194). One class per file at this size makes navigation and review costly.

**Specific refactor:** convert each `public sealed class X` / `public class X` into
`public partial class X` and split the body across a small number of `partial` files by
subject area (e.g. `SceneBuilderTests.Spans.cs`, `SceneBuilderTests.Labels.cs`). **No member
is renamed, reordered in behaviour, added, or removed.** `[Collection]` attributes, using
directives, and nested types stay with the primary file. This is a pure file split.

**Why behaviour preserved:** partial classes compile to the identical type; no test logic
changes; xUnit discovery is unchanged (same class, same `[Fact]`/`[Theory]` members).

**Acceptance:** identical test counts per project; `dotnet test` green; `verify-quick.ps1`
green. `ProtectionGuardFirstTests` and `GanttRibbonXmlTests` must keep their collection /
source-text scanning behaviour byte-for-byte (they assert on source text, so a careless split
that changes line content could trip them — hence "no member moved across a `#if` boundary").

**Risk/unknown:** `ProtectionGuardFirstTests` scans source text; splitting **production**
files (later phases) could change what it sees — but this phase touches only test files, so
it is safe. Confirm no test asserts on its own file's line numbers.

---

## Phase 2 — Shared test builders/fixtures (test-only)

**Files:** [`SceneBuilderTests.cs`](../tests/GanttCreator.Core.Tests/Scene/SceneBuilderTests.cs),
[`ExcelSceneBuildRequestFactoryTests.cs`](../tests/GanttCreator.Office.ContractTests/ExcelSceneBuildRequestFactoryTests.cs),
[`GanttRefreshOrchestratorTests.cs`](../tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs),
[`GanttRowValidatorTests.cs`](../tests/GanttCreator.Core.Tests/GanttRowValidatorTests.cs).

**Current health issue (evidence):** repeated arrange scaffolding — `SceneBuildRequest`
construction and measured-grid setup in SceneBuilderTests; Moq `IWorksheetProtectionGuard`
/ reader / locator fakes in the Office contract tests; `GanttRowDto` builders in
GanttRowValidatorTests. Duplication is the code-health cost, not a behaviour defect.

**Specific refactor:** extract the repeated builders into one internal test helper per
project (e.g. `internal static class SceneRequestBuilders`, `internal static class
OrchestratorFakes`, `internal static GanttRowDto Row(...)`). Helpers are **new test-only
types**; no production type changes. Move (not rewrite) the duplicated construction into the
helper and call it from the existing tests.

**Why behaviour preserved:** helpers produce the exact same object graphs the inline code
produced; assertions are untouched; test count unchanged.

**Acceptance:** identical test counts; `dotnet test` green per project; `verify-quick.ps1`
green. Because this only adds test helpers and rewires call sites, the Core/Office contract
tests remain the proof.

**Risk/unknown:** a helper that subtly changes a default (e.g. a `StringComparer` or a
`DateOnly`) would change behaviour — mitigate by moving code verbatim, and by the unchanged
assertions catching any drift. Stop if any test must be edited to pass.

---

## Phase 3 — Core: split long private methods (pure move)

**Files:** [`SceneBuilder.cs`](../src/GanttCreator.Core/Scene/SceneBuilder.cs),
[`GanttRowValidator.cs`](../src/GanttCreator.Core/GanttRowValidator.cs).

**Current health issue (evidence):**
- `SceneBuilder.BuildFramePanelAndScene` spans ~:936–1156 (~220 lines) and
  `BuildLabels` ~:1288–1490 (~200 lines); the class is a 16-method static composer.
- `GanttRowValidator.ValidateFields` spans ~:210–531 (~320 lines) with ~30 locals.

**Specific refactor:** within each file, extract cohesive private static sub-steps out of the
long methods (e.g. `BuildFramePanelAndScene` → `BuildFrame`, `BuildPanel`, `AssembleScene`;
`ValidateFields` → `ValidateDatesBlock`, `ValidateStyleBlock`, `ValidateLabelBlock`). Each
extracted method is `private static`, takes the same locals as parameters, returns the same
values. **Hazard (named explicitly):** `ValidateFields` keeps its own `Add` delegate and
`hasError` local; the extracted blocks must **receive the parent's `Add` delegate as a
parameter** (or return `(issue, hasError)` deltas) so issue accumulation and the error flag
stay in the parent. An extracted block that builds its own `Add` or its own `hasError` would
silently drop or double-count validation issues — a behaviour change and a stop condition.
**No signature of a public member changes; no field/property is added to a public
type; no new Core dependency.** The scene-first contract is preserved because the extracted
methods still return scene primitives consumed by `TryBuild` in the same order.

**Why behaviour preserved:** pure extract-method; the sequence of builder calls and their
inputs/outputs is identical; determinism (ordinal comparers, catalogue defaults, rounding) is
carried unchanged into the extracted bodies.

**Acceptance:** [`SceneBuilderTests`](../tests/GanttCreator.Core.Tests/Scene/SceneBuilderTests.cs)
and [`GanttRowValidatorTests`](../tests/GanttCreator.Core.Tests/GanttRowValidatorTests.cs) green,
identical counts; `dotnet test tests/GanttCreator.Core.Tests` green; `verify-quick.ps1` green.
The scene golden-scene guards (`GanttCreator.Raster.Tests` golden scene tests) must remain
unchanged — no golden file is touched.

**Risk/unknown:** `SceneBuilder` is the scene authority; an extraction that reorders a builder
call would change geometry. Mitigation: move blocks verbatim, keep call order, and rely on the
golden scene tests + `PlotGeometryAuthorityTests` / `SheetLayoutAuthorityTests` architecture
guards. Stop if a golden test fails (do not regenerate goldens here).

---

## Phase 4 — Office: group COM accessors + split long methods (pure move)

**Files:** [`ExcelConfigCatalogueWriter.cs`](../src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs),
[`ExcelGanttRowInserter.cs`](../src/GanttCreator.Office/ExcelGanttRowInserter.cs),
[`GanttRefreshOrchestrator.cs`](../src/GanttCreator.Office/GanttRefreshOrchestrator.cs),
[`ExcelWorkbookInitialiser.cs`](../src/GanttCreator.Office/ExcelWorkbookInitialiser.cs).

**Current health issue (evidence):**
- `ExcelConfigCatalogueWriter` mixes 5 public `Write*` flows with ~16 `internal virtual` COM
  accessors (:1663–2028) in one 2033-line file.
- `GanttRefreshOrchestrator.RunRefresh` spans ~:314–1098 (~780 lines), with ~12 trace/merge
  helpers below it.
- `ExcelGanttRowInserter` (1894) and `ExcelWorkbookInitialiser` (1872) are large COM-heavy
  classes.

**Specific refactor:**
1. **Group, do not move, the COM accessors** in `ExcelConfigCatalogueWriter` into a clearly
   delimited `#region` **inside the existing file only** — signatures unchanged, `internal
   virtual` seam preserved for the Moq contract tests. **NEW files under
   `src/GanttCreator.Office` are forbidden:** a new Office partial file fails
   `Every_office_source_file_is_classified`
   ([`ProtectionGuardFirstTests.cs`](../tests/GanttCreator.Architecture.Tests/ProtectionGuardFirstTests.cs:701)),
   which requires every Office source file to be classified. The same no-new-file rule applies
   to `ExcelGanttRowInserter`, `GanttRefreshOrchestrator`, and `ExcelWorkbookInitialiser`:
   region-group and extract-method **within the existing files only**.
2. **Extract sub-steps from `RunRefresh`** into `private` methods (read → validate → measure →
   build request → reconcile → report), preserving the exact order and the `try/finally`
   state save/restore (ADR-0020) and the trace calls.
3. Apply the same extract-method discipline to the largest private helpers in
   `ExcelGanttRowInserter` / `ExcelWorkbookInitialiser`.

**Why behaviour preserved:** pure extract-method / regroup; the COM call order, the
`ScreenUpdating`/`EnableEvents`/`DisplayAlerts`/status-bar/selection save-restore, and the
trace output are unchanged; no proxy is chained or newly owned (the ownership helper is
untouched).

**Acceptance:**
[`ExcelSceneBuildRequestFactoryTests`](../tests/GanttCreator.Office.ContractTests/ExcelSceneBuildRequestFactoryTests.cs),
[`GanttRefreshOrchestratorTests`](../tests/GanttCreator.Office.ContractTests/GanttRefreshOrchestratorTests.cs)
and the relevant `GanttCreator.Office.ContractTests` suites green, identical counts;
`dotnet test tests/GanttCreator.Office.ContractTests` green; `verify-quick.ps1` green.
Architecture guards (`RefreshOrchestratorAuthorityTests`, `ChartLookupSingleAuthorityTests`,
`StatusBarVisibilityAuthorityTests`, `NoSheetActivationTests`) must stay green.

**Risk/unknown:** `RunRefresh` is the orchestrator's authority; an extraction that reorders a
COM call or drops a `finally` would change host state. Mitigation: move verbatim, keep the
`try/finally` envelope, rely on the contract tests + architecture guards. Live-Excel
behaviour is **not** re-proven here (that is `verify-office.ps1`, human host, out of scope for
a code-health refactor) — record as deferred.

---

### Pre-Phase-5 source-text audit (finding 5)

Before Phase 5, confirm the partial split does not change any source-text match. The
architecture tests that read `src/GanttCreator.AddIn` source text are:

- **Directory-enumerating** (scan every `*.cs` under `src/GanttCreator.AddIn` and assert a
  syntax property): [`NoSheetActivationTests`](../tests/GanttCreator.Architecture.Tests/NoSheetActivationTests.cs),
  [`PlotGeometryAuthorityTests`](../tests/GanttCreator.Architecture.Tests/PlotGeometryAuthorityTests.cs),
  [`MetricTokenAuthorityTests`](../tests/GanttCreator.Architecture.Tests/MetricTokenAuthorityTests.cs),
  [`SheetLayoutAuthorityTests`](../tests/GanttCreator.Architecture.Tests/SheetLayoutAuthorityTests.cs),
  [`RefreshOrchestratorAuthorityTests`](../tests/GanttCreator.Architecture.Tests/RefreshOrchestratorAuthorityTests.cs),
  [`StatusBarVisibilityAuthorityTests`](../tests/GanttCreator.Architecture.Tests/StatusBarVisibilityAuthorityTests.cs),
  [`PortHygieneTests`](../tests/GanttCreator.Architecture.Tests/PortHygieneTests.cs). These are
  **safe** for a partial split: the moved code is byte-identical, so each property (no
  `Activate`, no plot-bounds derivation, no interop type name, and so on) still holds and the
  new partial files introduce no new violation — confirm by running the suite after the split.
- **Named-file readers** (read one specific file): `AddInHostTeardownGuardTests`
  (`AddInHost.cs`), `RefreshOrchestratorAuthorityTests` (`RefreshSheetCommand.cs`),
  `StatusBarVisibilityAuthorityTests` (`TypeChangeHealCommand.cs`), `DebugHookGuardTests`
  (`DebugForceFailure.cs`, `DebugForceRibbonState.cs`), `PasteClipboardReadOrderTests`
  (`_commandFile`), `StagingCommandProtectionReleaseTests` (`CopyEditableCommand.cs`,
  `SendToPowerPointCommand.cs`). **None of these read `GanttRibbon.cs`, `RibbonStateService.cs`,
  or `ThemeSettingsForm.cs`**, so the Phase 5 split cannot change their matches.
- `GanttRibbonXmlTests` asserts the ribbon XML (unchanged); `ProtectionGuardFirstTests` scans
  Office source (untouched by Phase 5).

Conclusion: no architecture test reads the three Phase-5 files' source text by name, and the
directory scanners assert content properties, so the partial split is confirmed not to change
matches. Re-run `dotnet test tests/GanttCreator.Architecture.Tests` after the split to prove it.

## Phase 5 — AddIn: split god classes into partials by feature (pure split)

**Files:** [`GanttRibbon.cs`](../src/GanttCreator.AddIn/GanttRibbon.cs),
[`RibbonStateService.cs`](../src/GanttCreator.AddIn/RibbonStateService.cs),
[`ThemeSettingsForm.cs`](../src/GanttCreator.AddIn/ThemeSettingsForm.cs).

**Current health issue (evidence):** the three largest production files (2875 / 3833 / 3387
lines). `GanttRibbon` is ~200 members of `public` thin-overload → `internal static` overload
pairs; `RibbonStateService` is a session-singleton god object; `ThemeSettingsForm` is a
WinForms `partial class` mixing UI construction and handlers.

**Specific refactor:**
- `GanttRibbon`: keep the class `public`, mark it `partial`, and split the callback pairs into
  `partial` files by ribbon group (Diagnostics/Log, Add/Edit, View, Export, Theme/Title). The
  `public` overloads and their `internal static` counterparts move together. **Pragma inventory
  (verified):** FIVE single-line `#pragma warning disable IDE0060` sites at :1480 / :2045 /
  :2118 / :2153 / :2310 (each restored on the following line), each travelling with its
  `OnTimeScaleChange` / `OnDateLabelChange` / `OnMarginChange` / `OnDescriptionLabelChange` /
  `OnCustomStyleChange` member, PLUS one **block** `#pragma warning disable IDE0060` at :1503
  restored at :1525 that wraps **three getters**. The :1503/:1525 disable/restore and the three
  enclosed getters **must move as ONE unit into the same partial file** — never split the block
  from its getters. Every pragma keeps its written reason verbatim.
- `RibbonStateService`: split into `partial` files by responsibility (state getters, command
  settings, workbook events, column visibility), no member behaviour change.
- `ThemeSettingsForm`: split the existing `partial` into `ThemeSettingsForm.cs` (construction)
  + `ThemeSettingsForm.Handlers.cs` (event handlers), no control renamed.

**Why behaviour preserved:** partial split keeps the public surface identical (same public
signatures, same attributes); no callback logic changes; `GetCustomUI` / `OnLoad` contracts
unchanged; the `ComVisible(true)` attribute stays on the class.

**Acceptance:** [`GanttRibbonXmlTests`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs)
green (it asserts the ribbon XML, which is unchanged), the `GanttCreator.AddIn.Tests` suite
green with identical counts, `dotnet test tests/GanttCreator.AddIn.Tests` green,
`verify-quick.ps1` green. Architecture guards (`AddInHostTeardownGuardTests`,
`StatusBadgeVisibilityAuthorityTests` if present) stay green.

**Risk/unknown:** `GanttRibbonXmlTests` and `ProtectionGuardFirstTests` read source text; a
partial split changes file layout but not member text, so they should be unaffected — verify.
`ThemeSettingsForm` is UI; no automated UI test proves it, so the proof is "no member moved
across a `#if`/region boundary and the file still compiles with analyzers as errors". Record
the WinForms visual behaviour as deferred to manual.

---

## Phase 6 — Pester `ci-parity` grouping + helper extraction (script-only)

**File:** [`scripts/ci-parity.Tests.ps1`](../scripts/ci-parity.Tests.ps1).

**Current health issue (evidence):** 1133-line Pester file carrying the W8/W11/W13/W14 CI-parity
pins; repeated `Get-CiStepBlock` / parse scaffolding.

**Specific refactor:** group `Describe` blocks by gate (W8 anti-inline, W11 tool-pin
single-source, W13 PSSA delegation, W14 dotnet-test target) and extract repeated parse
assertions into local `function` helpers. **The pinned strings themselves must not change** —
`ci-parity` asserts exact filter strings and workflow text, so any pin edit is a stop condition.

**Why behaviour preserved:** Pester discovery is by `Describe`/`It`; grouping and helper
extraction do not change which assertions run or their expected values.

**Acceptance:** `Invoke-Pester scripts/ci-parity.Tests.ps1` green with identical test count;
`pwsh -NoProfile -File scripts/verify-quick.ps1` green (it runs the script gate).

**Risk/unknown:** the pins are exact-match; a helper that reformats a pinned literal would
fail the gate — which is the intended tripwire. Do not "fix" a pin to make it green; stop.

---

## Global exclusions (apply to every phase)

- No behaviour change, no workbook-schema change, no export-fidelity change.
- No new production dependency; no new Office permission; no signing change.
- No public API change (public signatures, attributes, and namespaces are frozen).
- No analyzer suppression beyond carrying the existing single-site `#pragma` verbatim.
- No catch-and-ignore, no `Thread.Sleep`, no `Task.Run` around COM.
- No golden-image regeneration; no test deletion or threshold loosening.
- No opportunistic refactor of neighbours outside the named files.

## Verification gates per phase

| Gate | Command | Applies to |
|---|---|---|
| Targeted tests | `dotnet test <project>` / `Invoke-Pester <script>` | every phase |
| Every-commit | `pwsh -NoProfile -File scripts/verify-quick.ps1` | every phase |
| Branch-final | `pwsh -NoProfile -File scripts/verify.ps1` | after the last commit |
| Doc links | `pwsh -NoProfile -File scripts/check-md-links.ps1` | if a `docs/` link is touched |
| Skill drift | `pwsh -NoProfile -File scripts/check-cline-skills.ps1` | only if a skill/doc changes (not expected here) |
| Live Excel | `pwsh -NoProfile -File scripts/verify-office.ps1` | **Not run** — human host; deferred |

## Stop conditions (per AGENTS.md)

Stop and ask the human if: a phase would change a public signature or the workbook schema; a
test count changes; a golden test fails; `ProtectionGuardFirstTests` / `GanttRibbonXmlTests`
source-text assertions break; a pin in `ci-parity` would need editing; or the same failure
persists after two evidence-led fixes.