# Test strategy


<!-- SKILL-SUMMARY:START -->
Test layers, per-project coverage policy, the Core/raster/Office test
catalogues, golden-image process, and the flaky-test policy.

Do not get wrong:
- "Cover the whole codebase" means every production component has an
  appropriate automated or explicitly recorded host test — it does
  NOT mean chasing a 100% line-coverage number.
- Golden image updates require human review, a stated reason, and a
  dedicated commit — never bundled with unrelated behaviour changes.
- Office integration tests are tagged `OfficeIntegration`, serialize
  access, start from clean fixtures, and clean up in `finally`.
- Test observable behaviour, not private method implementation; Core
  and scene/layout tests must be deterministic and parallel-safe.
<!-- SKILL-SUMMARY:END -->

<!-- SKILL-TOOLS:START -->
- `dotnet_test` — run tests and report coverage; the primary tool for every test-layer obligation.
- `dotnet_build` — verify the solution builds before running tests.
- `dotnet_packages` — check for outdated/vulnerable NuGet packages.
- `vscode-mcp__get_diagnostics` — get compiler-grade diagnostics faster than `tsc --noEmit` / raw build.
- `ast_grep_search` — find anti-patterns (`Thread.Sleep`, arbitrary delays, catch-and-ignore) across the codebase.
- `search_codebase` / `grep_files` — trace acceptance criterion IDs to specific test names (traceability map).
- `combined-mcp-server__run_commands` with `scripts/verify-quick.ps1` / `scripts/verify.ps1` — the authoritative local gates.
<!-- SKILL-TOOLS:END -->

## Test objective

Testing must prove the domain and rendering logic without Office, then prove the thin Office adapters on a controlled Windows machine. Test observable behaviour, not private method implementation. Core and scene/layout tests must be deterministic and parallel-safe. “Cover the whole codebase” means every production component has an appropriate automated or explicitly recorded host test; it does not mean pursuing a misleading 100% line-coverage number.

## Test layers

| Layer | Runs where | Purpose | Release expectation |
| --- | --- | --- | --- |
| Core unit/property | any `.NET 10` runner | validation, date math, lanes, scene geometry, ordering | every commit |
| Raster unit/golden | pinned Windows runner | exact pixels, fonts, crop, PNG metadata | every PR |
| Office contract | Windows, no live Office where possible | calls and state transitions through fakes/adapters | every commit/PR |
| Architecture | build runner | dependency direction, naming/tagging constraints | every commit |
| Office integration | dedicated Windows machine with supported Office | real Excel-DNA, Excel shapes, clipboard, PowerPoint | phase exit and release; nightly if available |
| Manual visual/accessibility | controlled reference machine | human judgement and Office UI behaviour | relevant phase exit/release |
| Performance/reliability | reference machine | budgets, repeated transfers, leaks/hangs | phase exit/release |

## Coverage policy

**The Office and AddIn targets are ceilings for host-free tests, not floors to push past.** A large share of the uncovered lines in the Office adapters are the *bodies of their own `internal virtual` seams* - `TryFindTable`, `TryBuildColumnMap`, `TryReadBody`, `GetSheetAt`/`GetTableAt`/`GetColumnAt`, `GetListRows`/`GetListRowCount`, `ReadHiddenFlag`/`SetRowHidden`, and the private indexer wrappers. The contract-test subclass overrides exactly those members, which is how every decision above them becomes reachable without Excel; their real COM traversal is what `verify-office.ps1` exercises on a live host. Raising a below-target figure by contract tests would mean deleting the overrides and asserting Moq against an indexer Moq cannot express, so a below-target class in this layer is not automatically a test gap - classify the uncovered lines as decisions or as seam bodies before writing a test.

**Why the seam bodies are accepted rather than faked (evidence, not preference).** Three defects have shipped from this layer, and every one was found by the live gate and none by a contract test: `ExcelParentChildMutator.GetCellAt` used the two-argument `Range` indexer that Excel refuses with `COMException 0x800A03EC`, so Promote and Demote always failed; the R2.7 crash was a one-based `Value2` matrix read; the label clipping was a measured-versus-rendered font mismatch. The failure mode is loud (a `COMException` at first use), not silent data damage, which is what makes a gate an adequate control. Two rubber-stamp doubles are already on record as the alternative that does not work - `FakeRowHeightNormaliser` discarded the heights it was given, so a hardcoded 15/6/6 passed every refresh test, and `FakePanelGridMeasurement` ignored the requested column set, so a live-refused column list passed. Contract-test ceilings measured 2026-11-03, to be read as baselines rather than gaps: `ExcelStyleKeyWriter` 60.0%, `ExcelPanelGridMeasurement` 75.6%, `ExcelWorkbookInitialiser` 86.2%, `ExcelParentChildMutator` 89.2%, `ExcelConfigCatalogueWriter` 93.0%, `GanttRefreshOrchestrator` 97.1%. (`ExcelAddChildMutator` was on this list at 50.8%; R5.16 removed it.)

Initial thresholds are deliberately strict in deterministic code and realistic at external boundaries:

| Project | Line | Branch | Additional gate |
| --- | ---: | ---: | --- |
| `GanttCreator.Core` | 95% | 90% | mutation score at least 80% on changed Core code |
| `GanttCreator.Raster` | 90% | 85% | approved representative golden images |
| `GanttCreator.Office` | 80% | 70% | Office contract matrix plus live-host tests |
| `GanttCreator.AddIn` | 75% | 65% | Ribbon XML/callback and command-boundary tests |

Exclude only generated interop/build files and trivial assembly metadata. Never exclude a file because it is difficult to test. A threshold change requires an ADR or explicit pull-request approval with evidence.

Coverage is measured from one merged report, never from a single per-project file. The test command writes one Cobertura file per test project, and each file holds only the classes that project executed, so a package appears in several files with partial rates: the Core test project's file alone reports `GanttCreator.Core` at 0.28% line, while the union of every file is ~97%. [the merge script](../scripts/coverage-report.ps1) produces that union with ReportGenerator, whose version is pinned in [the tool pin file](../scripts/tool-versions.psd1) (W11), and excludes generated compiler sources under `obj/` because output such as RegexGenerator code is machine-written and no test can reach it. The collection directory is emptied before each run: a report left by an earlier run adds covered lines the current tree no longer has, which would describe two builds at once. "Best file wins" is not an acceptable substitute - it under-reports, because a class covered only by another project's run is invisible to every file that did not execute it.

Coverage is a floor, not proof. Review changed lines, branches, fault paths, and assertions. Run mutation testing on Core weekly or before release; do not burden every small local commit with a full mutation run.

## Core test catalogue

### Validation and schema

- required/missing/duplicate columns;
- blank, duplicate, and stable IDs;
- supported/unknown event type;
- span with blank date, reverse dates, and one-day range;
- point event with one or conflicting dates;
- whitespace and Unicode text;
- duplicate stack positions and missing lane;
- events entirely/partly outside plot range;
- all errors returned in stable row/field order;
- workbook 1900 date system; 1904 either supported and tested or rejected explicitly;
- date values around Excel's invalid/edge serial values.

### Time and geometry

- first/last day and inclusive-finish policy;
- leap day, month/year boundary, very long programme;
- identical start/finish, zero plot width, invalid values;
- date-to-point and point-to-date boundary behaviour;
- lane order independent of input enumeration order;
- `StackIndex` layout for one, two, and many events;
- clipping at left/right/top/bottom;
- labels at each placement, overflow, and collision policy;
- stable primitive IDs and z-order;
- no NaN, Infinity, or negative-size primitive;
- deterministic scene serialization from shuffled input and repeated runs.

Use generated/property tests for invariants such as: valid dates map monotonically; clipping never expands bounds; render order is stable; all emitted geometry remains inside allowed scene bounds except intentional label overflow.

## Numeric, configuration, and suppression tests

These apply across all layers and are required in addition to the
domain-specific catalogue above. See also `docs/08-TEST-CHECKLIST.md`.

### Numeric code

- Culture-roundtrip: tests must set `CurrentCulture` to a comma-decimal
  culture (e.g. `de-DE`) before invoking any public method that parses,
  formats, or converts numeric values, and assert the exact output /
  parsed value. Production methods must not be required to modify ambient
  culture.
- Non-finite inputs: `double.TryParse` consumers must test `NaN`,
  `+Infinity`, `-Infinity`, and overflowed exponents (`"1e999"`).
- Every `double`/`float` to `int` cast must be guarded by `IsFinite` and a
  range check; tests cover each violation.

### Configuration and schema files

- Machine-readable config (JSON, YAML, RibbonX) must have an architecture
  test validating structure on every commit. For `.vscode/tasks.json`:
  assert the VS Code `{ version, tasks }` object form, that every `dependsOn`
  label resolves to a task, and that dependency ordering is correct.

### Build pipeline traceability

- Every test that reads from `bin/` or `publish/` must be traceable to a
  step in `verify-quick.ps1` / `verify.ps1` that produces that artifact. The
  guarantee is documented in the work item, not assumed by the test.
- Enforced automatically: every `tests/**/*.cs` that references `bin/` or
  `publish/` must carry a `// artifact-source: <step-name>` marker
  comment. `tests/GanttCreator.Architecture.Tests/ArtifactSourceMarkerTests`
  asserts the rule on every commit. See "Artifact-source markers (W10)" in
  `docs/05-GIT-QUALITY.md` for the rationale and the marker format.

### Gate integrity (W-13)

A gate that reports PASS while its target failure exists is the most
expensive defect class: the CI badge turns green, the PR is approved,
and the defect ships to production. The PSScriptAnalyzer step in
`verify-quick.ps1` was blind for the entire R0.8 round because
`Invoke-ScriptAnalyzer -EnableExit` calls `exit` from inside a function,
and the parent process's `$LASTEXITCODE` is not updated when the cmdlet
runs inside a Tee/ForEach pipeline in `Invoke-Step`. Every script gate
that runs in a pipeline must obey three rules:

- **Capture, then judge, in the same scope.** Call the gate cmdlet,
  store its findings in a local variable, and decide in that same block
  whether to `Write-Error; exit 1`. Do not rely on `-EnableExit`,
  `throw`, or any function-level exit signal to propagate through a
  pipeline.
- **No-silent-pass on empty input.** A clean analysis of a discovered,
  non-trivial input may PASS with zero findings; that is the normal good
  result. The gate must FAIL — with an actionable error message, never a
  silent PASS — only when input discovery yields no files or items to
  check, because an empty scan proves nothing about the target. Concrete
  examples in the repo: `check-md-links.ps1` fails when its scan finds
  zero markdown files; `test-scripts.ps1` fails when no test files are
  discovered or a discovered file contains zero tests. Enforced by
  `scripts/step-parity.Tests.ps1` (W9) and `scripts/ci-parity.Tests.ps1`
  (W8).
- **Positive-control test for every gate.** Every `Invoke-Step` that
  reports PASS must have a Pester test that proves the step would
  FAIL on a synthetic failure input. `scripts/pssa-gate.Tests.ps1` is
  the worked example: it constructs a fixture with a known PSSA
  warning, runs the analyzer through the same capture-then-judge path
  the gate uses, and asserts the findings are returned. A future
  regression that makes the step blind again fails this test.

### Step-parity (W9)

Every verify script's `.DESCRIPTION` block numbers the steps it runs.
The numbers and the actual `Invoke-Step` calls must agree. A drift
between the two is a docs/code defect that lies to the reader about
what the gate does. The contract is enforced by
`scripts/step-parity.Tests.ps1`:
- The number of `Invoke-Step '...' { ... }` calls equals the count of
  numbered lines in the `.DESCRIPTION` block.
- The names are non-empty and unique.
- Both verify-quick.ps1 and verify.ps1 carry this property.

### Script-test runner (W15)

`scripts/test-scripts.ps1` runs every `scripts/*Tests.ps1` file in parallel
runspaces and judges the aggregate with `Get-ScriptTestGateVerdict`
(`scripts/verify-helpers.ps1`). Measured 2026-11-12 on 8 logical processors,
16 files / 288 tests: ~142 s sequential, 129.8 s at 8 workers, 92.8 s at 4, and
64.4 s inside `verify-quick` at the shipped default.

- The default throttle is 4, or the processor count when lower. Oversubscribing
  is slower, because the files are process-spawn bound rather than CPU bound.
- Each file's output is buffered inside its runspace and printed in discovery
  order after the run, so the report is deterministic even though completion
  order is not.
- `-Serial` runs one file at a time with Pester's Detailed output, for
  diagnosing an order-dependent or contended failure. It reaches the same
  verdict through the same judge.
- The judge is tested in-process (`scripts/test-scripts.Tests.ps1`) because a
  verdict test that spawns Pester per case costs more than the gate it proves.
  Two end-to-end tests keep the runner wired to that judge.
- A per-test fixture that spawns a child process is affordable only when the
  file's own tests are fast; prefer proving a verdict through a helper over
  running the whole gate again.

### NoWarn scope

- Test-only suppressions (CA1707, IDE0011) must live in
  `tests/Directory.Build.props`, never in the root `Directory.Build.props`.
  An architecture test asserts this on every commit.

## Excel shape contract tests

The renderer talks to narrow fake adapters in most tests. Assert the observable Office operation sequence and values:

- exact shape type, name, ownership tag, and stable scene ID;
- point geometry within the documented COM tolerance;
- fill/stroke/font/alignment/pattern properties;
- group membership and child order;
- z-order application;
- create/update/delete reconciliation;
- unowned shape and cell preservation;
- state-scope restoration after each injected exception;
- temporary export cleanup after each creation/copy/grouping failure point;
- no extra worksheet creation;
- no mutation when validation has blocking errors.

Contract fakes must be small and behaviourally faithful. Do not build a complete fake Excel object model.

## Raster tests

### Exact metadata and dimensions

For every export-unit case assert:

- requested width parsing;
- calculated height and rounding;
- exact IHDR pixel width/height;
- `pHYs` values of 11811 pixels/metre on both axes with metre unit;
- valid PNG chunk lengths and CRC;
- exact crop bounds and selected background;
- safety rejection before allocation for excessive dimensions.

### Golden images

Maintain a small baseline set:

1. primitive shapes/lines/z-order;
2. text alignment and clipping;
3. hatches and critical overlays;
4. representative construction-delay Gantt;
5. multiple same-lane events, same-date milestones, and delineators;
6. narrow and wide aspect ratios.

Each baseline has:

- a textual/JSON scene fixture;
- pinned renderer, OS, culture, DPI, font family, font version, and antialias settings;
- an exact-pixel region test for hard geometry;
- a documented small perceptual tolerance only for text antialiasing if exact text pixels are unstable;
- a human-approved reference image.

Never regenerate baselines automatically in CI. A baseline update is a separate commit whose message states why every changed image is correct.

## Office integration harness

GitHub-hosted runners do not provide desktop Office. Use a controlled self-hosted Windows test machine or VM with a licensed, supported Microsoft 365 installation.

Harness rules:

- run tests in a non-interactive batch only when Office automation is supported by the test environment; otherwise run an attended test command;
- serialize all tests in one collection;
- start from copied synthetic fixtures in a unique temporary directory;
- record Excel/PowerPoint version, bitness, locale, display scale, and test run ID;
- attach to or start Office only as specified by each test;
- detect and fail on modal dialogs rather than hanging;
- poll observable state with deadlines;
- close only test-owned workbooks/presentations/processes;
- collect logs and screenshots on failure;
- delete temporary files in `finally`, retaining failed evidence when configured.

Required live tests:

1. XLL loads, Ribbon XML is accepted, callbacks resolve, and shutdown completes.
2. Blank workbook initialises with one sheet and correct visible table/plot anchors.
3. Representative fixture renders expected owned shape types/counts/bounds/z-order.
4. Second refresh is idempotent and preserves an unowned sentinel shape/cell.
5. Save/reopen retains data/settings with one sheet.
6. Editable composition copies; pasted result is a group with editable children.
7. Temporary shapes are removed after success and injected failure.
8. `PasteSpecial(ppPasteShape)` returns the measured form — one `msoGroup` plus its flattened children — with a non-empty `ShapeRange` on the active slide.
9. PowerPoint transfer does not save, close, or kill user-owned content/application.
10. PNG export has exact size, aspect, crop, and density metadata.
11. Protected sheet, missing PowerPoint, busy clipboard, and unwritable path fail safely.
12. Twenty-five repeated refresh/copy/transfer cycles do not leave orphaned Office processes or steadily growing owned shapes.
13. The 25-transfer soak is a separate `TransferSoak` category, runs under the same owned-PID manifest and watchdog, and records process, handle, working-set, shape and residue counters with a measured deadline. It is a **one-off** body: no routine gate selects it, and it is run on demand when the transfer path is edited (owner ruling 2026-11-25).

> **Phase-7 gate split (2026-11-21).** The routine `verify-office.ps1` selects
> `Category=OfficeIntegration` and keeps its own deadline — 900 s since 2026-12-06
> (raised from 780 s on a measured 761.7 s suite and PowerPoint's 22–281 s host-stall
> spread). **Sharded 2026-12-12** (`plans/powerpoint-test-duration-diagnosis.md`): the
> default is now two sequential PowerPoint-isolated shards — `excel` (38 classes, ~591 s
> measured) then `powerpoint` (the six PowerPoint-driving classes, 241 s zero-lump to
> 469 s at four ~57 s lumps) — 900 s each, 1800 s total budget, never in parallel.
> `-ShardMode RoundRobin` remains the fallback partition and `-ShardCount 1` the legacy
> single shard; an explicitly bound `-DeadlineSeconds` overrides both isolated shards
> uniformly. The six-class list is pinned by a source-scan drift gate in
> `scripts/verify-office.Tests.ps1`, so a new PowerPoint-driving class fails
> `verify-quick.ps1` until it is listed. Revisit triggers: PowerPoint shard >600 s in
> two consecutive runs, any PowerPoint timeout, or Excel shard >750 s sustained. The 25-transfer soak is
> tagged `TransferSoak` **only** and runs through the dedicated
> `scripts/verify-transfer-soak.ps1` (created in R7.7) with its own measured deadline; a
> soak body that also carries `OfficeIntegration` is a defect because it would enter the
> routine gate. `PowerPointFixture` writes the same owned-PID manifest as `OfficeFixture`
> and closes/quits only a host it started.
>
> **The soak is on demand, not a standing step (owner ruling 2026-11-25).** It is a
> one-off test: no routine gate and no release gate selects it, nothing schedules it, and
> it is called individually — through `verify-transfer-soak.ps1` or by filtering
> `Category=TransferSoak` — when the transfer path is edited. A change that touches
> PowerPoint transfer therefore owns running it, and the ruling is recorded here so a
> later session does not re-open "why the soak never runs in CI" as a gap.

> **What the routine gate's signals measure (2026-11-25).** The **leak gate is the
> application reference count**: `OfficeFixture` records what
> `Marshal.ReleaseComObject(_excel)` returned, a teardown above 0 fails the gate (`exit 7`),
> and a run in which no teardown reports a count fails closed (`exit 5`) because an
> unmeasured signal is not a zero signal. The **forced exit** is reported as Excel's
> residency, not gated as a leak: 68 live teardowns on that date released every proxy to
> 0 references and 46 of them still needed a kill, so the only verdict on it is the
> per-teardown ceiling of 1 (`exit 4`). The teardown wait is **3 s**, and it is a measured
> **floor**: a 1 s window was tried on 2026-11-25, cut the poll from 144.9 s to 68.7 s, and
> was rejected because the forced-exit count rose from **47 to 62 of 68** teardowns — fifteen
> processes that had been exiting within three seconds were being killed — and the run got
> slower (661.2 s to 731.2 s). The window's job is to let a real exit happen. The gate also
> proves its own coverage in
> **both** directions with `exit 6`: every discovered test must run in a shard, and nothing
> outside the discovered set may run. Names are compared only after canonicalisation,
> because the host lists a `[Theory]` as one row per data set
> (`Method(arg: value)`) while the trx also carries the bare method name. **`exit 6` also
> covers discovery itself**: when the host lists no tests the proof cannot run, so the gate
> fails rather than degrading to an unproven pass, and only the Pester harness may opt out
> with `-AllowUnprovenDiscovery`. The dedicated soak gate reads the same teardown record and
> applies the same reference-count verdict, because it is the only gate that performs 25
> transfers. The record also carries **setup** and **teardown** beside the body, and the gate
> prints a **phase signal** reconciling the three against the test processes' own clock: on
> 2026-11-25 the recorded fixtures owned 460.5 s of a 701.1 s process, but the first version of that line summed only the records and mislabelled the remainder. The host-free control (39 facts, 2,655 ms wall against 210 ms of test time) and the trx sum (650.2 s of 661.1 s) then showed the runner costs 10.9 s and the other 172.4 s is fixture time in bodies that write no teardown record. The line now prints the recorded fixtures, the runner-reported test time and the process clock, so the arithmetic is checkable without a probe. The routine set currently discovers **104 methods in 40 classes**, and the
> non-live Office harness (the host-free fixtures and trend evaluators) runs **39** facts in
> the every-commit gate.

> **The smoke subset (`OfficeSmoke`, 2026-11-25).** Eight classes carry `OfficeSmoke` **in
> addition to** `OfficeIntegration` — ShapeRender, StyleRender, TextRender, RefreshIdempotence,
> AutoRefreshTrigger, StagingLifecycle, AddRow and InitialiseSheet: the paths a typical change
> touches, reviewed against the entity guide's renderer-equivalence table. The trait is
> **class-level**, so a body added to one of those classes joins the subset without a second
> edit. `verify-office.ps1 -Smoke` runs `Category=OfficeSmoke` under a **420 s** bound; an
> explicit `-DeadlineSeconds` still wins. The category is derived once and read by discovery,
> the single-shard filter and the per-shard conjunction terms, because a literal left at
> discovery beside a smoke run filter would make the coverage proof report every non-smoke test
> as missing. The subset discovers **25 cases across 23 methods** (one method is a three-row
> Theory; discovery counts distinct methods, so its line reads 23 — it read 24/22 until the
> 2026-11-26 initialise-reset fact joined `InitialiseSheetIntegrationTests`). The full gate stays
> the release gate and is unchanged: a smoke pass is a fast signal, never a release verdict.

## Feature-to-test traceability

Every work item links acceptance criterion IDs to test names. Maintain this high-level map:

| Product requirement | Primary automated proof | Host/manual proof |
| --- | --- | --- |
| One user sheet | worksheet contract tests | save/reopen sheet-count test |
| Adjacent data and Gantt | anchor/layout tests | visual workflow |
| Planned/actual overlap | scene snapshots | Excel visual check |
| Critical child intervals | Core geometry tests | reference render |
| Multiple events per lane | ordering/stack tests | authoring workflow |
| Milestones | point-event tests | same-date visual check |
| Labelled delineators | line/label/bounds tests | full-height visual check |
| Editable clipboard group | composition/group contract | manual edit/ungroup |
| PowerPoint `ppPasteShape` | adapter outcome tests | live PasteSpecial test |
| 300-DPI PNG | dimension/chunk/golden tests | independent image inspection |
| Offline operation | dependency/network audit | disconnected acceptance run |

## Failure injection

Add controllable failure points around:

- worksheet read and validation;
- each application-state change;
- shape create/style/group/copy/delete;
- clipboard acquisition/format check;
- PowerPoint start/attach/paste/position;
- file dialog, temporary file, encode, metadata, move, and validation.

For every injected failure assert cleanup, preserved user content, restored application state, one user-facing error, and a useful technical record.

## Flaky-test policy

- A flaky test is a defect, not a test-suite characteristic.
- Do not add automatic multi-retry to unit, golden, or contract tests.
- A single bounded rerun may be used only to classify an Office-hosted failure, and both attempts remain in the evidence.
- Quarantine requires an issue, owner, expiry date, and replacement release gate. Quarantined tests do not count as passing.
- Fix synchronization by observing state, not increasing sleep durations.
- Never let a host-free test read ambient machine state. `ExcelDnaUtil.Application` resolves the
  **running** Excel instance, not only a real add-in host, so a test that reaches it passes or fails
  according to whether Excel happens to be open on the developer's machine. Inject the fact
  explicitly or put it behind an `internal virtual` seam, and never let a production member
  re-probe a static over a dependency that was already injected.

## Pull-request test evidence

Include a short block:

```text
Targeted: <command> — PASS/FAIL
Full verify: <command> — PASS/FAIL
Office integration: <command or Not run: reason>
Visual/golden: <baseline IDs or Not applicable>
Coverage: Core __/__ ; Raster __/__ ; Office __/__ ; AddIn __/__
Residual risk: <one sentence or None known>
```

Only observed output is reported.

## Pre-flight checklist

Before declaring a test gate green, run these tools and observe their output:

1. `dotnet_test` on the targeted project — must PASS.
2. `dotnet_build` in Release — must succeed (the gate that CI runs).
3. `combined-mcp-server__run_commands` with `scripts/verify-quick.ps1` — must PASS.
4. `vscode-mcp__get_diagnostics` on modified files — must show zero errors.
5. `ast_grep_search` for `Thread.Sleep` / `Task.Run` around COM in changed files — must find none.
6. `search_codebase` to confirm the changed test name is referenced by the work-item acceptance criterion (traceability).
