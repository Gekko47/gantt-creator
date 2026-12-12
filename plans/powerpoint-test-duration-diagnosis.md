# PowerPoint test duration diagnosis — live Office gate

Diagnosis only. No test or script was changed, and the full live gate was not re-run.
All timings below are either observed in archived TRX/log artifacts or labelled
`inference` with their basis. Sources: [`scripts/verify-office.ps1`](scripts/verify-office.ps1:72),
[`scripts/_artifacts/verify-office.txt`](scripts/_artifacts/verify-office.txt),
[`scripts/_artifacts/office-evidence/office-forced-kills-shard-0.log`](scripts/_artifacts/office-evidence/office-forced-kills-shard-0.log),
and the archived TRX files under [`scripts/_artifacts/office-evidence/`](scripts/_artifacts/office-evidence/office-20261211-153803675-office-shard-0.trx).

## Evidence ledger

### Facts (observed)

- The gate discovers 137 tests in 44 classes and runs them as one shard with a 900 s
  deadline: [`scripts/_artifacts/verify-office.txt`](scripts/_artifacts/verify-office.txt)
  records `gate discovered 137 test(s) in 44 class(es)`, `shard 0: 44 class(es), deadline 900 s`,
  then `TIMEOUT: shard 0 exceeded its 900 s deadline` and exit 6 via the coverage proof.
- The default shard count is 1 and the default deadline is 900 s:
  [`scripts/verify-office.ps1`](scripts/verify-office.ps1:47) and
  [`scripts/verify-office.ps1`](scripts/verify-office.ps1:100).
- The per-shard deadline is the total deadline divided by the shard count:
  [`scripts/verify-office.ps1`](scripts/verify-office.ps1:535). Shards run sequentially in a
  `for` loop, not in parallel: [`scripts/verify-office.ps1`](scripts/verify-office.ps1:550).
- The partition is round-robin over the sorted class list:
  [`scripts/verify-office.ps1`](scripts/verify-office.ps1:565). With one shard the filter is the
  exact category filter: [`scripts/verify-office.ps1`](scripts/verify-office.ps1:567).
- The 2026-12-06 measurement recorded in the script: the 113-body set measured 761.7 s, the
  green run 717.5 s, and one PowerPoint class measured 22 s to 281 s run over run in lumps of
  ~61 s: [`scripts/verify-office.ps1`](scripts/verify-office.ps1:72).
- The latest completed archived run,
  [`scripts/_artifacts/office-evidence/office-20261211-153803675-office-shard-0.trx`](scripts/_artifacts/office-evidence/office-20261211-153803675-office-shard-0.trx),
  contains 149 results (137 distinct methods, matching discovery), 148 passed, 1 not executed,
  summing to 1060.6 s of test duration. The same-day earlier run
  [`scripts/_artifacts/office-evidence/office-20261211-132107558-office-shard-0.trx`](scripts/_artifacts/office-evidence/office-20261211-132107558-office-shard-0.trx)
  sums to 877.1 s (147 results, 135 methods).
- Across 14 archived runs from 2026-12-02 to 2026-12-11 (111–149 results each), the
  [`PowerPointTargetDecisionIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:24)
  class sum is 51–58 s in zero-lump runs and rises by ~57 s per lump body: 110–111 s (1 lump),
  167–168 s (2), 226 s (3), 283 s (4). Lump bodies measure 61.7–62.1 s each and the lump moves
  between bodies run to run. Lump counts observed: 0 in 4 runs, 1 in 4, 2 in 3, 3 in 2, 4 in 2
  (plus one 111-result run at 88 s with no body over 30 s).
- In the latest run the four lump bodies are
  [`Two_presentations_resolve_the_active_deck_not_the_first_one`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:278) (61.9 s),
  [`A_read_only_presentation_is_refused_ReadOnlyPresentation`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:206) (61.9 s),
  [`The_standard_editing_view_is_measured_and_decided_consistently`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:302) (61.8 s),
  and [`Existing_power_point_with_an_active_slide_proceeds_and_attaches_without_a_start`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:69) (61.7 s).
  The other eight bodies in that class measure 3.3–6.5 s.
- The killed 2026-12-12 run left 88 Excel-fixture teardown records in
  [`scripts/_artifacts/office-evidence/office-forced-kills-shard-0.log`](scripts/_artifacts/office-evidence/office-forced-kills-shard-0.log):
  body sum 295.9 s, teardown sum 269.1 s, graceful-exit sum 214.6 s, with 70 of 88 records
  paying the full ~3.06 s graceful-exit grace before a forced kill. The log carries no
  timestamps, so no per-test wall-clock distribution can be computed from it.
- Tests execute sequentially: [`xunit.runner.json`](tests/GanttCreator.Office.IntegrationTests/xunit.runner.json:3)
  sets [`parallelizeAssembly`](tests/GanttCreator.Office.IntegrationTests/xunit.runner.json:3) and
  [`parallelizeTestCollections`](tests/GanttCreator.Office.IntegrationTests/xunit.runner.json:4)
  to false.
- Every PowerPoint body constructs a fresh fixture and a cold PowerPoint process:
  [`PowerPointFixture.Initialize`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:125)
  executes `new PowerPoint.Application()` at
  [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:128),
  then a windowed or windowless `Presentations.Add` at
  [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:140)
  and `Slides.Add` at [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:145).
  The production adapter independently executes `new PowerPoint.Application()` in
  [`AttachOrStart`](src/GanttCreator.Office/PowerPointTransferAdapter.cs:86) at
  [`PowerPointTransferAdapter.cs`](src/GanttCreator.Office/PowerPointTransferAdapter.cs:100).
- PowerPoint teardown closes decks, quits only a fixture-started host, releases proxies, runs
  two forced GC passes, then polls for process exit up to 10 s:
  [`DisposeAsync`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:693),
  [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:759),
  [`EnsureOwnedProcessesExitedAsync`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:853).
  The 10 s bound is recorded as costing ~0–1 ms in the measured send-to-PowerPoint bodies:
  [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:69).
- The adapter retry loop is bounded by attempt count (cap 3), never by a clock, and contains no
  sleep: [`PowerPointTransientRetryPolicy.cs`](src/GanttCreator.Office/PowerPointTransientRetryPolicy.cs:36),
  [`PowerPointRetryLoop.cs`](src/GanttCreator.Office/PowerPointRetryLoop.cs:64).
- The two historically identified ~61 s view reads are already guarded: the view is read only
  for a non-read-only deck with a window in
  [`ReadTargetAttempt`](src/GanttCreator.Office/PowerPointTransferAdapter.cs:226) at
  [`PowerPointTransferAdapter.cs`](src/GanttCreator.Office/PowerPointTransferAdapter.cs:318),
  and `View.Slide` only when the deck has a slide and the view is pasteable at
  [`PowerPointTransferAdapter.cs`](src/GanttCreator.Office/PowerPointTransferAdapter.cs:331).
  The read-only lump body in the latest run therefore cannot be explained by the guarded view
  read on that path.
- [`CopyAfterDeleteSpikeIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/CopyAfterDeleteSpikeIntegrationTests.cs:48)
  contains fixed measurement windows of 2 s and 10 s per cycle
  ([`CopyAfterDeleteSpikeIntegrationTests.cs`](tests/GanttCreator.Office.IntegrationTests/CopyAfterDeleteSpikeIntegrationTests.cs:65)),
  3 Excel cycles ([`CopyAfterDeleteSpikeIntegrationTests.cs`](tests/GanttCreator.Office.IntegrationTests/CopyAfterDeleteSpikeIntegrationTests.cs:57)),
  and 3 PowerPoint cycles ([`CopyAfterDeleteSpikeIntegrationTests.cs`](tests/GanttCreator.Office.IntegrationTests/CopyAfterDeleteSpikeIntegrationTests.cs:60)).
  Its three bodies measure a consistent 39.7 s / 19.2 s / 15.5 s across the December runs.
- The soak class is excluded from this gate: its single body carries the
  [`TransferSoak`](tests/GanttCreator.Office.IntegrationTests/PowerPointTransferSoakIntegrationTests.cs:78)
  category, runs 25 iterations with 15 attach iterations
  ([`PowerPointTransferSoakIntegrationTests.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointTransferSoakIntegrationTests.cs:61)),
  and is documented as running only through its own script:
  [`PowerPointTransferSoakIntegrationTests.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointTransferSoakIntegrationTests.cs:21).
- The Excel fixture pays a 3 s graceful-exit grace per teardown by default:
  [`OfficeFixture.cs`](tests/GanttCreator.Office.IntegrationTests/OfficeFixture.cs:131), with a
  30 s launch watchdog at [`OfficeFixture.cs`](tests/GanttCreator.Office.IntegrationTests/OfficeFixture.cs:733).
- One PowerPoint body in the latest run recorded a clipboard paste COM exception with HRESULT
  `0x800A03EC` in
  [`ShapeOwnershipRepairIntegrationTests.cs`](tests/GanttCreator.Office.IntegrationTests/ShapeOwnershipRepairIntegrationTests.cs:97)
  per the task background; that file's class measures 35.4 s over 5 tests in the latest TRX and
  is an Excel-fixture class, so the clipboard is a shared resource across both hosts.

### Inferences (labelled, with basis)

- The ~57 s lump excess is a single blocking COM call of ~60 s class, not accumulated small
  costs: lump bodies land at 61.7–62.1 s regardless of which body carries them, and the class
  sum is linear in lump count (55 + 57·L). Basis: 14 archived runs above.
- The blocking call is in the cold-activation / windowed-deck segment shared by all lump
  carriers, not in the guarded view reads: the read-only body lumps despite the guard at
  [`PowerPointTransferAdapter.cs`](src/GanttCreator.Office/PowerPointTransferAdapter.cs:318),
  and the script's own 2026-12-06 note identifies the only shared calls as a cold
  `new PowerPoint.Application` and a windowed `Presentations.Add`:
  [`scripts/verify-office.ps1`](scripts/verify-office.ps1:80). Confidence: medium — the exact
  line is not yet identified by any artifact.
- PowerPoint-driving tests are roughly one third of the latest run's duration but a minority
  of its tests (see inventory). The majority of the wall time is Excel-fixture bodies,
  dominated by per-test Excel launch plus the 3 s teardown grace. Basis: latest TRX class sums
  and the 88-record teardown log.

### Unknowns

- Which exact COM call blocks for ~60 s, and why it moves between bodies. No per-line timing
  exists in any artifact; the teardown log has no timestamps and PowerPoint fixtures write no
  teardown record (noted at [`scripts/verify-office.ps1`](scripts/verify-office.ps1:675)).
- Whether the lump count can exceed 4 in one run. Observed range is 0–4 over 14 runs; the
  distribution above is the only basis for projection.
- Why the 1060.6 s archived run completed despite the 900 s default deadline (a widened
  deadline or a direct `dotnet test` invocation is possible; the run's
  [`scripts/_artifacts/verify-office.txt`](scripts/_artifacts/verify-office.txt) was overwritten
  by the 2026-12-12 killed run).
- The split of the ~4.4 s non-lump PowerPoint body cost between process launch, deck creation,
  adapter reads, and teardown. No phase timing is recorded for PowerPoint fixtures.

## 1. Inventory

Counts are from the latest archived TRX (149 results, 137 methods, 44 classes), cross-checked
against the trait attributes in source. "PowerPoint-driving" means the body launches or
attaches to a real PowerPoint process via
[`PowerPointFixture`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:57) or
[`PowerPointTransferAdapter`](src/GanttCreator.Office/PowerPointTransferAdapter.cs:86).

| Class | Tests (results) | Drives PowerPoint? | Latest-run sum |
|---|---|---|---|
| [`PowerPointTargetDecisionIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:24) | 12 | Yes — all 12 (fixture decks or cold adapter start) | 283.3 s (55 s baseline + 4 lumps) |
| [`PowerPointTransferFailureIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointTransferFailureIntegrationTests.cs:29) | 4 | Yes — all 4 | 16.7 s |
| [`PowerPointPasteSpecialIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointPasteSpecialIntegrationTests.cs:36) | 2 | Yes — both (1 Excel+PowerPoint, 1 PowerPoint-only) | 15.7 s |
| [`SendToPowerPointIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/SendToPowerPointIntegrationTests.cs:29) | 2 | Yes — both (Excel+PowerPoint) | 23.9 s |
| [`CopyAfterDeleteSpikeIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/CopyAfterDeleteSpikeIntegrationTests.cs:48) | 3 | Mixed — 1 Excel+PowerPoint arm, 2 Excel-only arms | 74.4 s |
| [`ExportCrashRecoveryMatrixTests`](tests/GanttCreator.Office.IntegrationTests/ExportCrashRecoveryMatrixTests.cs:49) | 22 | Mixed — 1 PowerPoint body (row 12, 4.4 s), 1 skipped PowerPoint row, rest seam/Excel | 55.6 s |
| [`OfficeEnvironmentTests`](tests/GanttCreator.Office.IntegrationTests/OfficeEnvironmentTests.cs:18) | 2 | No — ProgID registration check only, no launch | 0.0 s |
| Remaining 37 classes | 102 results | No — Excel-only (or host-free rows) | 591.1 s |

Totals: 22 PowerPoint-driving tests in 6 classes (counting the one PowerPoint arm of
[`CopyAfterDeleteSpikeIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/CopyAfterDeleteSpikeIntegrationTests.cs:48)
and row 12 of [`ExportCrashRecoveryMatrixTests`](tests/GanttCreator.Office.IntegrationTests/ExportCrashRecoveryMatrixTests.cs:49));
127 Excel-only or host-free tests in the other 38 classes. Excluded from the gate entirely:
[`PowerPointTransferSoakIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointTransferSoakIntegrationTests.cs:59)
(1 test, separate category and script), [`PowerPointFixtureTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixtureTests.cs:9)
and [`ClipboardFormatProbeTests`](tests/GanttCreator.Office.IntegrationTests/ClipboardFormatProbeTests.cs:7)
(host-free, no gate trait).

Partition behaviour today: discovery lists tests, classes are sorted, and shards are assigned
round-robin by class index modulo shard count
([`scripts/verify-office.ps1`](scripts/verify-office.ps1:565)). The default is one shard, so no
partition occurs. The mechanism cannot split a class across shards, and it balances by class
count, not by measured duration.

## 2. Cost drivers

| Driver | Where | Quantified cost | Basis |
|---|---|---|---|
| ~60 s blocking COM call ("lump"), 0–4 per run, moving between bodies | Shared cold-activation segment: [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:128), [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:140), [`PowerPointTransferAdapter.cs`](src/GanttCreator.Office/PowerPointTransferAdapter.cs:100) | ~57 s excess per lump; 0–228 s per run | Observed: 14 TRX runs, class sum = 55 + 57·L |
| Per-test cold PowerPoint launch + deck creation + quit (baseline) | [`Initialize`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:125), [`DisposeAsync`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:693) | ~4.4 s per target-decision body (55 s / 12); paste/send bodies 11–13 s including Excel fixture and clipboard transfer | Observed TRX durations |
| Fixed clipboard delay windows in the spike | [`CopyAfterDeleteSpikeIntegrationTests.cs`](tests/GanttCreator.Office.IntegrationTests/CopyAfterDeleteSpikeIntegrationTests.cs:65) | 12 s per cycle × 5 cycles = 60 s of the class's 74.4 s | Code constants × observed 39.7/19.2/15.5 s bodies |
| Excel teardown graceful-exit grace | [`OfficeFixture.cs`](tests/GanttCreator.Office.IntegrationTests/OfficeFixture.cs:131) | 3.06 s × 70 teardowns ≈ 214 s in the killed run; teardown sum 269.1 s over 88 records | Observed teardown log |
| Excel per-test launch and body work | [`OfficeFixture.cs`](tests/GanttCreator.Office.IntegrationTests/OfficeFixture.cs:733) | Body sum 295.9 s over 88 records in the killed run; Excel-only classes sum 591.1 s in the latest TRX | Observed |
| PowerPoint teardown poll bound | [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:76) | ~0 s measured (0–1 ms on the send-to-PowerPoint bodies) | Recorded in code comment from 2026-11-25 measurement |
| `WaitForNoPowerPointAsync` poll | [`PowerPointTargetDecisionIntegrationTests.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:397) | Up to 15 s, only in the zero-deck body; exits on first empty snapshot in practice | Code; no artifact shows it expiring |
| Adapter retry loop | [`PowerPointRetryLoop.cs`](src/GanttCreator.Office/PowerPointRetryLoop.cs:64) | No sleep; attempt cap 3 at [`PowerPointTransientRetryPolicy.cs`](src/GanttCreator.Office/PowerPointTransientRetryPolicy.cs:36). Cannot explain a 60 s lump unless a single attempt's COM call blocks | Code inspection |

No `Thread.Sleep` equivalent exists on the PowerPoint path. The only fixed waits are the spike
windows above and the bounded polls, all named-condition polls with deadlines.

## 3. Reconciling the math

- 2026-12-06: 113 bodies, 761.7 s measured (717.5 s green), 900 s deadline adopted with ~160 s
  headroom ([`scripts/verify-office.ps1`](scripts/verify-office.ps1:95)).
- Growth since: +24 methods (137 vs 113). The added classes are Excel-side and expensive:
  [`CorruptedSettingsRecoveryIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/CorruptedSettingsRecoveryIntegrationTests.cs:21)
  (9 tests, 65.3 s), [`ExportCrashRecoveryMatrixTests`](tests/GanttCreator.Office.IntegrationTests/ExportCrashRecoveryMatrixTests.cs:49)
  (22 results, 55.6 s), and [`ShapeOwnershipRepairIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/ShapeOwnershipRepairIntegrationTests.cs:97)
  (5 tests, 35.4 s) in the latest TRX.
- Current projection (inference, basis = latest TRX minus lump excess): zero-lump total ≈
  1060.6 − 228 ≈ 833 s; each lump adds ~57 s. One lump ≈ 890 s (borderline), two lumps ≈ 947 s
  (fail). Observed lump distribution over 14 runs: ≥1 lump in 10/14 runs, ≥2 in 7/14. The two
  2026-12-12 failures are consistent with ≥2 lumps on top of the grown Excel baseline.
  Confidence: medium-high for the arithmetic (directly observed sums), medium for the lump
  distribution (14 samples).
- PowerPoint fraction: PowerPoint-driving classes sum to 414.0 s of 1060.6 s in the latest run
  (39%), but 228 s of that is lump excess. At zero lumps PowerPoint-driving classes are
  ~186 s of ~833 s (22%), and the pure-PowerPoint classes (excluding the mixed spike class)
  are ~112 s (13%). The lump is PowerPoint-only — no Excel body exceeds 20 s in any December
  run except the deterministic 39.7 s spike arm — but the baseline growth that consumed the
  headroom is Excel-side. Both facts matter: PowerPoint supplies the variance, Excel supplies
  the baseline.

## 4. Shortening options (assessed, not implemented)

| Option | Estimated saving | Risk to coverage/fidelity | Weakens the gate? |
|---|---|---|---|
| Identify and remove the ~60 s blocking call (per-line timing probe in the target-decision bodies first) | 0–228 s per run, expected ~110 s at the observed mean of ~1.9 lumps | None if the call is genuinely redundant; unknown until identified | No — this is the only option that removes variance without removing proof |
| Reuse one PowerPoint instance across the 12 target-decision bodies | Inference: part of the ~4.4 s/body baseline, plausibly 12–36 s total; lump exposure unchanged | High: bodies arrange mutually exclusive host states (zero decks, protected view, read-only file, slide show, two decks); a shared host cannot present the zero-deck state and risks cross-body contamination via the running instance the adapter attaches to | Yes — changes what the bodies prove about cold attach/start |
| Reduce spike cycles or delay windows in [`CopyAfterDeleteSpikeIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/CopyAfterDeleteSpikeIntegrationTests.cs:48) | Up to ~48 s (e.g. Excel arm 3→1 cycles saves 24 s of windows) | Medium: the 2 s/10 s windows and repetition are the measurement, not synchronization; cutting them weakens the delayed-rendering evidence | Yes, partially — the spike's question is already answered, so moving it out of the routine gate is an architect decision, not a silent trim |
| Reduce the Excel 3 s teardown grace ([`OfficeFixture.cs`](tests/GanttCreator.Office.IntegrationTests/OfficeFixture.cs:131)) | Up to ~180 s (70 teardowns × ~2.5 s) | High: forced-kill rate is already 70/88; shorter grace means more kills, orphan and XLL-lock risk for the next run, and it perturbs the leak signal the gate reports | Yes — trades a measured safety bound for speed |
| Run shards in parallel | Wall-clock saving up to ~50% | Not viable: one interactive session, STA COM per process, `new PowerPoint.Application()` attaches to an already-running instance so parallel shards would attach to each other's hosts, and the clipboard is a single shared resource (see the `0x800A03EC` paste failure) | Yes — unsafe, not merely weaker |
| Sequential shards with a raised total deadline | Saves nothing; converts a total-run failure into per-shard budgets that fit | None to coverage: every test still runs, each finished shard keeps its TRX | No — but note the default arithmetic: per-shard deadline = total ÷ count ([`scripts/verify-office.ps1`](scripts/verify-office.ps1:535)), so sharding at the default 900 s buys nothing; the total must rise with the count |

## 5. Verdict and recommended split

**Shortenable to fit a single 900 s shard safely? No.** The zero-lump baseline (~833 s) fits
with only ~67 s margin, and the observed lump distribution puts ≥1 lump in 10 of 14 runs and
≥2 in 7 of 14. No shortening option above removes the lump variance without weakening what the
tests prove, and the largest deterministic saving (Excel teardown grace) is explicitly a
safety bound. Sharding is required; the lump investigation is the follow-up that could
eventually restore a single shard.

Recommended split for the architect (sequential shards, existing round-robin mechanism,
[`scripts/verify-office.ps1`](scripts/verify-office.ps1:565)):

- `-ShardCount 2 -DeadlineSeconds 1800` (900 s per shard). Round-robin spreads the heavy
  classes; estimated shard durations are ~550 s base each, with the shard carrying
  [`PowerPointTargetDecisionIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:24)
  rising to ~780 s at the observed maximum of 4 lumps — inside 900 s with ~120 s margin.
  Total wall time is unchanged (~833–1061 s); what changes is that a lump-heavy run completes
  instead of timing out with no TRX.
- If the architect prefers PowerPoint isolation over round-robin (requires a partition change,
  since the current mechanism balances by class count only): shard 1 =
  [`PowerPointTargetDecisionIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:24) +
  [`PowerPointTransferFailureIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointTransferFailureIntegrationTests.cs:29) +
  [`PowerPointPasteSpecialIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointPasteSpecialIntegrationTests.cs:36) +
  [`SendToPowerPointIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/SendToPowerPointIntegrationTests.cs:29) +
  [`CopyAfterDeleteSpikeIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/CopyAfterDeleteSpikeIntegrationTests.cs:48),
  estimated 186 s (zero lumps) to 414 s (four lumps); shard 2 = the remaining 39 classes,
  estimated ~646 s. Both fit a 900 s per-shard budget; shard 2's margin (~254 s) is thinner
  than shard 1's worst case, so this split is not obviously safer than round-robin.
- Either way, record the lump count per run (bodies over 30 s in
  [`PowerPointTargetDecisionIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:24))
  so the next deadline decision is made on a fresh measurement, per the rule stated at
  [`scripts/verify-office.ps1`](scripts/verify-office.ps1:98).

Not run: the live gate (per task constraints), any timing probe against a live PowerPoint
host. The blocking-call identification remains the open unknown.

## Sharding design (PowerPoint separate run)

Design only — no code changed by this section. Source of truth for code mode.
Chosen split: **PowerPoint-isolated, 2 sequential shards** (user instruction: "if they
can't be shortened shard them as a separate run"). Round-robin remains available as
`-ShardMode RoundRobin` fallback. Shards never run in parallel: one interactive
session, STA COM, and the clipboard is a single shared resource (diagnosis §4).

### 1. Partition rule (class-level, explicit list)

Verified against current source (2026-12-12): exactly six `OfficeIntegration` classes
instantiate [`PowerPointFixture`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:57)
or construct [`PowerPointTransferAdapter`](src/GanttCreator.Office/PowerPointTransferAdapter.cs:86).
No other discovered class does. Excluded and staying excluded: [`PowerPointTransferSoakIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointTransferSoakIntegrationTests.cs:59)
(`TransferSoak` only, own script), [`PowerPointFixtureTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixtureTests.cs:9)
(host-free, no gate trait), [`OfficeEnvironmentTests`](tests/GanttCreator.Office.IntegrationTests/OfficeEnvironmentTests.cs:18)
(ProgID check only, no launch — stays in the Excel shard).

Mechanism: an explicit `$powerPointClasses` list in [`scripts/verify-office.ps1`](scripts/verify-office.ps1:565)
(replacing the round-robin assignment at [`scripts/verify-office.ps1`](scripts/verify-office.ps1:565)
in the isolated branch only). Assignment is over the discovered `$gateClasses`
([`scripts/verify-office.ps1`](scripts/verify-office.ps1:526)): listed → `powerpoint`
shard, every other discovered class → `excel` shard. Union and disjointness hold by
construction; the existing both-directions coverage proof
([`scripts/verify-office.ps1`](scripts/verify-office.ps1:737), exit 6) remains the
authoritative check and is unchanged. No test is dropped or duplicated.

Granularity decision: **whole class**. Both mixed arms are single methods and are
technically separable with the existing per-term conjunction grammar
([`scripts/verify-office.ps1`](scripts/verify-office.ps1:584)) —
[`Delete_after_copy_keeps_the_clipboard_materialisable_for_a_powerpoint_paste`](tests/GanttCreator.Office.IntegrationTests/CopyAfterDeleteSpikeIntegrationTests.cs:131)
in [`CopyAfterDeleteSpikeIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/CopyAfterDeleteSpikeIntegrationTests.cs:48),
and [`Row_12_powerpoint_paste_refusal_removes_residue`](tests/GanttCreator.Office.IntegrationTests/ExportCrashRecoveryMatrixTests.cs:281)
in [`ExportCrashRecoveryMatrixTests`](tests/GanttCreator.Office.IntegrationTests/ExportCrashRecoveryMatrixTests.cs:49)
(row 11 is a skipped fact, no host). Method-level splitting is **deferred**, not
rejected: it needs a second partition grammar (per-method assignment map) to save
~106 s of Excel-only work currently carried by the PowerPoint shard, and both shards
fit their deadlines without it (below). Coverage consequence either way: none —
grouping only, proven by the unchanged coverage proof. Revisit trigger: PowerPoint
shard sustained >600 s, or Excel shard margin <150 s (see Risks).

Empty-shard collapse: if either side is empty after intersecting the list with
discovered classes, run one shard with the exact category filter
([`scripts/verify-office.ps1`](scripts/verify-office.ps1:567)) and log the collapse.
This is the `-Smoke` case today: the eight `OfficeSmoke` classes
([`docs/04-TEST-STRATEGY.md`](docs/04-TEST-STRATEGY.md:339)) include no PowerPoint
class, so smoke stays a single 420 s shard. Never emit an empty filter.

Drift warnings (live gate, non-failing): log `WARN` for a listed class that discovery
did not return, and for a discovered class whose name contains `PowerPoint` but is
not listed. The hard drift gate is the Pester source-scan test in §5 — a new
PowerPoint-driving class fails `verify-quick.ps1` until it is added to the list.

### 2. Shard plan

Sequential order: **excel first, powerpoint second**. The deterministic ~591 s
baseline verdict and its archived TRX land first; PowerPoint lump variance is
contained last and cannot starve Excel evidence; a human abort mid-run still leaves
a complete Excel shard. (Order does not affect deadlines — each shard has its own.)

| Shard | Classes | Tests (results) | Est. seconds | Deadline | Margin |
|---|---|---|---|---|---|
| `excel` | 38 classes (all discovered except the 6 below) | ~92 | ~591 s (latest TRX: remaining classes 591.1 s + [`OfficeEnvironmentTests`](tests/GanttCreator.Office.IntegrationTests/OfficeEnvironmentTests.cs:18) 0.0 s) | 900 s | ~309 s |
| `powerpoint` | [`PowerPointTargetDecisionIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:24) (12, 55 s + 57 s/lump) | 12 | 55–283 s | | |
| | [`PowerPointTransferFailureIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointTransferFailureIntegrationTests.cs:29) (4) | 4 | 16.7 s | | |
| | [`PowerPointPasteSpecialIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointPasteSpecialIntegrationTests.cs:36) (2) | 2 | 15.7 s | | |
| | [`SendToPowerPointIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/SendToPowerPointIntegrationTests.cs:29) (2) | 2 | 23.9 s | | |
| | [`CopyAfterDeleteSpikeIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/CopyAfterDeleteSpikeIntegrationTests.cs:48) (3, whole class) | 3 | 74.4 s | | |
| | [`ExportCrashRecoveryMatrixTests`](tests/GanttCreator.Office.IntegrationTests/ExportCrashRecoveryMatrixTests.cs:49) (22 results, whole class) | 22 | 55.6 s | | |
| `powerpoint` total | 6 classes | 45 results | **241 s zero-lump → 469 s at 4 lumps** | 900 s | ~431 s worst-case; absorbs up to ~11 lumps total |

Per-class seconds are latest-TRX sums from diagnosis §1. Total budget 1800 s
(900 + 900). Expected wall: ~832 s zero-lump to ~1060 s at 4 lumps of test time,
plus two test-host startups — roughly 14–18 min sequential; worst case (both shards
to deadline) 30 min. Acceptable for the release/phase-exit gate; the per-branch
`-Smoke` path is unchanged. This is deliberately not round-robin: round-robin
`-ShardCount 2 -DeadlineSeconds 1800` (~550 s base/shard, ~780 s lump shard) remains
the fallback if isolation proves unworkable, per the diagnosis verdict.

### 3. Script changes (declarations for code mode)

All changes in [`scripts/verify-office.ps1`](scripts/verify-office.ps1:28); no other
script changes. Reuse the existing sequential loop
([`scripts/verify-office.ps1`](scripts/verify-office.ps1:550)), per-shard env handoff
([`scripts/verify-office.ps1`](scripts/verify-office.ps1:604)), timeout cleanup
([`scripts/verify-office.ps1`](scripts/verify-office.ps1:619)), merge
([`scripts/verify-office.ps1`](scripts/verify-office.ps1:754)) and verdict block.

Parameters added/changed:

```powershell
[ValidateSet('RoundRobin', 'PowerPointIsolated')]
[string]$ShardMode = 'PowerPointIsolated',          # NEW
[ValidateRange(1, 8)]
[int]$ShardCount = 2,                               # CHANGED default 1 -> 2 (measurement: diagnosis)
[int]$ExcelDeadlineSeconds = 900,                   # NEW, isolated mode
[int]$PowerPointDeadlineSeconds = 900,              # NEW, isolated mode
[int]$DeadlineSeconds = 900,                        # UNCHANGED default/semantics (see below)
```

Interaction rules (validate before the build, fail fast with exit 2 and a message
naming the fix):

| Invocation | Behaviour |
|---|---|
| `-ShardCount 1` (any mode) | Legacy single shard: exact category filter ([`scripts/verify-office.ps1`](scripts/verify-office.ps1:567)), deadline = explicit `-DeadlineSeconds` or smoke 420 s. Mode ignored, logged. |
| `-ShardMode PowerPointIsolated -ShardCount 2` (new default) | Two labelled shards `excel`, `powerpoint`; per-shard deadlines from `-ExcelDeadlineSeconds` / `-PowerPointDeadlineSeconds`. An explicitly bound `-DeadlineSeconds` overrides **both** shards uniformly (preserves short-deadline diagnostic/harness use). |
| `-ShardMode PowerPointIsolated -ShardCount 3..8` | Exit 2 before build: isolation is exactly two shards; use `RoundRobin` for >2. |
| `-ShardMode RoundRobin -ShardCount 2..8` | Legacy behaviour byte-for-byte: modulo partition ([`scripts/verify-office.ps1`](scripts/verify-office.ps1:565)), per-shard deadline = total ÷ count ([`scripts/verify-office.ps1`](scripts/verify-office.ps1:535)). |
| `-Smoke` | Unchanged: 420 s unless `-DeadlineSeconds` bound ([`scripts/verify-office.ps1`](scripts/verify-office.ps1:196)); isolated mode collapses to one shard (empty PowerPoint side, §1). |
| `-AllowUnprovenDiscovery` with empty discovery | Unchanged legacy unsharded fallback ([`scripts/verify-office.ps1`](scripts/verify-office.ps1:552)) — the Pester harness depends on it. |

Deadline computation: replace the single `$perShardDeadlineSeconds`
([`scripts/verify-office.ps1`](scripts/verify-office.ps1:535)) with a per-shard value
computed inside the loop: isolated → label switch over the two new parameters (or the
explicit `-DeadlineSeconds` override); otherwise the existing division, untouched.
Log the source per shard, e.g. `shard excel: 38 class(es), deadline 900 s`.

Artifact naming (fixes the attempt-overwrite P3 at [`scripts/verify-office.ps1`](scripts/verify-office.ps1:590)):
generate `$runStamp = Get-Date -Format 'yyyyMMdd-HHmmssfff'` once after discovery.
Per-shard names become `office-$runStamp-$label.trx`,
`owned-office-pids-$runStamp-$label.json`, `office-forced-kills-$runStamp-$label.log`
(labels: `excel`/`powerpoint`, or `roundrobin-$shard`). Stamped paths are unique per
invocation, so the pre-run `Remove-Item` at [`scripts/verify-office.ps1`](scripts/verify-office.ps1:596)
is dropped for them (kept for the legacy single-shard `office.trx` path). No
overwrite across shards or attempts/reruns. [`Save-Trx`](scripts/verify-office.ps1:204)
is unchanged (its archive stamp now doubles the run stamp — cosmetic, accepted).
Merged handoff paths (`office-forced-kills.log`, `owned-office-pids.json`) keep their
names: they are the single current-run signal the preflight sweep
([`scripts/verify-office.ps1`](scripts/verify-office.ps1:452)) and verdict block read,
and are intentionally replaced each run. Coverage proof reads `$shardTrxNames` —
unchanged logic.

Exit-code aggregation: unchanged precedence, one addition. A timed-out shard still
`continue`s ([`scripts/verify-office.ps1`](scripts/verify-office.ps1:664)) so the
remaining shard is attempted and its evidence kept; the gate FAILs if any shard
times out (124), exits non-zero, or fails coverage (6 — note a timed-out shard's
missing tests trip exit 6 before the 124 check at [`scripts/verify-office.ps1`](scripts/verify-office.ps1:941);
preserve that precedence, do not reorder). Addition: between-shard cleanup — after
each shard (both paths), sweep with that shard's manifest via
[`Remove-HarnessOwnedOfficeProcesses`](scripts/verify-office.ps1:333) (PID +
start-time identity, user-owned never killed), log the count, and accumulate into
the stray total so the exit-3 verdict ([`scripts/verify-office.ps1`](scripts/verify-office.ps1:956))
covers inter-shard leaks too. No new clipboard handling: shard boundary is a process
boundary and fixtures own clipboard setup per test.

Summary output: keep per-shard lines (label replaces index:
`shard excel: exit 0 after N s`), add one summary line before the verdicts
(`shard summary: excel=exit 0/591 s powerpoint=exit 0/241 s`), keep the exact
`verify-office: PASS` line ([`scripts/verify-office.ps1`](scripts/verify-office.ps1:1001))
the harness matches. Log the effective mode/shard count after discovery (the
`test ... in N shard(s)` line at [`scripts/verify-office.ps1`](scripts/verify-office.ps1:486)
must print the effective, post-collapse count).

### 4. Backward compatibility

Verified 2026-12-12: no CI caller exists — zero hits for `verify-office` in
[`.github/`](.github) workflows, [`scripts/verify.ps1`](scripts/verify.ps1) and
[`scripts/verify-quick.ps1`](scripts/verify-quick.ps1) do not invoke it, and
[`scripts/ci-parity.Tests.ps1`](scripts/ci-parity.Tests.ps1) pins nothing about it.
Only callers are a human at phase exit/release and the Pester harness
[`scripts/verify-office.Tests.ps1`](scripts/verify-office.Tests.ps1:501).

Deliberate changes, all documented in the script header: (a) no-arg invocation goes
from 1×900 s to isolated 2×900 s — justified by the diagnosis measurement under the
script's own "raise only with a fresh measurement" rule
([`scripts/verify-office.ps1`](scripts/verify-office.ps1:98)); legacy single-shard is
`-ShardMode RoundRobin -ShardCount 1`. (b) `-ShardCount 2` alone now means isolated,
not round-robin; round-robin is `-ShardMode RoundRobin -ShardCount 2`. (c)
`-DeadlineSeconds` keeps its meaning everywhere except isolated mode, where an
explicit value is a uniform per-shard override (stated in §3). The harness's
discovery-unavailable fallback is untouched, so existing harness cases that pass no
mode still exercise the single-pass path.

### 5. Tests required ([`scripts/verify-office.Tests.ps1`](scripts/verify-office.Tests.ps1))

Static (existing regex-on-source style, with positive controls where negative):

1. `pins the PowerPoint shard class list to the six driving classes` — each of the six names present in `$powerPointClasses`.
2. `assigns listed classes to the powerpoint shard and every other discovered class to the excel shard` — partition code matches list membership, not modulo, in the isolated branch.
3. `keeps round-robin modulo partitioning only in the RoundRobin branch` — modulo expression present once, scoped to RoundRobin; negative control stub fails it.
4. `defaults to PowerPointIsolated with two shards and 900 s per-shard deadlines` — `ValidateSet`, `$ShardCount = 2`, both new deadline parameters = 900.
5. `rejects PowerPointIsolated with a shard count above two` — exit-2 validation text present.
6. `does not divide the total deadline in the isolated branch` — division expression remains only in the RoundRobin/single path; update the existing smoke assertion at [`scripts/verify-office.Tests.ps1`](scripts/verify-office.Tests.ps1:323) to scope it there.
7. `names per-shard artifacts with the run stamp and shard label` — `office-$runStamp-$label.trx` pattern present; `office-shard-$shard` absent (positive control included).
8. `keeps the legacy single-shard category filter for ShardCount 1` — existing `$filterText = $categoryFilter` assertion retained/extended.
9. `every OfficeIntegration class that drives PowerPoint is in the shard list` (drift gate) — scan `tests/GanttCreator.Office.IntegrationTests/*.cs` for `PowerPointFixture` instantiation / `PowerPointTransferAdapter` construction; exclude [`PowerPointTransferSoakIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointTransferSoakIntegrationTests.cs:59) (TransferSoak only) and [`PowerPointFixtureTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixtureTests.cs:9) (no trait); assert the resulting set equals the six-class list. Instantiation pattern, not name mention, so [`OfficeEnvironmentTests`](tests/GanttCreator.Office.IntegrationTests/OfficeEnvironmentTests.cs:18) does not false-positive.
10. `collapses to one shard when a side of the partition is empty` — collapse branch + WARN log text present.

Harness end-to-end (isolated watchdog context at [`scripts/verify-office.Tests.ps1`](scripts/verify-office.Tests.ps1:501);
code mode injects a fake `$gateClasses` by string-replace, as it already patches the
discovery guard, and patches the coverage condition out in the harness copy only):

11. `attempts the second shard after the first times out under PowerPointIsolated` — stub hangs on first invocation only (counter-file env flag), both shard lines appear, exit 124.
12. `collapses to a single shard when no PowerPoint class is discovered` — excel-only fake classes, stub passes, one shard line, `verify-office: PASS`.
13. Existing smoke case ([`scripts/verify-office.Tests.ps1`](scripts/verify-office.Tests.ps1:636)) must still pass via collapse: 1 shard, `Deadline: 420 s`.
14. Update `logs each shard's own duration` ([`scripts/verify-office.Tests.ps1`](scripts/verify-office.Tests.ps1:348)) to the label format.

### 6. Risks

- **Discovery drift** (new PowerPoint class silently in Excel shard): explicit list
  chosen over a `*PowerPoint*` name pattern — the pattern misses
  [`CopyAfterDeleteSpikeIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/CopyAfterDeleteSpikeIntegrationTests.cs:48)
  and [`ExportCrashRecoveryMatrixTests`](tests/GanttCreator.Office.IntegrationTests/ExportCrashRecoveryMatrixTests.cs:49)
  today. Maintenance cost: one list entry per new class, enforced by test 9 in
  `verify-quick.ps1` before the live gate ever runs; live WARN lines are the backstop.
- **Lump growth**: PowerPoint shard absorbs ~11 lumps at 900 s (observed max 4).
  Revisit trigger: PowerPoint shard >600 s in two consecutive runs, any PowerPoint
  timeout, or Excel shard >750 s sustained → re-measure, then choose method-level
  split (§1), a measured deadline raise, or the lump-identification probe. Record
  lump count per run (bodies >30 s in [`PowerPointTargetDecisionIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:24))
  in the run log summary.
- **Total wall time** ~14–18 min expected, 30 min worst-case timeout: accepted for
  the release gate. Per-branch work keeps using `-Smoke`.
- **Clipboard/process cleanup between shards**: per-shard manifests plus the new
  between-shard sweep (§3); ownership stays PID + start-time
  ([`scripts/verify-office.ps1`](scripts/verify-office.ps1:303)), never by process
  name. A leaked process from shard 1 cannot silently enter shard 2.

### 7. Rollout (steps for code mode)

1. Edit [`scripts/verify-office.ps1`](scripts/verify-office.ps1:28) per §3: parameters, validation, `$powerPointClasses`, per-shard deadline switch, stamped artifact names, between-shard sweep, summary line; update header/parameter comments (preserve the measurement history at [`scripts/verify-office.ps1`](scripts/verify-office.ps1:72), add a dated paragraph citing this diagnosis).
2. Add/update tests in [`scripts/verify-office.Tests.ps1`](scripts/verify-office.Tests.ps1) per §5 (same commit as the behaviour — every new validator ships its positive test).
3. Update [`docs/04-TEST-STRATEGY.md`](docs/04-TEST-STRATEGY.md:295): routine gate now runs isolated `excel` (900 s) + `powerpoint` (900 s) sequential shards, total 1800 s; smoke unchanged. Update [`docs/STATUS.md`](docs/STATUS.md) in the same change.
4. Run `pwsh ./scripts/verify-quick.ps1` (Pester incl. drift test), then `pwsh ./scripts/check-md-links.ps1`; review `git diff --check` and full diff.
5. One commit: `fix(scripts): run PowerPoint office tests as a separate sequential shard` containing script + tests + docs (one concern; behaviour and tests together per `AGENTS.md`).
6. Human-host proof (separate, required before claiming the gate green): full live `verify-office.ps1` run; record per-shard times and lump count. Not run by code mode unless a live host session is available.
7. Deferred follow-up (own work item): identify the ~60 s blocking COM call; method-level split only if a §6 trigger fires.

Not run: the live gate, any code change. This section is design only.

## Sharding verification

VERDICT: VERIFIED.
SCOPE: commits `3bef379a` and `a0119fcf`; [`scripts/verify-office.ps1`](scripts/verify-office.ps1:1); [`scripts/verify-office.Tests.ps1`](scripts/verify-office.Tests.ps1:1); the live run artifacts under [`scripts/_artifacts/office-evidence/`](scripts/_artifacts/office-evidence/office-20261212-124453805-office-20261212-123442632-excel.trx:1). The live gate was not re-run. Full [`scripts/verify-quick.ps1`](scripts/verify-quick.ps1:1) and [`scripts/verify.ps1`](scripts/verify.ps1:1) were not re-run. Targeted evidence did not contradict any claim.
COUNTS: 0 blockers, 0 high, 0 medium, 2 low observations.

TOP RISK: None open. The partition is proven complete by the live artifacts. Two low observations are recorded below.

### Partition completeness (fact, counted from the trx files)

- Excel shard file: 104 results, 38 classes, all Passed. Duration sum 604.0 s.
- PowerPoint shard file: 45 results, 6 classes, 44 Passed and 1 NotExecuted. Duration sum 679.1 s.
- The NotExecuted result is [`Row_11_powerpoint_attach_refusal_does_not_save_or_close`](tests/GanttCreator.Office.IntegrationTests/ExportCrashRecoveryMatrixTests.cs:281). The design already records row 11 as a skipped fact.
- Result-level union is 149 distinct test names. No name appears in both shards. No name repeats inside one shard.
- Canonical union is 137. Excel contributes 102 canonical names. PowerPoint contributes 35. No canonical name appears in both shards.
- The script counts discovery the same way. [`$listedTestNames`](scripts/verify-office.ps1:541) holds distinct listed names. The coverage proof strips theory arguments on both sides at [`$executedNames`](scripts/verify-office.ps1:833). So 149 results and 137 discovered tests describe the same run. No test is dropped. No test is duplicated.
- PowerPoint shard classes are exactly the six in [`$powerPointClasses`](scripts/verify-office.ps1:214): [`PowerPointTargetDecisionIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:24), [`PowerPointTransferFailureIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointTransferFailureIntegrationTests.cs:29), [`PowerPointPasteSpecialIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointPasteSpecialIntegrationTests.cs:36), [`SendToPowerPointIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/SendToPowerPointIntegrationTests.cs:29), [`CopyAfterDeleteSpikeIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/CopyAfterDeleteSpikeIntegrationTests.cs:48), [`ExportCrashRecoveryMatrixTests`](tests/GanttCreator.Office.IntegrationTests/ExportCrashRecoveryMatrixTests.cs:49). Whole-class granularity holds, including the spike and matrix classes.
- Excel shard holds the other 38 classes, including [`OfficeEnvironmentTests`](tests/GanttCreator.Office.IntegrationTests/OfficeEnvironmentTests.cs:18) with 2 results. 38 plus 6 equals the discovered 44 classes.
- Assignment code matches the design. [`$powerPointDiscovered`](scripts/verify-office.ps1:567) selects listed classes. [`$excelDiscovered`](scripts/verify-office.ps1:568) selects every other discovered class. The plan order is excel first, powerpoint second at [`$shardPlan`](scripts/verify-office.ps1:605).

### Discovery-drift gate (fact, read and mutation reasoning)

- The drift fact at [`every OfficeIntegration class that drives PowerPoint is in the shard list`](scripts/verify-office.Tests.ps1:589) scans top-level `.cs` files in the integration test project.
- It matches instantiation only: [`new PowerPointFixture`](scripts/verify-office.Tests.ps1:597) and [`new PowerPointTransferAdapter`](scripts/verify-office.Tests.ps1:597), plus typed-field forms. It excludes the soak class, the fixture unit tests, and the fixture itself.
- It asserts the scanned set equals the exact six-class list at [`Should -Be`](scripts/verify-office.Tests.ps1:601). A new class file that instantiates the fixture or the adapter joins the scanned set. The exact-match assertion then fails. The gate fires before any live run.
- Mutation reasoning: rename one listed class in [`$powerPointClasses`](scripts/verify-office.ps1:214) and the pin fact at [`pins the PowerPoint shard class list`](scripts/verify-office.Tests.ps1:515) fails. Add a driving class and the drift fact fails. Both directions are covered.
- Limit (guess, low): the scan is not recursive. Today the only subdirectories hold no `.cs` files. A future driving class placed in a subdirectory, or built through a helper in another file, would evade the hard gate. The live `WARN` for unlisted `*PowerPoint*` names at [`$discoveredClass`](scripts/verify-office.ps1:591) is only a backstop. It does not catch a non-PowerPoint-named class. The coverage proof still runs such a class, in the excel shard. Nothing is dropped. Only the isolation intent is lost.

### Deadline semantics (fact, read in code)

- Defaults are correct: [`$ShardMode`](scripts/verify-office.ps1:50) is `PowerPointIsolated`. [`$ShardCount`](scripts/verify-office.ps1:52) is 2. [`$ExcelDeadlineSeconds`](scripts/verify-office.ps1:55) is 900. [`$PowerPointDeadlineSeconds`](scripts/verify-office.ps1:56) is 900.
- Isolated shards do not divide a total. The per-shard value comes from the label switch at [`$perShardDeadlineSeconds`](scripts/verify-office.ps1:639). Each shard gets its own 900 s.
- An explicitly bound [`-DeadlineSeconds`](scripts/verify-office.ps1:116) overrides both isolated shards uniformly. The check sits first at [`ContainsKey('DeadlineSeconds')`](scripts/verify-office.ps1:640). This matches the design table.
- [`-Smoke`](scripts/verify-office.ps1:68) keeps its 420 s bound at [`$effectiveDeadlineSeconds`](scripts/verify-office.ps1:224). Smoke discovery contains no PowerPoint class. The partition therefore collapses to one shard at [`collapsed to one shard`](scripts/verify-office.ps1:600). The single shard uses the exact category filter at [`$filterText`](scripts/verify-office.ps1:669). One shard, 420 s, as designed.
- RoundRobin keeps the legacy division at [`$perShardDeadlineSeconds`](scripts/verify-office.ps1:650). The modulo partition remains only in that branch at [`$planClasses`](scripts/verify-office.ps1:581).
- [`-ShardCount 1`](scripts/verify-office.ps1:52) keeps the legacy single shard at [`ShardCount is 1`](scripts/verify-office.ps1:576). Mode is logged as ignored.
- Isolated mode with more than two shards fails fast with exit 2 at [`supports exactly two shards`](scripts/verify-office.ps1:452), before the build.

### Exit aggregation and timeout behaviour (fact, read in code and harness)

- A timed-out shard records its label at [`$timedOutShards`](scripts/verify-office.ps1:758) and continues the loop at [`continue`](scripts/verify-office.ps1:760). The next shard is still attempted.
- The gate fails on any timed-out shard with exit 124 at [`exceeded their deadline`](scripts/verify-office.ps1:1051). It fails on any non-zero shard exit at [`$failedShards`](scripts/verify-office.ps1:1055).
- Coverage exit 6 at [`partition is incomplete`](scripts/verify-office.ps1:843) still precedes the 124 check. A timed-out shard produces no trx, so its tests read as missing first. The design states this precedence. The code preserves it.
- The harness fact [`attempts the second shard after the first times out`](scripts/verify-office.Tests.ps1:781) proves the continue path end to end. It asserts both shard lines, `TIMEOUT`, and exit 124. The harness patches the coverage proof out in its copy only, at [`NewIsolatedHarnessScript`](scripts/verify-office.Tests.ps1:665). That is why 124 is reachable there.
- The summary line is emitted at [`shard summary:`](scripts/verify-office.ps1:1047). The exact [`verify-office: PASS`](scripts/verify-office.ps1:1110) line is unchanged.

### Artifacts and between-shard sweep (fact, code plus live files)

- Per-shard names use the run stamp and label: [`office-$runStamp-$label.trx`](scripts/verify-office.ps1:687), [`owned-office-pids-$runStamp-$label.json`](scripts/verify-office.ps1:688), [`office-forced-kills-$runStamp-$label.log`](scripts/verify-office.ps1:689). The old `office-shard-$shard` naming is gone. No pre-run removal is needed for stamped paths.
- Both live trx files exist with distinct names and the same run stamp `20261212-123442632`. Neither overwrote the other. The earlier P3 overwrite defect is fixed.
- [`Save-Trx`](scripts/verify-office.ps1:232) archives each shard trx under a second stamp. The archived names carry both stamps. The design accepts this cosmetic doubling.
- The between-shard sweep runs on both paths. Timeout path: [`$timeoutSweepKilled`](scripts/verify-office.ps1:753). Normal path: [`$betweenSweepKilled`](scripts/verify-office.ps1:774). Both accumulate into [`$betweenShardStrays`](scripts/verify-office.ps1:633). The final stray verdict at [`$straysKilled`](scripts/verify-office.ps1:880) includes them. Exit 3 covers inter-shard leaks.
- Sweep safety is unchanged and sound. Pre-existing user processes are excluded by the before-snapshot at [`$beforeSet`](scripts/verify-office.ps1:385). The primary test requires PID plus start-time identity at [`Test-ManifestProcessIdentity`](scripts/verify-office.ps1:331). A record with no start time fails safe. The parentage fallback at [`$ownedSet`](scripts/verify-office.ps1:422) requires a parent inside the owned tree. Between shards the owned-tree list is empty, so only manifest identity can kill. A user process cannot be killed by name.

### Backward compatibility (fact, grep)

- No workflow calls the script. A search of [`/.github/workflows/`](.github/workflows/ci.yml:1) returns zero hits for the script name. The only hit in the tree is prose in [`office-integration-test.prompt.md`](.github/prompts/office-integration-test.prompt.md:13).
- [`scripts/verify.ps1`](scripts/verify.ps1:1) and [`scripts/verify-quick.ps1`](scripts/verify-quick.ps1:1) do not invoke it. No CI caller breaks.
- A no-argument invocation now gets the isolated two-shard default. This is the documented, intended behaviour change. Legacy single-shard remains available as [`-ShardMode RoundRobin -ShardCount 1`](scripts/verify-office.ps1:46).
- PSScriptAnalyzer with [`PSScriptAnalyzerSettings.psd1`](scripts/PSScriptAnalyzerSettings.psd1:1) reports 0 findings for [`scripts/verify-office.ps1`](scripts/verify-office.ps1:1) and 0 for [`scripts/verify-office.Tests.ps1`](scripts/verify-office.Tests.ps1:1). Observed by the verifier.

### Tests (fact, diff audit plus verifier re-run)

- The parent commit holds 55 `It` facts in [`scripts/verify-office.Tests.ps1`](scripts/verify-office.Tests.ps1:1). The current file holds 67. The parent script contains zero hits for [`$ShardMode`](scripts/verify-office.ps1:50).
- Twelve facts are new: ten static facts from [`pins the PowerPoint shard class list`](scripts/verify-office.Tests.ps1:515) through [`collapses to one shard`](scripts/verify-office.Tests.ps1:605), plus two harness facts at [`attempts the second shard`](scripts/verify-office.Tests.ps1:781) and [`collapses to a single shard`](scripts/verify-office.Tests.ps1:800). The smoke harness fact and the shard-duration fact are updated. That makes 13 new or updated facts, matching the claim.
- Red-first is plausible. Every new fact asserts a string or behaviour absent from the parent script. The claimed pre-change result of 54 of 67 passing fits the arithmetic: 55 baseline facts, minus the updated facts that fail on old code, plus the new facts that fail on old code.
- No existing fact was weakened or deleted. The test diff removes only three lines: the old unscoped division assertion, one comment, and one harness argument line. The division assertion now lives, scoped, in [`does not divide the total deadline`](scripts/verify-office.Tests.ps1:563) with an exact count of 1. The smoke fact is stronger than before: it now drives the isolated variant and asserts collapse, the 420 s bound, and PASS at [`runs the smoke subset`](scripts/verify-office.Tests.ps1:759).
- The static facts assert real properties, in the file's existing regex-on-source style. Two carry positive controls: [`keeps round-robin modulo partitioning`](scripts/verify-office.Tests.ps1:532) and [`names per-shard artifacts`](scripts/verify-office.Tests.ps1:571). The harness facts run the real script body against a stub host. They are not tautologies.
- Low observation (nice-to-have): [`assigns listed classes to the powerpoint shard`](scripts/verify-office.Tests.ps1:524) checks only that the membership test and both labels exist somewhere in the source. It does not by itself prove the excel side receives the complement. The harness facts and the live coverage proof prove the behaviour. The static fact adds little. It misleads no one, because the stronger proofs exist.
- Verifier re-run: `Invoke-Pester` on [`scripts/verify-office.Tests.ps1`](scripts/verify-office.Tests.ps1:1) observed 67 passed, 0 failed, 0 skipped, in 65.74 s. This matches the claimed post-change count exactly.

### Live evidence (fact, counted from artifacts and the run report)

- The run report at [`scripts/_artifacts/verify-office.txt`](scripts/_artifacts/verify-office.txt:1) records: discovery of 137 tests in 44 classes; `shard excel: 38 class(es), deadline 900 s`; exit 0 after 611.1 s; `shard powerpoint: 6 class(es), deadline 900 s`; exit 0 after 686.1 s; both between-shard sweeps killed 0; coverage of all 137; the shard summary line; and [`verify-office: PASS`](scripts/verify-office.ps1:1110).
- Trx duration sums corroborate the wall times. Excel bodies sum to 604.0 s against a 611.1 s wall. PowerPoint bodies sum to 679.1 s against a 686.1 s wall. Each gap is about 7 s of host startup and teardown overhead. Consistent.
- Archive timestamps corroborate the sequence. The excel archive lands at 12:44:52. The powerpoint archive lands at 12:56:17. The run stamp is 12:34:42. Excel start plus 611 s lands at the excel archive time. PowerPoint start plus 686 s lands at its archive time, within 2 s.
- Lump count is correct under the defined metric. Bodies over 30 s inside [`PowerPointTargetDecisionIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:24): exactly 4, at 61.5 s, 61.6 s, 62.0 s, and 62.1 s. The claimed range 61.5 to 62.1 s matches.
- Low observation (nice-to-have): the metric is narrow. The PowerPoint shard holds 8 bodies over 30 s in total. The other four sit in [`SendToPowerPointIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/SendToPowerPointIntegrationTests.cs:29) at 67.7 s, [`PowerPointTransferFailureIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointTransferFailureIntegrationTests.cs:29) at 61.7 s, [`ExportCrashRecoveryMatrixTests`](tests/GanttCreator.Office.IntegrationTests/ExportCrashRecoveryMatrixTests.cs:49) row 12 at 61.5 s, and [`CopyAfterDeleteSpikeIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/CopyAfterDeleteSpikeIntegrationTests.cs:48) at 39.6 s. The design estimate assumed lumps only in the target-decision class. The shard still finished 214 s inside its deadline. The claim as worded in [`docs/STATUS.md`](docs/STATUS.md:1) is accurate. A future reader should know the wider count is 8.
- Trigger accounting is correct. The revisit trigger needs the PowerPoint shard over 600 s in two consecutive runs. This run is the first such observation under sharding. The trigger has not fired. The claim states exactly this.
- [`docs/STATUS.md`](docs/STATUS.md:1) and [`docs/04-TEST-STRATEGY.md`](docs/04-TEST-STRATEGY.md:295) match the artifacts on shard order, deadlines, class counts, wall times, and lump count.
- No `EXCEL` or `POWERPNT` process was running when the verifier checked. The working tree was clean before this append. The diagnosis file was tracked in the fix commit, as the status check requires.

### Gates run by the verifier

- Run: Pester on [`scripts/verify-office.Tests.ps1`](scripts/verify-office.Tests.ps1:1). Result: 67 of 67 passed.
- Run: PSScriptAnalyzer on both changed script files with repo settings. Result: 0 findings.
- Run: direct trx counts, run-report read, process check, tree check. Results above.
- Not run: the live gate. Not run: [`scripts/verify-quick.ps1`](scripts/verify-quick.ps1:1). Not run: [`scripts/verify.ps1`](scripts/verify.ps1:1). The claimed full-gate passes rest on the implementer report and the [`docs/STATUS.md`](docs/STATUS.md:1) record. Nothing targeted contradicted them.

NEXT: orchestrator records this verdict. No code change is required. The two low observations can ride the next touch of these files.

## Lump probe

Probe only — no permanent code change. All probe edits were reverted (`git status` clean, `git diff` empty at the end of this probe; verified after revert). Live runs: 2 targeted runs of
[`PowerPointTargetDecisionIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:24) only (12 tests each, both 12/12 passed), run 1 in 305 s with 4 lump bodies, run 2 in 188 s with 2 lump bodies plus one 25.3 s partial. Prerequisites checked before each run: no user `EXCEL`/`POWERPNT` process (`tasklist` empty), `pwsh` 7.7.1, Console session. The full gate was not run.

### Artifact analysis (39 archived runs, 468 bodies)

Extraction over every non-soak TRX under [`scripts/_artifacts/office-evidence/`](scripts/_artifacts/office-evidence/office-20261212-125619964-office-20261212-123442632-powerpoint.trx): 39 runs carry the class (2026-11-21 to 2026-12-12), 55 lump bodies (>30 s). Execution order inside the class is fixed across all 39 runs. Lump magnitude: 61.38–62.17 s (median 61.6 s); non-lump median 4.22 s. The lump is **not** first-test-in-class: position 1 lumps in only 6/39 runs.

| Pos | Body | Lumps /39 | Non-lump median (s) | Non-lump max (s) |
|---|---|---|---|---|
| 1 | [`The_standard_editing_view_is_measured_and_decided_consistently`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:302) | 6 | 4.3 | 10.7 |
| 2 | [`A_windowless_presentation_is_refused_NoWindow`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:110) | 0 | 3.3 | 4.8 |
| 3 | [`A_read_only_presentation_is_refused_ReadOnlyPresentation`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:206) | 3 | 4.4 | 25.0 |
| 4 | [`Existing_power_point_with_an_active_slide_proceeds_and_attaches_without_a_start`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:69) | 6 | 4.1 | 7.0 |
| 5 | [`The_slide_sorter_view_is_refused_UnsupportedView`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:130) | 8 | 4.1 | 6.8 |
| 6 | [`The_outline_view_is_refused_or_reported_as_the_host_normalises_it`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:152) | 1 | 4.2 | 7.8 |
| 7 | [`A_foreground_protected_view_is_refused_over_an_open_deck`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:329) | 14 | 4.0 | 6.5 |
| 8 | [`Two_presentations_resolve_the_active_deck_not_the_first_one`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:278) | 11 | 4.1 | 7.0 |
| 9 | [`A_protected_view_with_no_presentation_is_refused_ProtectedView`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:236) | 0 | 5.4 | 10.5 |
| 10 | [`A_presentation_with_no_slides_is_refused_NoSlide`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:90) | 6 | 4.0 | 6.7 |
| 11 | [`A_running_slide_show_is_refused_SlideShowActive`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:183) | 0 | 4.1 | 12.1 |
| 12 | [`New_power_point_with_no_presentations_decides_CreatePresentation`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:30) | 0 | 6.4 | 15.1 |

Discriminators from the artifacts alone:

- Position 7 lumps most often (14/39) yet its TRX output in lump runs still reads `protected-view-open not exercisable: hresult=0x80004005` — the body returns before any adapter resolve, so the guarded view reads cannot explain its lump. Its path is fixture-only: [`Initialize`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:125), [`SavePrimaryPresentationToTemp`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:330), [`OpenProtectedView`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:395), [`DisposeAsync`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:693).
- Position 12 cold-starts PowerPoint through the adapter alone and never lumps (0/39), which rejects cold `new PowerPoint.Application()` as the sole cause.
- Positions 2, 9, 11, 12 never lump; all four either have no windowed deck at resolve time or skip the resolve/view read entirely.
- The same ~61.6 s lump appears in other PowerPoint classes (e.g. `The_slide_sorter_view_maps_to_UnsupportedView` 7 times, `Row_12_powerpoint_paste_refusal_removes_residue` once at 61.5 s in the sharded PASS run), so the segment is shared fixture/adapter infrastructure, not this class's bodies.

### Wait inventory (complete path: fixture + adapter + resolver)

| Wait | Where | Bound | Condition |
|---|---|---|---|
| Graceful-exit poll | [`EnsureOwnedProcessesExitedAsync`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:853) | 10 s ([`_gracefulExitTimeout`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:76)), 100 ms interval | Owned `POWERPNT` PID+start-time identity gone |
| No-PowerPoint poll (position 12 only) | [`WaitForNoPowerPointAsync`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:397) | 15 s, 100 ms interval | No `POWERPNT` process in snapshot |
| Adapter retry loop | [`PowerPointRetryLoop.Execute`](src/GanttCreator.Office/PowerPointRetryLoop.cs:64) | Attempt cap 3 ([`DefaultMaxAttempts`](src/GanttCreator.Office/PowerPointTransientRetryPolicy.cs:36)), no sleep, no clock | Transient HRESULT only (`0x80010001`, `0x8001010A`, `0x8001010B` class) |
| Kill escalation | [`EnsureOwnedProcessesExitedAsync`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:853) | Unbounded `WaitForExitAsync` after `Kill(entireProcessTree: true)` | Only after the 10 s poll expires |
| GC passes | [`DisposeAsync`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:693) | Two `GC.Collect()` + `GC.WaitForPendingFinalizers()` | Unconditional, every teardown |

No `Thread.Sleep` and no fixed delay exists on this path. No wait in the inventory can produce a 57 s excess except the unbounded `WaitForExitAsync` after a kill — and the probe below shows the time is not there.

### Instrumented probe (2 runs, reverted)

Run 1 timed every fixture segment (`newApp`, `Presentations.Add`, `Slides.Add`, `SaveAs`, `OpenReadOnly`, `OpenProtectedView`, `Close`, `Quit`, dispose poll) and every adapter stage via [`ReadStage`](src/GanttCreator.Office/PowerPointTransferAdapter.cs:522) / [`ReadOptionalStage`](src/GanttCreator.Office/PowerPointTransferAdapter.cs:535), logging segments over 1 s to test output. Result: 4 lump bodies (64.8 s, 61.4 s, 61.5 s, 61.5 s) and one 24.9 s partial, with **no instrumented segment over 1 s in any lump body** — every COM call in `Initialize`, the resolve (including the view reads), `SaveAs`, `OpenProtectedView`, `Close`, `Quit` and the exit poll was fast. That rejects the cold-activation suspect at [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:128) / [`PowerPointTransferAdapter.cs`](src/GanttCreator.Office/PowerPointTransferAdapter.cs:100) and the guarded view reads as the blocking segment.

Run 2 (permitted: run 1 inconclusive on the exact segment and the lump reproduced) additionally timed the unwrapped segments: process snapshots, `DescribeOwnedBuild`, fixture `ReleaseProxies`, the GC block, adapter `Capture`, `ReadApplicationFacts`, and adapter `ReleaseAll`. Result: the lump is inside fixture teardown proxy release —

- [`Existing_power_point_with_an_active_slide_proceeds_and_attaches_without_a_start`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:69): body 61.46 s, `Dispose.ReleaseProxies` 60,174 ms.
- [`Two_presentations_resolve_the_active_deck_not_the_first_one`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:278): body 61.47 s, `Dispose.ReleaseProxies` 60,176 ms.
- [`A_read_only_presentation_is_refused_ReadOnlyPresentation`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:206): body 25.33 s, `Dispose.ReleaseProxies` 22,969 ms (the same ~25 s partial appeared in run 1 at 24.91 s).
- Non-lump bodies: `ReleaseProxies` 2.3–2.7 s where logged; adapter `ReleaseAll` never exceeded 1 s in either run; the GC block never exceeded 1 s.

### Verdict

**Exact segment (fact, measured twice):** [`ReleaseProxies()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:840), called at [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:758) in [`DisposeAsync`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:693), which calls [`PowerPointProxyOwnership.ReleaseAll()`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:74) — a reverse-order loop of `Marshal.ReleaseComObject` per proxy at [`ReleaseCore`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:103).

**Mechanism (inference, basis below):** the fixture releases its proxies **after** [`_application.Quit()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:750). Each release is an RPC `IUnknown::Release` to a PowerPoint process that is already shutting down; intermittently one release blocks for ~60 s (60,174 ms and 60,176 ms measured — a 60 s class timeout plus ~0.17 s) before returning or being refused. The adapter's identical release loop never blocks in either probe run because it runs while the server is alive and idle, and the production adapter never calls `Quit` — so this is a **test-fixture teardown artifact, not production behaviour**. Confidence: high for the segment (direct `Stopwatch` measurement inside the segment, twice, matching body totals to ~1.3 s); medium for the RPC-to-shutting-down-server mechanism; low for which individual proxy's release blocks (the loop was timed as a whole, not per proxy).

**Fixable? Yes — in the fixture only.** Ranked options (none implemented; probe-only mandate):

| # | Option | Saving estimate | Risk / coverage impact |
|---|---|---|---|
| 1 | Release all non-`Application` proxies **before** `Quit()`, keep only the `Application` proxy for `Quit()`, release it last | Removes the lump if the blocking release is a deck/slide proxy (the majority of releases); 0 if it is the `Application` release itself. Baseline also drops part of the 2.4 s release cost | Low. Same proxies released exactly once; `Quit` still called on the owned host. Needs the per-proxy identity to confirm — a one-run follow-up probe timing each `ReleaseCore` call |
| 2 | Skip `ReleaseAll` after `Quit()` entirely and rely on the existing GC passes + 10 s poll/kill escalation | Up to ~57 s per lump plus ~2.4 s baseline per body (~29 s/class baseline) | Medium. RCW finalizers perform the same releases on the finalizer thread, so the block may move into `WaitForPendingFinalizers` instead of disappearing; process-exit proof weakens to the poll/kill path that already exists |
| 3 | Kill-first teardown for fixture-owned hosts (skip graceful `Quit` + release; the owned process is already poll-and-kill escalated) | ~57 s per lump + ~2.4 s baseline per body | Medium-high. Teardown no longer exercises graceful quit; a failed kill risks orphans (mitigated by the existing manifest sweep). Changes what every PowerPoint fixture body proves about teardown |
| 4 | Accept the lump (current sharded gate already absorbs it: PowerPoint shard PASS at 686.1 s vs 900 s) | 0 | None. Revisit only if the >600 s twice-consecutively trigger fires |

Recommended next step if pursued: option 1, preceded by a per-proxy timing probe (one targeted run) to identify which release blocks. Expected saving if the blocker is a non-`Application` proxy: the full ~57 s × observed lump rate (~1.4 lumps/run in this class over 39 runs, plus lumps in the other five PowerPoint classes).

**Unknowns remaining:** which proxy's `ReleaseComObject` blocks (loop timed whole); why the read-only body blocks ~23 s rather than ~60 s (partial timeout? several slow releases summing?); why positions 9 and 11 release in <1 s while most bodies take ~2.4 s; whether the same post-`Quit` release block affects the Excel fixture teardown (out of scope here — Excel bodies show no 61 s lumps in any archived run).

Not run: the full live gate. Probe edits reverted; `git status` clean and `git diff` empty after revert (only this appendix is a permanent change).

## Lump fix attempt (option 1) — NOT-FIXED, reverted

Option 1 from the table above was implemented fixture-only and measured live. **Verdict: NOT-FIXED.** The blocking release is the `Application` proxy release itself — option 1's predicted zero-saving case. The fix was reverted (`git checkout` on the fixture, instrumentation included); no production code was changed at any point, and neither option 2 (skip post-`Quit` release) nor option 3 (kill-first) was escalated to, per the task boundary: option 2 still needs finalizer/process-exit safety evidence that this attempt did not produce.

### What was implemented (temporary, reverted)

In [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:693) only: the `Application` proxy moved to its own [`PowerPointProxyOwnership`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:74) tracker (`_applicationOwnership`, three acquisition sites); [`DisposeAsync`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:693) released all non-`Application` proxies before `Quit()` and the `Application` proxy after it. Graceful `Quit()` still called on fixture-started hosts only, process-exit verification unchanged, every proxy still released exactly once through the unchanged production helper. Build: 0 errors.

### Targeted live runs (12/12 passed each; no user `EXCEL`/`POWERPNT` before either run)

Same harness shape as the probe: Release, `Category=OfficeIntegration&FullyQualifiedName~PowerPointTargetDecisionIntegrationTests`, TRX logger.

| Run | Total (body sum) | Lumps (>30 s) | Partial | Max body |
|---|---|---|---|---|
| Probe run 1 (baseline, whole-loop release) | 305 s | 4 | — | ~64.8 s |
| Probe run 2 (baseline) | 188 s | 2 | 25.3 s | 61.5 s |
| Fix run 1 (option 1, no instrumentation) | ~421 s | 6 (61.5–62.9 s) | 25.9 s | 62.9 s |
| Fix run 2 (option 1 + temporary per-phase timing, reverted) | ~420 s | 6 (61.4–61.7 s) | 24.9 s | 61.7 s |

### Per-phase evidence (fix run 2, temporary instrumentation)

Each teardown timed three phases separately (log file in the test output directory, deleted after; instrumentation reverted with the fix):

- Pre-`Quit` non-`Application` release: **0–517 ms** across all 12 teardowns (mostly <31 ms; 0–11 proxies per teardown).
- `Quit()`: **0–202 ms**.
- Post-`Quit` `Application` release (exactly 1 proxy): **60,024–60,052 ms in the 6 lump teardowns**, 22,922 ms in the partial (`A_read_only_presentation_is_refused_ReadOnlyPresentation`, body 24.9 s), ~2.3–2.7 s in four non-lump teardowns, 0 ms in one.

So the probe's whole-loop 2.3–2.7 s non-lump baseline decomposes as ~2.4 s for the `Application` release plus ~0–0.5 s for everything else, and the ~60 s lump sits entirely in that single post-`Quit` `Application` release. Confidence: **high** that option 1 cannot fix the lump (direct per-phase measurement, consistent with both runs' body totals). Confidence **low** on why the lump rate was higher in these two runs (6 lumps + 1 partial each) than in the probe runs (4, then 2 + partial) and the 39-run historical average (~1.4/run): candidates are host state on the day, or the shorter `Quit()`-to-`Application`-release gap after the reorder raising the block probability. Two runs cannot separate those; the rate question is recorded, not resolved.

### What remains

- Option 4 (accept; current sharded gate absorbs the lump) stands. Revisit trigger unchanged: PowerPoint shard >600 s in two consecutive runs.
- Option 2 (skip the post-`Quit` release, rely on GC finalizers + the existing poll/kill escalation) is now the only fixture-only candidate that addresses the measured segment, but it needs evidence this attempt did not gather: that the block does not simply move into `WaitForPendingFinalizers`, and that process-exit proof stays sound. Do not implement it on the strength of this section alone.
- The ~2.4 s/body `Application`-release baseline is part of the same segment: any future fix there also removes that baseline (~29 s per 12-body class run).
- Not run: the full live gate (`verify-office.ps1`). Targeted class runs only, per the task scope; the script has no PowerPoint-shard-only invocation and none was invented.

## Lump fix verification

VERDICT: NOT-FIXED conclusion is SOUND. Revert is clean. Recommendation: V1-PROBE (fixture-only, instrumented, revert if the criterion fails); V2 is not recommended; ACCEPT-LUMP (option 4) remains the fallback and the current state.

SCOPE: [`plans/powerpoint-test-duration-diagnosis.md`](plans/powerpoint-test-duration-diagnosis.md:580) lump probe and fix-attempt sections, [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:693) teardown, [`PowerPointProxyOwnership.cs`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:74), commit `b6b5fbc8`, and [`docs/STATUS.md`](docs/STATUS.md:1). No live tests were run by this verifier. No build was run. The claimed `verify-quick.ps1` PASS (392.8 s) rests on the implementer report; it was not re-run.

### 1. Revert cleanliness (fact, observed)

- `git status --short` is empty. `git diff HEAD --stat` is empty. The tree-clean claim holds.
- `git show --name-status b6b5fbc8` lists exactly two files: [`docs/STATUS.md`](docs/STATUS.md:1) and [`plans/powerpoint-test-duration-diagnosis.md`](plans/powerpoint-test-duration-diagnosis.md:654). No fixture file and no production file is in the commit. No production diff exists in the working tree.
- Current teardown order in [`DisposeAsync()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:693) is the pre-attempt order: close presentations, [`Quit()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:750), [`ReleaseProxies()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:840) at line 758, GC passes, then [`EnsureOwnedProcessesExitedAsync()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:853) at line 762. [`ReleaseAll()`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:74) walks reverse order, so the `Application` proxy releases last.
- No instrumentation remnants: a search of [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:693) finds no `_applicationOwnership` field and no per-phase timing. The one [`Stopwatch`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:860) hit is the pre-existing graceful-exit timer inside [`EnsureOwnedProcessesExitedAsync()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:853).
- `scripts/_artifacts/prepend-status.ps1` is not untracked junk. [`git check-ignore`](.gitignore:470) matches it under `scripts/_artifacts/` at [`.gitignore`](.gitignore:470) line 470. It correctly stays out of `git status`.
- No `POWERPNT.EXE` or `EXCEL.EXE` process was running at check time (`tasklist` returned no matching tasks for both).

### 2. Conclusion soundness (fact for the segment; the rate question stays open)

The per-phase numbers entail option-1 failure. Pre-`Quit()` non-`Application` release took 0–517 ms in all 12 teardowns of fix run 2. [`Quit()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:750) took 0–202 ms. The single post-`Quit()` `Application` release took 60,024–60,052 ms in the 6 lump teardowns. Option 1 only moves the non-`Application` releases. It cannot remove time from a segment it does not touch. The recorded appendix at [`plans/powerpoint-test-duration-diagnosis.md`](plans/powerpoint-test-duration-diagnosis.md:666) matches the claim: fix run 1 ~421 s with 6 lumps (61.5–62.9 s) plus a 25.9 s partial; fix run 2 ~420 s with 6 lumps (61.4–61.7 s) plus a 24.9 s partial; probe baselines 305 s/4 lumps and 188 s/2 lumps plus a 25.3 s partial. [`docs/STATUS.md`](docs/STATUS.md:1) line 1 records the same numbers and claims no fix.

The lump-rate increase (6 + partial in both fix runs, against 4 and 2 + partial in the probe runs and ~1.4 lumps/run over 39 archived runs) does not undermine NOT-FIXED. It strengthens it for option 1 as implemented: the reorder made the outcome worse, not better. Two candidate causes remain open. Host state on the day is one. A shorter `Quit()`-to-`Application`-release gap is the other: option 1 releases the `Application` proxy sooner after `Quit()`, while the server is less far into shutdown. Fix run 1 had no instrumentation and still showed 6 lumps, so instrumentation alone does not explain the rate. What n=2 can support: the segment location, because run 2 timed each phase directly. What n=2 cannot support: any attribution of the rate change, and any claim that the baseline rate itself moved. The diagnosis records exactly this limit at [`plans/powerpoint-test-duration-diagnosis.md`](plans/powerpoint-test-duration-diagnosis.md:681). That record is honest.

One adjacent observation, outside the fix scope: the ~2.4 s baseline sits in the same `Application` release segment. Any variant that removes the segment also removes that baseline. The diagnosis already states this at [`plans/powerpoint-test-duration-diagnosis.md`](plans/powerpoint-test-duration-diagnosis.md:687).

### 3. Variant adjudication

#### V1 — wait for process exit, then release: V1-PROBE

Design under review: [`Quit()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:750), then poll for owned-process exit using the existing 10 s bound at [`_gracefulExitTimeout`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:76), then [`ReleaseAll()`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:74) with the `Application` proxy last.

(a) Release after confirmed exit. Inference, not fact: once the server process is gone, the RPC stub behind the RCW has no live endpoint. [`ReleaseCore()`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:103) calls [`Marshal.ReleaseComObject()`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:104) through [`Marshal.IsComObject()`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:104). A dead server should refuse fast with a `COMException` (RPC server-unavailable class), not block for 60 s. [`ReleaseAll()`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:74) catches `COMException` and `ArgumentException` at line 85 and records the HRESULT when a callback exists. The fixture constructs the tracker with no callback at [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:82), so a refused release stays silent there. That silence is pre-existing behaviour, not new in V1. No repo precedent proves the fast-fail: the Excel fixture releases its `Application` proxy at [`OfficeFixture.cs`](tests/GanttCreator.Office.IntegrationTests/OfficeFixture.cs:1072) before its exit poll at [`OfficeFixture.cs`](tests/GanttCreator.Office.IntegrationTests/OfficeFixture.cs:1105), and the PowerPoint fixture does the same today. V1 reverses an ordering no fixture currently uses. Unknown: whether [`Marshal.ReleaseComObject()`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:104) on a disconnected RCW always throws `COMException`, or can throw another type that escapes the catch at [`PowerPointProxyOwnership.cs`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:85) and aborts the remaining releases. Only a live probe settles this.

(b) Risks. First, the poll may never succeed before release. The Excel fixture records at [`OfficeFixture.cs`](tests/GanttCreator.Office.IntegrationTests/OfficeFixture.cs:1128) that unreleased proxies keep the `Application` reference count above zero, so [`Quit()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:750) returns without terminating the process. The PowerPoint graceful poll reads 0–1 ms today at [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:69), but that reading is taken after release and GC. It does not prove the process exits while proxies are still held. If held proxies delay exit, V1 burns the full 10 s bound on every teardown (~120 s per 12-body class run) and then kills. That outcome is worse than the current ~2.4 s/body baseline. Second, the hang case: if the poll expires with the process alive, releasing into a still-shutting-down server can block again. V1 must therefore kill and wait before releasing in that case, not release first. The existing kill path at [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:877) (identity check, `Kill(entireProcessTree: true)`, unbounded [`WaitForExitAsync()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:881)) must be preserved and reused, split so the poll phase runs before release and the kill phase runs before release only when the poll expires. Third, [`LastGracefulExitElapsedMs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:106) semantics must stay honest: it must record the pre-release poll duration, so a deadline burn stays visible.

(c) Invariants. Graceful-`Quit()` proof is preserved: [`Quit()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:750) is still called on fixture-started hosts only, and the poll still measures unaided exit before any kill. Exactly-once release is preserved: [`ReleaseAll()`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:74) clears the tracked list before releasing at line 77, unchanged. No production code changes: the reorder lives in [`DisposeAsync()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:693) only, and [`PowerPointProxyOwnership.cs`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:74) stays untouched.

#### V2 — skip the post-`Quit()` release: not recommended

Skipping [`ReleaseAll()`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:74) hands the same releases to RCW finalizers. [`DisposeAsync()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:693) already runs [`GC.WaitForPendingFinalizers()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:760) after release. Under V2 that call waits for the finalizer thread to perform the identical RPC releases into the shutting-down server. The 60 s block likely moves into the GC segment instead of disappearing. Finalizer order is also nondeterministic, and unreleased RCWs can leak into the next teardown in the same test host, where the next GC pass absorbs them at an unpredictable point. V1 removes the server from the equation before releasing; V2 does not. V2 is strictly weaker evidence-wise and adds nondeterminism. Do not probe V2 unless V1 fails on poll-burn grounds and a separate finalizer-timing probe is designed.

#### ACCEPT-LUMP (option 4): fallback, currently in force

The sharded gate absorbs the lump today (PowerPoint shard PASS at 686.1 s against a 900 s deadline). Accepting costs nothing now. It stays the correct state if the V1 probe fails its criterion. Revisit trigger unchanged: PowerPoint shard over 600 s in two consecutive runs.

#### V1 probe protocol (exact)

1. Fixture-only temporary change in [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:693): split [`EnsureOwnedProcessesExitedAsync()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:853) into a poll phase (existing 10 s bound, 100 ms interval, sets [`LastGracefulExitElapsedMs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:106)) and a kill phase (existing identity check and kill at [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:869)). New order: close, [`Quit()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:750), poll, kill-if-alive, [`ReleaseProxies()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:840), GC passes. Temporary per-phase timing logs poll elapsed, kill count, and release elapsed per teardown. Revert after measurement, as with option 1.
2. Prerequisites per run: no user `EXCEL`/`POWERPNT` process, interactive console session. Targeted class only: [`PowerPointTargetDecisionIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:24), 12 tests, Release configuration, TRX logger. Same harness shape as the probe and fix runs.
3. Runs: 2 consecutive targeted runs. Both must pass 12/12.
4. Success criterion (all must hold in both runs): zero bodies over 30 s; release segment under 5 s in every teardown; poll-before-release under 2 s in at least 11 of 12 teardowns (no routine deadline burn); zero kills; no orphan `POWERPNT` process after either run. The release-segment bound is the primary mechanistic criterion. The zero-lump bound is secondary: at the historical per-body lump rate (55 lumps in 468 bodies, ~11.8%), zero lumps in 24 bodies has probability ~5% under the baseline, so two clean runs support but do not alone prove the fix.
5. Failure criterion (any one reverts V1 and returns to ACCEPT-LUMP): any body over 30 s with a release segment over 30 s; poll-before-release hitting the 10 s bound in more than 1 teardown per run; any kill issued; any non-`COMException` escaping [`ReleaseAll()`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:74) during post-exit release; any orphan process.
6. If V1 succeeds, the permanent change still needs the normal gates: targeted proof, `verify-quick.ps1`, and a full live gate run before any claim of fixed. A probe success is not a fix claim.

### 4. STATUS and docs honesty (fact)

[`docs/STATUS.md`](docs/STATUS.md:1) line 1 records NOT-FIXED, the revert, the per-phase numbers, and the unchanged revisit trigger. It claims no fix. It states the full live gate was not run. The diagnosis appendix at [`plans/powerpoint-test-duration-diagnosis.md`](plans/powerpoint-test-duration-diagnosis.md:654) matches. No defect found in the record.

### 5. Defects in the attempt record

None at P0 or P1. One P2 observation, nice-to-have: the fix-attempt section does not state whether the two fix runs shared one host session with the probe runs. That missing fact is why the lump-rate cause stays open. It does not affect the NOT-FIXED verdict, which rests on direct per-phase timing.

NEXT: orchestrator decides whether to commission the V1 probe above. Code mode implements nothing until that decision. If no probe is commissioned, ACCEPT-LUMP stands and the revisit trigger governs.

## Lump fix V1 probe — FAILED, reverted (ACCEPT-LUMP stands)

V1 was implemented fixture-only per the verifier protocol above and measured live. **Verdict: FAILED on the binding criteria; reverted.** [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:693) is back at HEAD (`git checkout`); no production code was changed at any point. ACCEPT-LUMP (option 4) stands; revisit trigger unchanged (PowerPoint shard >600 s in two consecutive runs).

### What was implemented (temporary, reverted)

In [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:693) only: [`EnsureOwnedProcessesExitedAsync()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:853) split into a poll phase (existing 10 s bound at [`_gracefulExitTimeout`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:76), 100 ms interval, sets [`LastGracefulExitElapsedMs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:106) from the pre-release poll only) and a kill phase (existing identity check and kill at [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:877), returning a kill count). New teardown order: close, [`Quit()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:750), poll, kill-if-alive, [`ReleaseProxies()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:840) / [`ReleaseAll()`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:74), GC passes. Temporary per-teardown instrumentation (poll ms, kill count, release ms to a log file in the test output directory) was reverted with the fix. Build: 0 errors. One pre-protocol `cmd` invocation failed on shell quoting before any test ran (no TRX, no probe log); it consumed no protocol run and is recorded here for completeness.

### Targeted live runs (12/12 passed each; no user `EXCEL`/`POWERPNT` before either run)

Same harness as the probe and option-1 runs: Release, `Category=OfficeIntegration&FullyQualifiedName~PowerPointTargetDecisionIntegrationTests`, TRX logger.

| Run | Wall | Body sum | Max body | Lumps (>30 s) | Release max | Poll <2 s | Kills | Orphans |
|---|---|---|---|---|---|---|---|---|
| V1 run 1 | 134 s | ~134.2 s | 12.5 s | 0 | 10 ms | 0/12 | 11 | 0 |
| V1 run 2 | 133 s | ~133.6 s | 12.4 s | 0 | 10 ms | 0/12 | 11 | 0 |
| Probe run 1 (baseline) | — | 305 s | ~64.8 s | 4 | ~60.2 s (lump teardowns) | — | 0 | 0 |
| Probe run 2 (baseline) | — | 188 s | 61.5 s | 2 + 25.3 s partial | 60,176 ms | — | 0 | 0 |
| Option-1 fix runs (baseline) | — | ~421 s / ~420 s | 62.9 s / 61.7 s | 6 + partial each | 60,024–60,052 ms | — | 0 | 0 |

Per-teardown probe lines, both runs: poll 10,001–10,059 ms with `kills=1` in 11 of 12 teardowns; the remaining teardown polled 2,511 ms / 2,501 ms with `kills=0`; release 0–10 ms in every teardown; no non-`COMException` escaped [`ReleaseAll()`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:74); no orphan `POWERPNT` process after either run.

### Criteria checklist (verifier protocol)

| Criterion | Run 1 | Run 2 |
|---|---|---|
| 12/12 passed | PASS | PASS |
| Zero bodies >30 s | PASS (max 12.5 s) | PASS (max 12.4 s) |
| Release segment <5 s every teardown | PASS (max 10 ms) | PASS (max 10 ms) |
| Poll-before-release <2 s in ≥11/12 teardowns | **FAIL (0/12)** | **FAIL (0/12)** |
| Zero kills | **FAIL (11)** | **FAIL (11)** |
| No orphan process | PASS | PASS |
| No non-`COMException` escaping [`ReleaseAll()`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:74) | PASS (none observed) | PASS (none observed) |

Failure criteria triggered in both runs: any kill issued; poll deadline burn in more than 1 teardown per run (11 of 12).

### Mechanism conclusion

The dead-server half of V1 works exactly as adjudicated: once the process is gone (exited or killed), [`ReleaseAll()`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:74) completes in 0–10 ms instead of blocking ~60 s. The poll half cannot succeed routinely: with proxies still held, the owned process does not exit after [`Quit()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:750) — the held RCWs keep the server's reference count above zero, the same effect the Excel fixture records at [`OfficeFixture.cs`](tests/GanttCreator.Office.IntegrationTests/OfficeFixture.cs:1128). So 11 of 12 teardowns in each run burned the full 10 s bound and were killed; the one unaided exit took ~2.5 s. Confidence: **high** — identical pattern in 22 of 24 teardowns across two runs. V1's total (~134 s) is lower than the lump baselines only because a 10 s burn plus kill is cheaper than a 60 s blocked release; it converts every teardown into a deadline burn ending in a kill, destroys the graceful-`Quit()` proof the fixture exists to exercise, and is worse than the current ~2.4 s/body non-lump baseline. Per the binding protocol it is rejected without iterating variants; V2 remains not recommended by the verifier and was not probed.

### What remains

- ACCEPT-LUMP stands. Revisit trigger unchanged: PowerPoint shard >600 s in two consecutive runs.
- Not run: the full live gate (`verify-office.ps1`). Targeted class runs only, per the task scope.

## V1 verification

VERDICT: SOUND-REVERT. The V1 failure criteria were applied correctly. The revert is clean. Recommendation: CLOSE-ACCEPT-LUMP. No further variant is worth probing.

SCOPE: The lump probe at [`plans/powerpoint-test-duration-diagnosis.md`](plans/powerpoint-test-duration-diagnosis.md:580), the option-1 attempt at [`plans/powerpoint-test-duration-diagnosis.md`](plans/powerpoint-test-duration-diagnosis.md:654), the prior verification at [`plans/powerpoint-test-duration-diagnosis.md`](plans/powerpoint-test-duration-diagnosis.md:690), the V1 outcome at [`plans/powerpoint-test-duration-diagnosis.md`](plans/powerpoint-test-duration-diagnosis.md:752), current [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:693) teardown, [`PowerPointProxyOwnership.cs`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:74), and docs commit `76efd1d1`. No live tests were run by this verifier. No build was run. The claimed [`verify-quick.ps1`](scripts/verify-quick.ps1:1) PASS rests on the implementer report. It was not re-run.

TOP RISK: None open. The lump stays accepted under sharding. The revisit trigger governs any future work.

### 1. Revert cleanliness (fact, observed)

- [`git log --oneline -3`](plans/powerpoint-test-duration-diagnosis.md:752) shows `76efd1d1` at HEAD. Its parent is `b6b5fbc8`. No fixture commit sits between them.
- [`git show --stat 76efd1d1`](plans/powerpoint-test-duration-diagnosis.md:752) lists exactly two files. They are [`docs/STATUS.md`](docs/STATUS.md:1) and [`plans/powerpoint-test-duration-diagnosis.md`](plans/powerpoint-test-duration-diagnosis.md:752). No fixture file is in the commit. No production file is in the commit.
- [`git diff HEAD`](plans/powerpoint-test-duration-diagnosis.md:752) is empty. The diff on [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:693) alone is empty. The diff on [`PowerPointProxyOwnership.cs`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:74) alone is empty.
- [`git status --short`](plans/powerpoint-test-duration-diagnosis.md:752) is empty. The tree is clean.
- The file [`scripts/_artifacts/status-entry.md`](scripts/_artifacts/status-entry.md:1) is not tracked junk. [`git check-ignore`](.gitignore:470) matches it under [`scripts/_artifacts/`](.gitignore:470) at [`.gitignore`](.gitignore:470) line 470. [`git ls-files`](plans/powerpoint-test-duration-diagnosis.md:752) returns nothing for it. It stays out of status correctly.
- Current teardown order in [`DisposeAsync()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:693) is the pre-V1 order. [`Quit()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:750) runs first. [`ReleaseProxies()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:758) runs at line 758. The GC passes run at [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:759). [`EnsureOwnedProcessesExitedAsync()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:853) runs last at line 762.
- [`EnsureOwnedProcessesExitedAsync()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:853) is one method again. It polls at [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:860) and kills at [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:880). No split poll phase remains. No kill-count return remains.
- No instrumentation remains. A search of [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:693) finds no per-teardown timing log. The one [`Stopwatch`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:860) hit is the pre-existing graceful-exit timer.
- No `POWERPNT.EXE` process was running at check time. No `EXCEL.EXE` process was running at check time. [`tasklist`](plans/powerpoint-test-duration-diagnosis.md:752) returned no matching tasks for both names. This verifier ran that check twice.

### 2. Criteria application (fact, observed)

The binding protocol sits at [`plans/powerpoint-test-duration-diagnosis.md`](plans/powerpoint-test-duration-diagnosis.md:738). Success needs every criterion in both runs. Failure needs any one trigger. The triggers include any kill issued. They also include poll burn in more than one teardown per run.

The V1 numbers sit at [`plans/powerpoint-test-duration-diagnosis.md`](plans/powerpoint-test-duration-diagnosis.md:764). Run 1 shows 0 of 12 polls under 2 s. Run 2 shows 0 of 12 polls under 2 s. Each run shows 11 kills. The allowed burn count is 1 per run. The required fast-poll count is 11 of 12. The observed counts miss by the widest possible margin. No borderline judgement was needed.

The passing criteria do not offset the failures. The protocol requires all criteria together. Zero lumps alone is not success. A 134 s wall time alone is not success. The checklist at [`plans/powerpoint-test-duration-diagnosis.md`](plans/powerpoint-test-duration-diagnosis.md:776) records each criterion correctly. The revert was mandatory under the protocol. It was not discretionary.

### 3. Mechanism soundness (fact for the pattern; inference for the cause)

The refcount explanation fits all three datasets. The baseline shows [`Quit()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:750) fast and [`ReleaseAll()`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:74) blocking for about 60 s in lump teardowns. The option-1 data at [`plans/powerpoint-test-duration-diagnosis.md`](plans/powerpoint-test-duration-diagnosis.md:679) puts the full block in the single post-[`Quit()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:750) `Application` release. The V1 data at [`plans/powerpoint-test-duration-diagnosis.md`](plans/powerpoint-test-duration-diagnosis.md:772) shows the process staying alive while proxies are held. It then shows release completing in 0 to 10 ms once the process is gone.

One mechanism explains the whole pattern. Process exit needs the server reference count at zero. Release into a shutting-down server blocks intermittently. Release into a dead server refuses fast. The Excel fixture records the same refcount effect at [`OfficeFixture.cs`](tests/GanttCreator.Office.IntegrationTests/OfficeFixture.cs:1128). It states that unreleased proxies keep the count above zero after [`Quit()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:750).

The one unaided exit fits this mechanism. It polled 2,511 ms in run 1 and 2,501 ms in run 2. The server sometimes finishes shutdown without client releases. That exit still fails the under-2-s criterion. The count of 0 of 12 is correct. It is not 1 of 12.

A poll implementation bug does not fit the data. The same poll reads 0 to 1 ms after release in the current fixture. The comment at [`PowerPointFixture.cs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:69) records that reading. The V1 poll also detected the one unaided exit at about 2.5 s. A broken poll cannot return early once and burn correctly eleven times. The burn times cluster at 10,001 to 10,059 ms. That cluster matches the 10 s bound at [`_gracefulExitTimeout`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:76) plus one 100 ms interval.

The alternative that [`Quit()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:750) alone is incomplete is the same mechanism restated. It is not a competing explanation. Confidence stays high for the pattern. The exact server-side cause of the intermittent 60 s block stays an inference. The diagnosis states that limit at [`plans/powerpoint-test-duration-diagnosis.md`](plans/powerpoint-test-duration-diagnosis.md:790).

### 4. Remaining variants adjudication

#### (a) Background STA thread release with abandon-if-blocked: reject, do not probe

This variant releases the `Application` proxy on a background thread. It abandons that thread if the release blocks. It cannot meet the binding criteria together.

In a lump teardown it faces the same choice as V1. It waits the full block. Or it times out and kills. A kill destroys the graceful-exit proof that [`LastGracefulExitElapsedMs`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:106) exists to record. In a non-lump teardown it keeps the current 2.4 s release baseline. It gains nothing there.

The thread risks are concrete. [`PowerPointProxyOwnership`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:32) states at [`PowerPointProxyOwnership.cs`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:28) that the tracker is not thread-safe by design. Sharing it across threads breaks the ordering guarantee. [`ReleaseAll()`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:74) clears the tracked list at [`PowerPointProxyOwnership.cs`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:77) before releasing. An abandoned release therefore cannot be retried safely. Its completion state stays unknown. A blocked RPC thread leaks into later teardowns in the same test host. Whether a kill unblocks that RPC promptly is a guess. No evidence in this record settles it.

#### (b) [`Marshal.FinalReleaseComObject()`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:14) for the `Application` proxy: reject, do not probe

This variant breaks a stated invariant. [`PowerPointProxyOwnership.cs`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:12) states that the tracker never force-releases. It gives the reason at [`PowerPointProxyOwnership.cs`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:13). A PowerPoint proxy has stable COM identity. The RCW may be shared with another holder.

The mechanism also fails. Force-release still calls `IUnknown::Release` on the server stub. The block sits in that server call during shutdown. Asking more forcefully does not remove the server-side wait. The option-1 data shows one ordinary release blocking for 60,024 to 60,052 ms. A force-release loop has no plausible path to a faster result. It would also need a production helper change or a tracker bypass. Both sit outside the fixture-only boundary.

#### (c) V2 detach without release: rejection stands, do not probe

The prior rejection sits at [`plans/powerpoint-test-duration-diagnosis.md`](plans/powerpoint-test-duration-diagnosis.md:727). V1 data strengthens it. V1 proved the process stays alive while RCWs are held. Skipping release therefore leaves the server alive until finalizers run. [`GC.WaitForPendingFinalizers()`](tests/GanttCreator.Office.IntegrationTests/PowerPointFixture.cs:760) then waits for finalizer-thread releases into the shutting-down server. The block moves into the GC segment. It does not disappear. Finalizer order also breaks the reverse-order guarantee at [`PowerPointProxyOwnership.cs`](src/GanttCreator.Office/PowerPointProxyOwnership.cs:79).

#### (d) Accept the lump under sharding: CLOSE-ACCEPT-LUMP

The sharded gate absorbs the lump today. The PowerPoint shard passed at 686.1 s against a 900 s deadline. The record sits at [`plans/powerpoint-test-duration-diagnosis.md`](plans/powerpoint-test-duration-diagnosis.md:561). The >600 s trigger has fired once under sharding. It needs two consecutive runs. It has not fired.

Each further probe costs two live runs plus a full host-free gate. No remaining variant has a plausible mechanism that meets all binding criteria at once. Release before exit risks the 60 s block. Exit before release risks the 10 s burn plus a kill. That dilemma is now measured from both sides. Further probing would be hope, not mechanism. Close the lump as accepted. Revisit only when a trigger fires.

### 5. STATUS honesty (fact, observed)

[`docs/STATUS.md`](docs/STATUS.md:1) records the V1 probe as FAILED. It records both run totals. It records 0 of 12 fast polls and 11 kills per run. It claims no fix. It states the full live gate was not run. The numbers match [`plans/powerpoint-test-duration-diagnosis.md`](plans/powerpoint-test-duration-diagnosis.md:764).

One low observation, nice-to-have. The V1 entries name only the >600 s twice-consecutively trigger. The full trigger set sits in the sharding entry in the same file. It includes any PowerPoint timeout and sustained Excel time over 750 s. No evidence shows any trigger changed. This shorthand does not misstate the outcome.

### 6. Defects

None at P0 or P1. One P3 observation stands in section 5 above. It can ride the next touch of [`docs/STATUS.md`](docs/STATUS.md:1).

NEXT: Orchestrator closes ACCEPT-LUMP. No code mode work is commissioned. Revisit only on a stated trigger.

## Live gate verification (M4/M5 closure run)

VERDICT: M4/M5 CLOSED. Flake adjudication: FLAKE-UNRELATED. Trigger accounting confirmed: Y.
SCOPE: Docs commit `bd96a46f` on `44766a1b`; attempt-1 artifacts stamped `20261212-201624073`; attempt-2 artifacts stamped `20261212-203654461`; [`docs/STATUS.md`](docs/STATUS.md:1) line 1; trigger definitions at [`plans/powerpoint-test-duration-diagnosis.md`](plans/powerpoint-test-duration-diagnosis.md:464). The live gate was not re-run. No full verify was run.
COUNTS: 0 blockers, 0 high, 0 medium, 1 low.

TOP RISK: None open for M4/M5. The attempt-1 clipboard failure stays an open defect. It does not block closure.

### Artifact counts (fact, counted by this verifier from the trx files)

| Attempt | Shard | Results | Passed | Failed | NotExecuted | Duration sum | Trx span |
|---|---|---|---|---|---|---|---|
| 1 | excel | 104 | 103 | 1 | 0 | 587.3 s | 587.5 s |
| 1 | powerpoint | 45 | 44 | 0 | 1 | 501.3 s | 501.5 s |
| 2 | excel | 104 | 104 | 0 | 0 | 586.7 s | 586.9 s |
| 2 | powerpoint | 45 | 44 | 0 | 1 | 500.5 s | 500.5 s |

- Attempt-1 excel file: [`office-20261212-202620193-office-20261212-201624073-excel.trx`](scripts/_artifacts/office-evidence/office-20261212-202620193-office-20261212-201624073-excel.trx:1).
- Attempt-1 powerpoint file: [`office-20261212-203446032-office-20261212-201624073-powerpoint.trx`](scripts/_artifacts/office-evidence/office-20261212-203446032-office-20261212-201624073-powerpoint.trx:1).
- Attempt-2 excel file: [`office-20261212-204650520-office-20261212-203654461-excel.trx`](scripts/_artifacts/office-evidence/office-20261212-204650520-office-20261212-203654461-excel.trx:1).
- Attempt-2 powerpoint file: [`office-20261212-205516332-office-20261212-203654461-powerpoint.trx`](scripts/_artifacts/office-evidence/office-20261212-205516332-office-20261212-203654461-powerpoint.trx:1).
- Canonical union is 137 in both attempts. Excel contributes 102 distinct names. PowerPoint contributes 35. The method matches the coverage proof at [`$executedNames`](scripts/verify-office.ps1:833).
- Attempt-2 wall times in [`scripts/_artifacts/verify-office.txt`](scripts/_artifacts/verify-office.txt:1) are 596.0 s for excel and 505.8 s for powerpoint. The trx sums sit about 9 s and 5 s below wall. That gap is host startup overhead. It matches the prior sharded run pattern.
- Attempt-1 wall times rest on [`docs/STATUS.md`](docs/STATUS.md:1). The attempt-1 report file was overwritten by attempt 2. The trx spans corroborate them within about 9 s.
- Attempt-2 lumps over 30 s in the powerpoint shard: exactly 5 bodies. They are [`Existing_power_point_with_an_active_slide_proceeds_and_attaches_without_a_start`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:69) at 61.5 s, [`A_foreground_protected_view_is_refused_over_an_open_deck`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:329) at 61.5 s, [`The_slide_sorter_view_is_refused_UnsupportedView`](tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs:130) at 61.4 s, [`A_presentation_with_no_slides_maps_to_NoSlide`](tests/GanttCreator.Office.IntegrationTests/PowerPointTransferFailureIntegrationTests.cs:29) at 61.4 s, and [`Delete_after_copy_keeps_the_clipboard_materialisable_for_an_excel_paste`](tests/GanttCreator.Office.IntegrationTests/CopyAfterDeleteSpikeIntegrationTests.cs:48) at 39.8 s. The grouping in [`docs/STATUS.md`](docs/STATUS.md:1) matches. One value differs by 0.1 s of rounding.

### Attempt-1 sole failure (fact, read in the trx)

- The sole failure is [`The_live_copy_records_its_name_and_the_copied_alternative_text`](tests/GanttCreator.Office.IntegrationTests/ShapeOwnershipRepairIntegrationTests.cs:112). Outcome is Failed. Duration is 7.2 s.
- The message is `COMException 0x800A03EC`. The stack names [`CopyThroughClipboard()`](tests/GanttCreator.Office.IntegrationTests/ShapeOwnershipRepairIntegrationTests.cs:90) at line 97. Line 97 is the [`Paste()`](tests/GanttCreator.Office.IntegrationTests/ShapeOwnershipRepairIntegrationTests.cs:97) call. The caller frame is line 131.
- [`docs/STATUS.md`](docs/STATUS.md:1) cites the declaration lines 90 and 112. Those lines are correct as declarations. The stack lines are 97 and 131. This is a low observation only. It changes no verdict.

### Flake adjudication: FLAKE-UNRELATED (fact for the signature; inference for the cause)

- Prior occurrence: the Continuation-2 entry at [`docs/STATUS.md`](docs/STATUS.md:6) records the same class, the same clipboard [`Paste()`](tests/GanttCreator.Office.IntegrationTests/ShapeOwnershipRepairIntegrationTests.cs:97) call, and the same `0x800A03EC` failure on its retry. The adjudication at [`plans/file-health-refactor-design.md`](plans/file-health-refactor-design.md:1064) records the same signature and the same reasoning.
- M4 touched [`ExcelSceneBuildRequestFactory.cs`](src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs:39) and its two new partial files, plus two host-free test files. M5 touched [`ExcelConfigCatalogueReader.cs`](src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:43) and its two new partial files, plus one host-free test file. Neither commit touches [`ShapeOwnershipRepairIntegrationTests.cs`](tests/GanttCreator.Office.IntegrationTests/ShapeOwnershipRepairIntegrationTests.cs:112) or any clipboard path.
- The failing body uses [`ExcelWorkbookInitialiser`](tests/GanttCreator.Office.IntegrationTests/ShapeOwnershipRepairIntegrationTests.cs:123) and [`ExcelShapeWriter`](tests/GanttCreator.Office.IntegrationTests/ShapeOwnershipRepairIntegrationTests.cs:128). It does not call the M4 factory or the M5 reader.
- The same body passed in attempt 2 on the same tree. A deterministic M4/M5 regression does not pass unchanged on retry. An intermittent clipboard refusal does.
- Retry protocol: exactly one retry ran. [`docs/STATUS.md`](docs/STATUS.md:1) records the pass-on-retry as a defect. It states the flake remains open. It does not claim a clean pass. That matches the bounded retry rule in [`AGENTS.md`](AGENTS.md:1).

### M4/M5 live coverage in attempt 2 (fact, read in source and trx)

Direct live callers passed in the attempt-2 excel shard:

- Both classes together: [`FullSceneStagingIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/FullSceneStagingIntegrationTests.cs:100) calls [`CreateExport()`](tests/GanttCreator.Office.IntegrationTests/FullSceneStagingIntegrationTests.cs:100) and [`Read()`](tests/GanttCreator.Office.IntegrationTests/FullSceneStagingIntegrationTests.cs:95). [`StagedGroupingIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/StagedGroupingIntegrationTests.cs:91) does the same. [`StagingLifecycleIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/StagingLifecycleIntegrationTests.cs:290) does the same. All 4 bodies passed.
- M5 reader only: [`ConfigCatalogueIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/ConfigCatalogueIntegrationTests.cs:89), [`ColumnVisibilityRoundTripIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/ColumnVisibilityRoundTripIntegrationTests.cs:106), [`CorruptedSettingsRecoveryIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/CorruptedSettingsRecoveryIntegrationTests.cs:51), [`OpenTimeProtectionReconcileIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/OpenTimeProtectionReconcileIntegrationTests.cs:323), and [`CopyEditableIntegrationTests`](tests/GanttCreator.Office.IntegrationTests/CopyEditableIntegrationTests.cs:263). All 18 bodies passed.
- The failing class itself passed all 5 bodies in attempt 2, including the body that failed in attempt 1.
- Debt closed: yes. The attempt-2 excel shard is green on the M4/M5 tree. The direct callers above exercise both split classes live.

### Trigger accounting (fact)

- Definitions sit at [`plans/powerpoint-test-duration-diagnosis.md`](plans/powerpoint-test-duration-diagnosis.md:464). PowerPoint over 600 s twice consecutively fires. Any PowerPoint timeout fires. Excel over 750 s sustained fires.
- Prior sharded run: PowerPoint 686.1 s. That is observation 1. The record sits at [`plans/powerpoint-test-duration-diagnosis.md`](plans/powerpoint-test-duration-diagnosis.md:561).
- This run: PowerPoint 505.8 s in both attempts. That is not over 600 s. The streak resets to zero. The trigger does not fire.
- Excel 596 s is not over 750 s. One run is not sustained in any case. The trigger does not fire.
- No shard timed out in either attempt. Both attempts produced complete trx files with coverage 137.
- [`docs/STATUS.md`](docs/STATUS.md:1) states this accounting correctly.

### Hygiene (fact, observed by this verifier)

- [`git show --stat bd96a46f`](docs/STATUS.md:1) lists one file. It is [`docs/STATUS.md`](docs/STATUS.md:1) with one insertion. The commit message carries Checklist I.
- [`git status --short`](plans/powerpoint-test-duration-diagnosis.md:1) is empty. HEAD is `bd96a46f`.
- [`scripts/_artifacts/fix-status.ps1`](scripts/_artifacts/fix-status.ps1:1) is gitignored. [`git check-ignore`](.gitignore:470) matches it at [`.gitignore`](.gitignore:470) line 470. [`git ls-files`](plans/powerpoint-test-duration-diagnosis.md:1) returns nothing for it. It is not tracked junk. It does not dirty the tree.
- The office-evidence tree is gitignored under the same rule at [`.gitignore`](.gitignore:470).
- [`tasklist`](plans/powerpoint-test-duration-diagnosis.md:1) returned no matching tasks for `EXCEL.EXE`, `POWERPNT.EXE`, or `WINWORD.EXE` at check time.
- A1–A10 limit: [`scripts/_artifacts/verify-office.txt`](scripts/_artifacts/verify-office.txt:1) corroborates the Office version, platform, discovery, deadlines, and PASS line. The remaining A-item details rest on [`docs/STATUS.md`](docs/STATUS.md:1). No artifact contradicts them. This limit does not affect the M4/M5 verdict, which rests on the trx files.

### Defects

- None at P0, P1, or P2. One P3 observation, nice-to-have: [`docs/STATUS.md`](docs/STATUS.md:1) cites declaration lines 90 and 112 for the failure. The trx stack lines are 97 and 131. The next touch of that entry can cite the stack lines.

NEXT: Orchestrator records M4/M5 CLOSED. The clipboard flake stays an open defect for a future fix slice. No code mode work is commissioned by this verdict.
