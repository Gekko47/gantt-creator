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
