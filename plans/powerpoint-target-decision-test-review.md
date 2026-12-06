# PowerPoint target-decision live tests — review

VERDICT: Required, but mis-shaped. Every one of the 12 cases traces to an approved
requirement. None is redundant in the "no requirement" sense. The class is expensive because
each body starts a cold PowerPoint; the 780 → 900 s raise treats the symptom; and the staged
diagnosis names the wrong two calls.

SCOPE: `tests/GanttCreator.Office.IntegrationTests/PowerPointTargetDecisionIntegrationTests.cs`
(all 12 cases), `PowerPointFixture.cs`, `scripts/verify-office.ps1` (staged diff),
`docs/04-TEST-STRATEGY.md` §Office integration harness / §Flaky-test policy,
`docs/work-items/R7.2-attach-slide-cases.md`, `R7.5-transfer-failures.md`, `R7.6`, and the
host-free decision and resolver tests. Excluded: the other ~100 live Office bodies, and the
live Excel host. No test or gate was run for this review.

COUNTS: 0 blockers, 1 high, 3 medium, 2 low.

TOP RISK: A live test body can block in an undeclared COM call for 61–281 s. The only bound
is the whole-gate deadline, so the release gate's verdict depends on host mood.

FINDINGS

| # | Severity | Where | Issue |
|---|----------|-------|-------|
| 1 | P1 | fixture:128, fixture:140, fixture:266, fixture:750 | No declared deadline on the blocking host calls; a harness rule requires one. |
| 2 | P2 | verify-office.ps1:77-78 (staged), docs/STATUS.md (staged) | The stated cause contradicts the measurement: `NoSlide` carries a lump but calls neither named method. |
| 3 | P2 | test:279-296 and fixture:125-150 | One cold PowerPoint per test body: 12 launches for one class. |
| 4 | P2 | test:277-297 | The multi-deck test proves less than its name: only a windowless `[1]` is excluded. |
| 5 | P3 | test:236-273, test:329-363 | Two protected-view live bodies are vacuous on this host: they return before any assert. |
| 6 | P3 | test:301-325 | No approved requirement names the "standard editing view" body; its branch is set by the host. |

DETAIL

### 1. Undeclared blocking wait (P1)
Where: `PowerPointFixture.cs:128` (`new PowerPoint.Application()`), `:140`
(`presentations.Add(msoTrue)`), `:266` (second `Presentations.Add`), `:750` (`Quit()`).
What happens: each test body starts a PowerPoint process, creates a windowed deck, and quits
the process. Any of those COM calls can block for about 61 s. Nothing in the test declares a
bound on it.
Why it matters: `docs/04-TEST-STRATEGY.md:274` states the harness rule "poll observable state
with deadlines", and `:268` says a modal dialog must "fail rather than hang". A single call
that swallows a minute is the same defect, undeclared. The suite then fails on its own clock,
which is exactly what `verify-office.ps1:66-69` already describes.
Proof: the only declared waits in the fixture are 10 s (`PowerPointFixture.cs:76`) and 15 s
(`PowerPointTargetDecisionIntegrationTests.cs:399`). Neither is 61 s. No `Thread.Sleep` or
retry is on this path (`src/GanttCreator.Office/PowerPointRetryLoop.cs:76-90` loops on attempt
count only; `PowerPointTransientRetryPolicy.cs:20-21` says so). There is no per-test timeout;
an xUnit timeout would not interrupt a blocked COM call in any case.
Fix: measure the phases first (see the plan). Do not add a blanket timeout.

### 2. The staged diagnosis is unsupported (P2)
Where: `scripts/verify-office.ps1:76-83` and the `docs/STATUS.md` entry staged with it.
What happens: both say the ~61 s lumps are "caused by a host-level wait in `OpenProtectedView`
and `AddPresentation(withWindow: true)`".
Why it matters: the green run attached a ~61.5 s lump to
`A_presentation_with_no_slides_is_refused_NoSlide` (test:90-106). That body calls only
`Initialize(withWindow: true, slideCount: 0)` (test:95), `ResolveTarget` (test:97) and
`DisposeAsync`. It never calls `AddPresentation` (`PowerPointFixture.cs:257`) and never calls
`OpenProtectedView` (`:395`). So the named calls cannot be the general cause. A future engineer
following "kill the ~61 s PowerPoint wait at its source" (verify-office.ps1:81-82) will edit
two calls that the measurement does not implicate.
Fix: replace the named calls with the observation, and say the site is unknown until phase
timings exist. Keep the measured 761.7 s and 22–281 s numbers; those are facts.

### 3. One cold host per body (P2)
Where: `PowerPointTargetDecisionIntegrationTests.cs:92-105` and the other 11 bodies; each
constructs `PowerPointFixture`, which runs `new PowerPoint.Application()`
(`PowerPointFixture.cs:128`) and later `Quit()` (`:750`).
What happens: 12 bodies launch, prime, quit and possibly kill 12 PowerPoint processes. The
xUnit collection is serial (`xunit.runner.json:3-4`), so these are sequential cold starts.
Why it matters: cold COM host startup is the most plausible lump site (see Root cause). It is
also a recurring cost for every future live case added to the class.
Proof: inference from construction; not measured. It becomes fact with the phase timings.

### 4. The multi-deck test is weaker than its name (P2)
Where: `PowerPointTargetDecisionIntegrationTests.cs:277-297`.
What happens: deck A is created windowless (test:285) and deck B windowed and active
(test:286). The only thing that distinguishes a correct active-deck read from a
`Presentations[1]` read is that deck A would refuse `NoWindow`.
Why it matters: a resolver that picks the *last* presentation, or any windowed presentation,
passes this test. The name claims active-deck resolution; the assertion proves windowless-first
avoidance.
Fix: make the first deck refuse for a different reason. Reuse existing fixture methods:
save deck A, close it, reopen it read-only (`SavePrimaryPresentationToTemp`, then
`ClosePrimaryPresentation`, then `OpenReadOnly`, fixture:330-385), then add windowed deck B.
A `Presentations[1]` read now refuses `ReadOnlyPresentation` and the test fails. Same host
count, stronger discrimination, same passing behaviour on a correct resolver.

### 5. Two protected-view live bodies cannot fail here (P3)
Where: `PowerPointTargetDecisionIntegrationTests.cs:247-258` and `:339-348`.
What happens: when `OpenProtectedView` throws, the body writes an HRESULT line and returns.
The measured HRESULT is `0x80004005` (test:395-411, work item R7.2:187-191).
Why it matters: the body passes without asserting anything about the decision. That is
explicitly allowed — R7.2:190-191 says the deviation is recorded rather than hidden — so this
is not a violation. It is a labelling problem: these two cases must not be counted as live
evidence for the protected-view arms.
Fix: none required. Keep them, and keep the HRESULT record. Do not report them as covered.

### 6. The standard-view body has no named requirement (P3)
Where: `PowerPointTargetDecisionIntegrationTests.cs:301-325`.
What happens: it branches on the host's reported view and asserts whichever decision matches.
The view axis is already covered by the sorter body (test:130) and the outline body
(test:152), and the measured host fact is recorded in R7.2:191-192.
Why it matters: it is a measurement, not a pass/fail claim with an owner. It can fail for a
real defect, so it is not harmful — just not traceable to an acceptance criterion.
Fix: keep, or move the measurement into the work-item record. Lowest priority.

PER-TEST TABLE

| Case (line) | Approved requirement | Unique live coverage? | Host cost | Construction defect | Disposition |
|---|---|---|---|---|---|
| `New_power_point_with_no_presentations_decides_CreatePresentation` (30) | R7.2:143 "new-PowerPoint"; D-R7.2:53-57 | Yes — the only live `StartedByUs` assert (`SendToPowerPointIntegrationTests.cs:107` asserts the action only) | cold start + adapter start + second `Application` + 15 s poll (test:399) | none | keep; isolate from any shared host |
| `Existing_power_point_with_an_active_slide…` (69) | R7.2:143-146 "existing", "active-slide" | Partial — proceeds also asserted at `SendToPowerPointIntegrationTests.cs:56`, `PowerPointPasteSpecialIntegrationTests.cs:95,181` | one cold host | none | keep |
| `A_presentation_with_no_slides_is_refused_NoSlide` (90) | R7.2:143 "missing-slide" | No — duplicate of `PowerPointTransferFailureIntegrationTests.cs:84` (mapper arm) | one cold host; carried a ~61.5 s lump in a green run | none; the lump is not local to the body | keep; duplicate is deliberate |
| `A_windowless_presentation_is_refused_NoWindow` (110) | D-R7.2:57 "presentation with no window" | No — duplicate of `PowerPointTransferFailureIntegrationTests.cs:103` | one cold host (windowless, cheaper) | none | keep |
| `The_slide_sorter_view_is_refused_UnsupportedView` (130) | R7.2:144 "sorter/outline" | No — duplicate of `PowerPointTransferFailureIntegrationTests.cs:63` | one cold host | none | keep |
| `The_outline_view_is_refused_or_reported…` (152) | R7.2:144 "outline" | Yes | one cold host | none | keep |
| `A_running_slide_show_is_refused_SlideShowActive` (183) | R7.2:144 "slide-show" | Yes | one cold host + slide-show start | none | keep |
| `A_read_only_presentation_is_refused_ReadOnlyPresentation` (205) | R7.2:145 "read-only/protected" | No — duplicate of `PowerPointTransferFailureIntegrationTests.cs:35` | one cold host + SaveAs + open | none | keep |
| `A_protected_view_with_no_presentation_is_refused_ProtectedView` (236) | D-R7.2:58-60 (second protected arm) | Yes, but vacuous on this host (`0x80004005`) | windowless host + SaveAs + failing open | not exercisable; allowed by R7.2:190-191 | keep as recorded deviation |
| `Two_presentations_resolve_the_active_deck_not_the_first_one` (277) | D-R7.2:62-68 "wrong-deck risk when two or more presentations are open" | Yes — the only live two-deck traversal | one cold host + second windowed deck; measured 61.6 s | assertion weaker than the name | keep; strengthen arrangement (Finding 4) |
| `The_standard_editing_view_is_measured_and_decided_consistently` (301) | none named; view axis is R7.2:108-118 | No — measured fact already at R7.2:191-192 | one cold host | host decides the branch | keep or demote to a record (Finding 6) |
| `A_foreground_protected_view_is_refused_over_an_open_deck` (329) | D-R7.2:58-60 (first protected arm) | Yes, but vacuous on this host (`0x80004005`); measured 61.5 s | windowed host + SaveAs + failing open | not exercisable; allowed by R7.2:190-191 | keep as recorded deviation |

ROOT CAUSE OF THE ~61 s LUMPS

- Fact: each body creates a fresh `PowerPoint.Application` (`PowerPointFixture.cs:128`) and,
  because it started the process, calls `Quit()` at teardown (`:744-756`). Twelve bodies, twelve
  cold starts.
- Fact: no declared fixture bound is 61 s. The declared waits are 10 s (`:76`) and 15 s
  (test:399).
- Fact: the lump landed on `A_presentation_with_no_slides…` (test:90), which calls neither
  `AddPresentation` (`:257`) nor `OpenProtectedView` (`:395`). The staged cause is therefore
  contradicted by the measurement.
- Inference (strong): the common fixture call in all three observed lump carriers is a
  *windowed* `Presentations.Add` — `PowerPointFixture.cs:140` for `NoSlide` (test:95) and the
  foreground-protected body (test:335), `:266` for `Two_presentations` (test:286). `new
  PowerPoint.Application()` (`:128`) is the other call common to all three. Both are host
  startup paths, which matches "the lump moved between tests".
- Unknown: which line actually blocks. For the foreground-protected body the slow call may
  instead be the failing `ProtectedViewWindows.Open` (`:405`, HRESULT `0x80004005` printed at
  test:346) — it is the only lump carrier where the suspect call and a recorded failure
  coincide. Phase timings settle this.

SMALLEST SAFE RECOMMENDATION

Step 1 — measure, no behaviour change (one commit).
`PowerPointFixture.cs`: add a private `Dictionary<string, long> _phaseMs` and a
`TimePhase(string name, Action body)` helper built on `Stopwatch`. Wrap `:128`, `:138-146`,
`:266`, `:340`, `:405`, `:750` and the `:762` await. Expose `internal string PhaseTimings`.
Each test body writes `fixture.PhaseTimings` through `ITestOutputHelper` before teardown.
No assertion reads a timing; this is evidence only. Preserves every existing assertion.
Step 2 — correct the staged claim (same commit).
`scripts/verify-office.ps1:76-83` and the `docs/STATUS.md` sentence: replace the two named
calls with "observed on bodies whose common transform is a windowed `Presentations.Add`; the
blocking line is unknown until the phase timings land". Keep the 761.7 s and 22–281 s numbers.
Step 3 — rebind the host, after Step 1 proves the site.
If the lump is cold startup or windowed `Add`: give the class one shared host through an xUnit
collection fixture, and move `New_power_point_with_no_presentations…` (test:30) into its own
class because it requires no running `POWERPNT` (test:36-39). The shared fixture starts once,
never quits per body, still records the owned PID in the manifest, and still closes only decks
it created. Preserve the fully-qualified test names: `verify-office.ps1:39-42` proves the gate
ran the expected names, so renaming breaks the coverage proof.
Step 4 — strengthen `Two_presentations` (Finding 4), same commit as Step 3 or its own.
Step 5 — after the lump is gone, lower `$DeadlineSeconds` back toward the measured 761.7 s plus
margin, or keep 900 with the new measurement. Never raise it again without a measurement
(the rule already at `verify-office.ps1:82-83`).

Coverage invariant to preserve: all 12 live names still run, every assertion is unchanged
except the strengthened `Two_presentations` one, and the owned-PID manifest still records each
process the harness starts.

DO NOT DO

- Do not delete the four cases that overlap `PowerPointTransferFailureIntegrationTests`
  (`NoSlide`, `NoWindow`, sorter `UnsupportedView`, `ReadOnly`). R7.2:143-146 requires its own
  live gate, and the duplicates cost about 0.5 s each. Deleting them would not remove the
  61 s lumps, which are host-state.
- Do not delete `Two_presentations` (D-R7.2:62-68) or either protected-view body
  (D-R7.2:58-60). Their requirements are unique.
- Do not add a blanket per-test timeout. A timeout around a blocked COM call cannot interrupt
  it, and it would hide an undeclared wait instead of removing it (07 / 04 policy: observe
  state with deadlines).
- Do not raise the per-test or per-body deadline to cover the wait. Fix the wait.
- Do not mark the protected-view bodies as skipped. Quarantine needs an issue, owner, expiry
  and replacement gate (`docs/04-TEST-STRATEGY.md:389`), and R7.2:190-191 already chose the
  recorded-deviation route.
- Do not weaken `AssertProceeded` or remove the `readBack` assertions to make a host variation
  pass.

WHAT THIS REVIEW PROVES, AND WHAT NEEDS A LIVE RUN

Proved statically: the requirement mapping for all 12 cases; the duplicate live arms; the
absence of any declared 61 s bound; the absence of a sleep or retry on this path; that
`NoSlide` calls neither suspect method; that one PowerPoint is created per body; the weaker
discrimination in `Two_presentations`; and that both protected-view bodies return before any
assert on this host.
Needs a live re-run: which fixture phase takes the ~61 s; whether one shared host removes the
lump; whether the strengthened `Two_presentations` arrangement keeps deck B active on the
reference host; and the full gate at 900 s or lower.

QUESTIONS

- Is a windowed `Presentations.Add` allowed to be a per-body cost at all, or should the
  PowerPoint harness adopt one host per class the way the Excel harness is headed? Default if
  silent: measure first, then adopt one host per class for the 11 non-zero-deck cases.

NEXT: code mode applies Steps 1 and 2 to produce the evidence and correct the staged claim.
The host rebind (Step 3) follows only after the phase timings name the blocking line.

RESOLUTION (2026-12-06, after this review)

The review's chain was right about the requirement and the cold-host cost, and wrong about
where the 61 s sits; the bisect settled it without the phase-timing step.

- 113 bodies in 41 classes, one `dotnet test` process per class: 41/41 PASS, 844.4 s of test
  time, no class timed out. Nothing hangs, so no case is redundant in the "it hangs" sense.
- Two of the ~61 s lumps were pure waste, not host startup: `NoSlide` 61.5 s and
  `ReadOnly` 61.8 s inside the typed view/`View.Slide` read that R7.2's precedence never
  reaches. `PowerPointTransferAdapter` now reads the view only when the deck is not read-only
  and `View.Slide` only when `SlideCount > 0`; re-measured 4.1 s and 5.2 s, class 166.5 s ->
  117.0 s.
- The remaining ~61 s lump in that class is host state, not a body: `Two_presentations…`
  measures 61.7 s inside the class and 5.6 s alone. That is evidence for Step 3 (one shared
  host per class), which remains deferred: it is not needed to fit the gate.
- The full `verify-office.ps1` at 900 s passed 113/113 in 741.3 s, so Step 5's "lower the
  bound" was not taken; 900 s stays, with the section bisect's 844 s as the worst observed.
- Steps 1 (phase timings) and 4 (strengthened `Two_presentations`) are still open and are
  deferred, not rejected: the first is now unnecessary for the gate, the second still
  improves discrimination.
