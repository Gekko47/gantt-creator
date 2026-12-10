# Implementation guides manifest and execution plan

> **Roadmap revision 10 (29 September 2026) added nine Tier-A guides ahead of
> R4.9:** `R4.7A` identity and hierarchy, `R4.7B` projection, `R4.7C` workbook
> presentation, `R4.7D` row geometry, `R4.7E` critical interval, `R4.7F` duration
> and date semantics, `R4.7G` label positions, `R4.7H` size presets, and `R4.8A`
> Refresh orchestration. Tier A goes from **41 to 50**. Three of them reverse
> landed behaviour and name what they delete: `R4.7D` removes
> `LaneLayoutBuilder`'s auto-growth and the auto-growth test, `R4.7E` changes the
> critical overlay from a rect-to-line reinterpretation to a filled rectangle
> drawn as built, and `R4.7G` removes two label positions. Their decisions are
> ADR-0026, ADR-0027 and ADR-0028. Read
> [`../PRE-R4.9-DECISION-REGISTER.md`](../PRE-R4.9-DECISION-REGISTER.md) first:
> the two input documents these guides implement are not self-consistent with the
> entity guide, and the register records which of their proposals were rejected.
>
> **Implementation state as of 2026-09-30: all eight R4.7 rows have landed;
> R4.8A is next.** This header previously read "the guides are authored; **none of
> their product code has been written**. `R4.7A` is next", which had been true
> when the guides were authored and was **stale** by the time it was read. The
> verified state, from `docs/STATUS.md` and each guide's own status section:
>
> | Row | State | Notes |
> | --- | --- | --- |
> | R4.7A | **Landed** | identity and hierarchy; took the schema 3 → 4 |
> | R4.7B | **Landed** | projection; golden regenerated (`14b47f3`, `11130c3`) |
> | R4.7C | **Landed** | workbook presentation; took the schema 4 → 5 |
> | R4.7D | **Landed** | row geometry and outline groups; Office gate 46/46; golden regenerated; collapse-preservation defect in the height pass fixed 2026-10-11 (see the amendment note below) |
> | R4.7E | **Complete** | critical interval as a parent-independent filled rectangle; golden regenerated (`806a632`) |
> | R4.7F | **Implemented** | derived `Duration`; Office gate **not run**, so the row is not complete |
> | R4.7G | **Landed** | horizontal-only label positions; took the schema 5 → 6 |
> | R4.7H | **Implemented** | `SizePreset` and the single `PlotGeometryResolver` |
> | **R4.7I** | **Source landed; coverage closed 2026-10-04** | live chart anchored to the worksheet, not the page ([ADR-0030](../adr/0030-live-chart-vertical-anchoring.md)). All five slices are in `src/`, so the guide's own "not started" header was wrong. Its lane anchoring had **zero** test coverage — mutating it off left 2,477 tests green — and is now pinned by 18 resolver tests plus 2 factory wiring/geometry tests. **Office gate PASSED 2026-10-04**, in the same human-driven F5 session that closed R4.9's. |
> | **R4.8A** | **Implemented** | Refresh orchestration — the last row before R4.9; Office gate still outstanding |
>
> `R4.7A` → `R4.7B` → `R4.7D` were strictly sequential and are done; `R4.7C`,
> `R4.7F`, `R4.7G` and `R4.7H` were independent; `R4.7E` needed `R4.7B` and
> `R4.7C`; **`R4.8A` needs all eight R4.7 rows**, which is why it is the only one
> still open. `scripts/check-status.ps1` requires a letter-suffixed roadmap ID to
> have a guide here, so a row cannot ship without one.
>
> **`R4.7I` was added 2026-10-01** from a live defect report and is **not** part of
> that original set of eight. It amends three of them: R4.7D's measured lane
> geometry, R4.7H's plot-geometry authority, and R4.8A's request factory. Its ADR
> records the finding that ADR-0026 D3's `lane Top == Excel row Top` was
> **unrepresentable** — `PanelCellGrid` carried no absolute sheet origin, and the
> plot's top and height came from the size preset's page coordinates — so no bar
> could line up with its row. It is sequenced before R4.9's live Refresh gate.
>
> **R4.7D amendment (2026-10-11):** a live defect showed Refresh
> re-expanding a parent the user had collapsed. D5's promise ("collapse/expand
> state is preserved across Refresh") was violated by the row-height
> normaliser, not the outline writer: its level-1 padding pass wrote
> `OutlineLevel` across every body row. The normaliser's two passes are now
> disjoint (level 1 → ungrouped rows only, level 2 → grouped rows only), so
> a grouped row's outline is written exactly once. Pinned live by
> `RowHeightNormaliserIntegrationTests.A_collapsed_group_stays_collapsed_through_height_normalisation`
> (Excel 16.0.20430.20146) and by the pass-split contract tests. The
> outline writer's own reset pass was fixed the same day by `b9e2145`;
> both `OutlineLevel`-writing paths now honour D5.
>
> **The schema version is now 7**, four bumps past the 3 this header predates
> (3→4 R4.7A, 4→5 R4.7C, 5→6 R4.7G, 6→7 the R4 QA review's `SizePreset` and
> `RangePaddingDays` settings keys); ADR-0029 D5 holds the full progression.
> The standing risk into R4.8A is the Office COM leak ratchet, at **26 forced
> kills against a ceiling of 26** (`KNOWN-LIMITATIONS.md` L19) — R4.8A's new
> adapter surface is the first thing that could push it over.

> Reauthored 23 September 2026 from the landed R2.7a state to incorporate the approved [`GanttCreator_R2_Implementation_Plan.md`](../GanttCreator_R2_Implementation_Plan.md), and revised 26 September 2026 at the Phase-3 exit: R3.14 landed, and R4.1–R4.10 were upgraded from Tier B to Tier A against the landed Phase-3 code. **Revised 19 November 2026 at the Phase-6 exit:** R7.1–R7.7 were upgraded to Tier A against the landed R6 pipeline. **Revised 22 November 2026 at the Phase-7 exit:** the nine Phase-8 guides (R8.1–R8.8 and R8.2a) were upgraded to Tier A against the landed Raster/`ExportSize` tree, so the index is now **59 Tier A and 46 Tier B** of the **105** roadmap-guide records (the previous 50/55 count was the 2026-11-19 snapshot). The earlier 94/41/53 count was a dated snapshot and omitted later roadmap additions. Historical recount notes below explain the earlier discrepancies; they do not describe the current index. [`../STATUS.md`](../STATUS.md) records implementation and acceptance state; `AGENTS.md` retains requirement precedence.
>
> **Phase 9/10 owner decisions (9 December 2026).** **R9.0** (`R9.0-tier-a-guide-gate.md`) upgraded both halves on 2026-12-09 and the release owner (Gekko) then recorded **OD1–OD5**, closing the gate. OD1 approves the supported Office matrix (`release-owner` = Gekko) with no clean Windows 11 target machine, so `clean-win11` stays `untested` as an owner-accepted limitation; OD2 uses a self-signed certificate for the R10.3 hook and internal testing and defers the public certificate (a release blocker); OD3 option (a) keeps the RibbonX-only resource rule; OD4 option (c) supports both registration routes with route (a) as the default; OD5 option (a) accepts the offline structural CycloneDX validator. **Phase 8 is closed by the same owner ruling.** Phase 10 is the **release-candidate checkpoint** and is now **unblocked**; **R11.4** (`R11.4-final-release.md`) owns the final release after Phase 11. **2026-12-09 Phase 12 snapshot, counted from the current phase tables: 91 Tier A, 25 Tier B, and 0 Tier A pending of 116 manifest guide records.** The prior 2026-12-09 pre-Phase-12 snapshot was 86 Tier A, 25 Tier B and 0 pending of 111; the 2026-11-22 snapshot (59 Tier A / 46 Tier B of 105) predates later manifest rows and is not the current count. The five Phase 12 rows are **planned** and add **5 Tier A** guides: the commercial track runs **after R11.4**, which remains the final technical release. D-G5 (public certificate) remains a **deferred release blocker**, not a gate blocker.

## Tier model (approved 2026-09-21)

- **Tier A — prescriptive.** 91 guides in the 2026-12-09 snapshot
  (91 Tier A, 25 Tier B, and 0 Tier A pending of the 116 manifest guide
  records, counted from the phase tables), starting with the Phase 2
  remainder plus nine R2 hardening rows, Phase 3, and the thirteen Phase-4 rows
  upgraded at the Phase-3 exit. Phase 12 contributes its five planned rows.
  They name exact files, types, seams, tests,
  and evidence commands; each is re-verified at implementation time.
- **Tier B — binding contract.** 25 guides in the 2026-12-09 snapshot, unchanged by Phase 12.
  They fix the
  behaviour, acceptance criteria, governing document sections, design
  decisions, stop-points, and evidence commands, while implementation steps
  reference predecessor artifacts by work-item ID plus a mandatory Step 0
  verification, because the renderer types they build on do not exist
  yet. Inventing them now would violate the anti-hallucination rules.
- **Tier A pending.** 0 guides after the 2026-12-09 owner decisions:
  R9.5 (OD3 option (a)) and R10.4 (OD4 option (c)) are now Tier A. The
  category remains for a future guide that is upgraded except for one
  named human decision.
- **Just-in-time upgrade.** At each phase exit, the next phase's Tier-B
  guides are upgraded to Tier A detail against the landed code (exact
  files, tests, commands; prerequisites re-verified) **before any of them
  is implemented**. The upgrade is recorded in each guide's status line.
  **Exception, Phase 9/10 (revisions 18–20):** both halves were upgraded
  in one gate by **R9.0** on 2026-12-09, before Phase 9 starts, not at the
  Phase-8 exit, because the exit-upgrade rule created two dependency
  cycles (R9.8 required Tier-A Phase-10 guides; R9.7 required the R10.1
  matrix). The owner decisions OD1–OD5 then closed the gate and made all
  sixteen guides Tier A.
  The 2026-09-26 Phase-3 exit upgrade deliberately left four questions
  **unprobed rather than guessed** — the Office shape kind for scene
  lines (R4.3), the freeform point semantics (R4.5), the pattern/alpha
  members (R4.6), and the per-property interop shapes (R4.2). Each is a
  named Step-0 obligation in its guide with an `unknown until probed`
  ledger row; a Tier-A upgrade fixes names against landed code, it does
  not license inventing host behaviour.
- **Two of those four were answered by R4.1's Step-0 probe (2026-09-27),
  and the probe falsified a fifth assumption nobody had flagged.** The
  probe against the installed PIA resolved the R4.2 per-property
  interop shapes (all six readable, and `Selection` confirmed read-only,
  so restore is `Range.Select()`) and half of R4.3's line question
  (endpoints are exact; R4.3 then decides plain line over connector). The
  freeform (R4.5) and pattern/alpha (R4.6) questions remain unprobed.
  **The falsified assumption: `Microsoft.Office.Interop.Excel.Shape` has
  no `Tag` member**, which had been R4.1 D2's ownership carrier and was
  inherited as a "fact" by R4.3 D2, R4.8 D1, and R9.4. `Tag` is a
  *PowerPoint* member. [ADR-0019](../adr/0019-shape-ownership-carrier.md)
  moves the carrier to `AlternativeText` and bounds the tag as
  `GanttCreator.Owned.v1:{hash}`, and the four dependent guides are
  amended. The lesson for the next just-in-time upgrade is the guide's own
  rule working: a Tier-A upgrade may fix names against landed code, but a
  **host-behaviour** claim that no probe has touched is a proposal, not a
  fact, however plausible the member name looks.

## Implementer contract (read before executing any guide)

1. The `AGENTS.md` source-of-truth order governs. A guide never overrides
   it. If a guide conflicts with `AGENTS.md`,
   [`../02-ARCHITECTURE.md`](../02-ARCHITECTURE.md), or
   [`../07-GANTT-ENTITY-GUIDE.md`](../07-GANTT-ENTITY-GUIDE.md), stop and
   report the conflict; the scope-change protocol in
   [`../03-ROADMAP.md`](../03-ROADMAP.md) is the only override path.
2. Read the whole guide, then every section it links, before editing.
3. **Step 0 of every guide verifies prerequisites against current source.**
   A mismatch is drift: record it in the guide's "Notes during
   implementation" ledger and reconcile against the landed work item; a
   real conflict stops the work item.
4. Implement in guide order. One roadmap row is one commit (Conventional
   Commit prefix; list the certified `docs/08-TEST-CHECKLIST.md` sections
   in the commit message).
5. Every new `if (bad) { error }` validator ships with a positive test in
   the same commit (AGENTS.md rule).
6. Gates: `pwsh ./scripts/verify-quick.ps1` every commit;
   `pwsh ./scripts/verify.ps1` at branch end; `pwsh ./scripts/verify-office.ps1`
   when the guide's Office gate is Required. Never claim a gate ran without
   observed output.
7. Never invent Office, Excel-DNA, or SkiaSharp behaviour. Verify against
   installed metadata or vendor documentation and record an evidence-ledger
   row (statuses: fact / inference / proposal / unknown).
8. `AGENTS.md` stop conditions apply everywhere; each guide adds
   item-specific ones.
9. After landing: update `docs/STATUS.md`; update `docs/REPO-MAP.md` when a
   mapped responsibility, entry point, test location, or verification
   command changes; persist the work-item completion fact and any
   irreversible decision (memra); advance the guide's status line.
10. Office-host gates marked "human" are recorded by the human operator in
    the guide's Notes section; an agent never marks them satisfied.

## Phase-exit obligations

Each phase exit must satisfy the roadmap row's stated automated
demonstration and its compatibility-matrix subset
([`../03-ROADMAP.md`](../03-ROADMAP.md) "Cross-phase compatibility matrix"),
and additionally **upgrade the next phase's guides to Tier A** as described
above. Phase 3's guides are Tier A from initial authoring. ADR-0010 is the
only approved exception to table-order execution: after R4.9, execute R2.10,
then R3.13, before R4.10.

## Index of guides (116)

One row per roadmap-guide record. Status values distinguish implementation
from acceptance evidence: `Landed` means the implementation is committed and
its required evidence is closed; `Implemented` means code/tests are present but
one or more required gates remain; `Approved` means a decision exists but the
implementation has not started; `Authored` means a binding guide exists but
implementation has not started. A row note names material open evidence.
Filenames are backticked, not linked, so link checking stays on authored
files only; the local audit verifies every file exists.

### Phase 2 remainder — configuration, hardening, and data commands (Tier A)

| ID | Guide | Status |
| --- | --- | --- |
| R2.7 | `R2.7-config-catalogues.md` | Landed |
| R2.7a | `R2.7a-destructive-command-policy.md` | Landed |
| R2.1a | `R2.1a-type-identity-contract.md` | Landed (`3ef29b6`) |
| R2.2a | `R2.2a-safe-worksheet-adoption.md` | Landed (`b315b14`) |
| R2.4a | `R2.4a-date-system-boundary.md` | Landed (`982cf05`) |
| R2.4b | `R2.4b-neutral-cell-state.md` | Landed (`bfb334c`) |
| R2.5a | `R2.5a-validation-normalisation.md` | Landed (`f21a908`) |
| R2.6a | `R2.6a-validation-reporter-boundary.md` | Landed (`bf9727c`) |
| R2.7b | `R2.7b-style-capability-schema.md` | Landed (`49abd4f`; ADR-0009) |
| R2.7c | `R2.7c-style-registry-formatting.md` | Landed (`69a986d`) |
| R2.7d | `R2.7d-date-display-format-setting.md` | Landed (ADR-0016) |
| R2.8 | `R2.8-add-row-commands.md` | Landed (`61e67f9`; fix `75df937`) |
| R2.9 | `R2.9-type-dropdown-materialisation.md` | Implemented; required Excel dropdown/paste acceptance evidence remains to be reconciled |
| R2.10 | `R2.10-config-repair-migration.md` | Implemented; automated synthetic-damage coverage is present, human Excel acceptance remains required |

### Phase 3 — Core scene engine (Tier A)

| ID | Guide | Status |
| --- | --- | --- |
| R3.1 | `R3.1-geometry-value-objects.md` | Landed (`b5314c7`) |
| R3.2 | `R3.2-scene-primitives.md` | Landed (`e244d3c`) |
| R3.3 | `R3.3-time-scale.md` | Landed (`e8a77e8`) |
| R3.4 | `R3.4-lane-stack-geometry.md` | Landed (`4ba0601`) |
| R3.5 | `R3.5-plot-frame-bands.md` | Landed (`9e088bf`, `0f577bd`) |
| R3.6 | `R3.6-span-bar-label-layout.md` | Landed (`5d49f9c`) |
| R3.7 | `R3.7-milestone-marker-layout.md` | Landed (`e518ca6`) |
| R3.8 | `R3.8-critical-interval-overlay.md` | Landed (`31b72ac`, `eb00c71`) |
| R3.9 | `R3.9-multi-event-stack-lanes.md` | Landed (`6b733a4`) |
| R3.10 | `R3.10-delineator-lines-labels.md` | Landed (ADR-0017) |
| R3.11 | `R3.11-table-header-primitives.md` | Landed (`d763e67` step 1 grid, `aeea924` step 2 panel/header, `2012174` step 3 date labels) |
| R3.12 | `R3.12-scene-validator-benchmark.md` | Landed (`abd52c9` steps 1-2, `808162f` step 3, `2e40998` step 4, `b46c59c` steps 5-6) |
| R3.13 | `R3.13-mutation-testing.md` | Implemented; first full-Core mutation baseline and enabling the local verification step remain required |
| R3.14 | `R3.14-equivalence-thin-slice.md` | Landed (`aa50633`, exit record `0b985bb`, guide upgrade `98e744a`) |
| R3.15 | `R3.15-scene-chart-bounds-single-source.md` | Landed (`e3efd4e`; golden `d8acd0d`) |
| R3.16 | `R3.16-equivalence-field-table.md` | Landed (guide revision 6; D-G14 accepted 2026-09-27) |
| R3.17 | `R3.17-header-label-identifier-convention.md` | Landed (one convention; golden regenerated) |

### Phase 4 — live renderer (Tier A; upgraded at the Phase-3 exit)

| ID | Guide | Status |
| --- | --- | --- |
| R4.1 | `R4.1-excel-adapter-interfaces.md` | **Landed** (`IShapeWritePort`, `IPanelGridMeasurementPort`, `ShapeOwnershipTag`; D2 corrected by ADR-0019; live `AlternativeText` probe **discharged** 2026-09-27) |
| R4.2 | `R4.2-application-state-scope.md` | **Landed** (`ExcelApplicationStateScope`, five settings per ADR-0020; Office gate PASS 39/39) |
| R4.3 | `R4.3-shape-render-conversion.md` | Landed; required renderer evidence closed |
| R4.4 | `R4.4-text-alignment-conversion.md` | Landed; required renderer evidence closed |
| R4.5 | `R4.5-polygons-z-order.md` | Landed; required renderer evidence closed |
| R4.6 | `R4.6-style-token-mapping.md` | Landed; required renderer evidence closed |
| R4.7 | `R4.7-refresh-idempotence.md` | **Landed** (`ShapeReconciler` + `ShapeReconcilePlan`; D1's create-only premise expired with R4.6 and **D5 was added** replacing the unachievable "zero operations" pin with a fixed-point property, both approved 2026-09-28; **L18 decided** — refuse and surface; Office gate PASS 46/46) |
| R4.8 | `R4.8-unowned-content-preservation.md` | Landed; required preservation evidence closed |
| R4.8A | `R4.8A-refresh-orchestrator.md` | **Implemented** (`GanttRefreshOrchestrator`, `ExcelSceneBuildRequestFactory`; D8 wired). **Office gate CLOSED 2026-10-04** by R4.9's session (Excel `16.0.20430.20032`) — all six named conditions observed, including milestones |
| R4.9 | `R4.9-refresh-command.md` | **Implemented; Office gate PASSED 2026-10-04** (Excel 16.0.20430.20032, human-driven F5 session; Tier A 2026-09-26; first live slice. D1 amended onto R4.8A D1 — the command is a thin boundary, not the pipeline) |
| R4.7I | `R4.7I-live-chart-vertical-anchoring.md` | **Source landed**; anchoring test coverage closed 2026-10-04; **Office gate PASSED 2026-10-04** in the same session |
| R4.10 | `R4.10-thousand-event-performance.md` | Excluded by owner from this implementation; do not implement or run its benchmark |
| R4.11 | `R4.11-label-text-colour-propagation.md` | **Landed** (`e286dfe`; golden `e80bc8f`); **Office gate PASSED 45/45**, Office `16.0.20326.20158` x64. Independent of R4.9 and closed on its own live run. **Added to this manifest 2026-10-04** — the row existed in the roadmap, had a guide, and had landed, but was absent here |

### Phase 5 — interaction and UX (Tier B guides; implementation-state snapshot below)

| ID | Guide | Status |
| --- | --- | --- |
| R5.1 | `R5.1-plot-range-modes.md` | Implemented; live review of date edits, warnings, and refresh behavior remains |
| R5.2 | `R5.2-scale-layout-choices.md` | Implemented; live scale, margin, preset, and displayed-width review remains |
| R5.3 | `R5.3-parent-child-commands.md` | Implemented; live parent/child, Add Child, delete/promote, and selector review remains |
| R5.3 WI-E | `R5.3-wi-e-add-child.md` | Implemented; live Add Child and rendered-result review remains |
| R5.4 | `R5.4-move-expand-collapse.md` | Implemented; live ordering/alignment review and native outline-handle trigger proof remain |
| R5.5 | `R5.5-label-controls.md` | Implemented; live description-label control review remains |
| R5.6 | `R5.6-style-theme-settings.md` | Implemented; live theme edit, contrast warning, save/reopen, and rendered-result review remain |
| R5.6a | `R5.6a-named-style-presets.md` | Implemented; live custom-style create/assign/rename and rendered-result review remains |
| R5.6b | `R5.6b-chart-title-settings.md` | Implemented; live title visibility/edit and save/reopen review remains |
| R5.6c | `R5.6c-theme-dialog-modernisation.md` | Implemented; visual Excel-host review remains |
| R5.6d | `R5.6d-theme-dialog-and-chrome-fixes.md` | Implemented; live chrome/style/row-height review remains |
| R5.6e | `R5.6e-chart-frame-encloses-the-table.md` | Implemented; live frame-enclosure review remains |
| R5.7 | `R5.7-delineator-workflow.md` | Implemented; live create/edit/delete and refresh review remains |
| R5.8 | `R5.8-warnings-panel.md` | Implemented; live warning, non-mutation, and invalid-entry recovery review remains |
| R5.9 | `R5.9-ribbon-completion.md` | Implemented; keyboard/accessibility/visual review and the documented property-column scope decision remain |
| R5.10 | `R5.10-selection-overrides.md` | Implemented; live preventive gating and override persistence review remains |
| R5.11 | `R5.11-refresh-only-enforcement.md` | Implemented; production scheduler-to-render, empty-chart, trigger matrix, and failure-recovery host evidence remain |
| R5.12 | `R5.12-period-label-fit-ladder.md` | Implemented; live Month MM/MMM result and setting persistence review remains |
| R5.13 | `R5.13-group-aware-row-insert.md` | Implemented; live group-aware insertion and outline review remains |
| R5.14 | `R5.14-date-labels.md` | Implemented; live date-label selection and placement review remains |
| R5.15 | `R5.15-managed-worksheet-protection.md` | Not implemented; proof-first live feasibility and ADR decision required before any protection adoption |
| R5.16 | `R5.16-ribbon-first-run-and-data-group.md` | Implemented 2026-11-10/11 (ADR-0056) across sixteen commits; `verify-quick`, `verify` and `verify-office` green (61/61 live tests); first-run surface observed live by the owner; the state-2 swap and the menu/gate/insertion passes are still owed |
| R5.17 | `R5.17-repair-rebuilds-a-missing-data-table.md` | Implemented 2026-11-11 (ADR-0057, amendments 2026-11-11) with R5.17a–d in one recovery pipeline; build `-warnaserror` green and the targeted suites pass; `verify-office` not run, so the worksheet-mutating paths are unproved in the host; the Gantt-sheet-writer extraction is recorded debt |
| R5.17e | `R5.17e-single-chart-locator-seam.md` | Planned 2026-11-11; not started. Deferred deliberately: the measured adoption surface is 28 comparison sites across 20 adapters and a locator with one implementation has no consumer yet |
| R5.17f | `R5.17f-no-owner-damage-states.md` | Planned 2026-11-11; not started. Collects the states that survive a refresh and Fix, each needing an integrity finding before a repair |

**Phase 5 completion snapshot (2026-10-31):** R5.1–R5.14 feature code and
automated coverage are present in the current source. Their required live
acceptance checks are not uniformly closed; the R5.11 end-to-end scheduler host
test has been added but could not start Excel in this session (`0x80070520`).
Native outline-handle events remain unproven. R5.15 has not started. Complete
the live acceptance matrix and the unresolved R5.9 property-column scope
decision before claiming Phase 5 exit. The code-side refresh foundation does
not include R4.10 or its benchmark.

### Phase 6 — editable composition and clipboard (Tier A; implemented 2026-11-18/19)

| ID | Guide | Status |
| --- | --- | --- |
| R6.7 | `R6.7-powerpoint-compatibility-spike.md` | Implemented 2026-11-18 (spike ran first; ADR-0066 accepted) |
| R6.1 | `R6.1-export-bounds-model.md` | Implemented 2026-11-18 |
| R6.2 | `R6.2-table-composition.md` | Implemented 2026-11-18 |
| R6.3 | `R6.3-chart-staging.md` | Implemented 2026-11-18 |
| R6.4 | `R6.4-grouping.md` | Implemented 2026-11-18 |
| R6.5 | `R6.5-staging-lifecycle.md` | Implemented 2026-11-18 |
| R6.6 | `R6.6-clipboard-copy.md` | Implemented 2026-11-18 |
| R6.8 | `R6.8-copy-editable-command.md` | Implemented 2026-11-19; manual exit demonstration owed |

### Phase 7 — direct PowerPoint transfer (Tier A; upgraded 2026-11-19; revised 2026-11-21)

| ID | Guide | Status |
| --- | --- | --- |
| R7.1 | `R7.1-powerpoint-adapters.md` | Revised (Tier A; 2026-11-21; typed PIA, no `dynamic`) |
| R7.2 | `R7.2-attach-slide-cases.md` | Revised (Tier A; 2026-11-21; complete matrix, typed attach/start) |
| R7.3 | `R7.3-paste-special-verify.md` | Revised (Tier A; 2026-11-21; production-scale paste validation) |
| R7.4 | `R7.4-slide-fit-position.md` | Revised (Tier A; 2026-11-21; `Bounds`/`PlacementDelta`/`InvalidBounds`, group-only resize) |
| R7.5 | `R7.5-transfer-failures.md` | Revised (Tier A; 2026-11-21; bounded attempts, measured HRESULTs) |
| R7.6 | `R7.6-send-to-powerpoint.md` | Revised (Tier A; 2026-11-21; shared pre-flight, transfer seam, `Mode == Ready` gate) |
| R7.7 | `R7.7-transfer-soak.md` | Revised (Tier A; 2026-11-21; `TransferSoak` gate, fixture ownership, PID manifest) |
| R7.8 | `R7.8-remove-post-paste-slide-fit.md` | Authored (Tier A; 2026-12-05; removes the R7.4 fit, supersedes D-R7.4 via ADR-0082) |

> **Revised 21 November 2026.** R7.1–R7.7 were revised against the Phase-7 review:
> statically typed PowerPoint PIA (no `dynamic`/`Microsoft.CSharp`), a folded host probe
> in R7.1 Step 0, `ExportBounds.Bounds`/`PlacementDelta`/`InvalidBounds` corrections, the
> `RibbonState` `Mode == Ready` gate, and the `TransferSoak` gate split. **No row is
> added or renumbered.** D-G6 is resolved to the typed PIA with a Step-0 package check.

### Phase 8 — 300-DPI PNG export (Tier A; upgraded 2026-11-22 at the Phase-7 exit; R8.2a precedes R8.3)

| ID | Guide | Status |
| --- | --- | --- |
| R8.1 | `R8.1-width-parsing-residual.md` | Landed 2026-11-22 (`7451c0ae`; residual verified, no parser gap; preview-feed contract documented; acceptance linked to `ExportSizeTests` 25/41; no duplicate parser) |
| R8.2 | `R8.2-skia-primitive-renderer.md` | Revised (Tier A; 2026-11-22; upgraded at the Phase-7 exit); Step 0 probed 2026-11-23 (SkiaSharp 4.157.0; beside-the-XLL native route) |
| R8.2a | `R8.2a-font-pinning-adr.md` | Revised (Tier A; 2026-11-22; ADR row) |
| R8.3 | `R8.3-text-hatch-rendering.md` | Landed 2026-11-23 — Step 0 probed; the font pin/resolver + probe refactor, the renderer's text branch, hatch/dash drawing, and the category-1/2/3 golden baselines (Raster 135/135 on the reference machine; 115/115 under the routine gate's `FontProbe` exclusion) |
| R8.4 | `R8.4-representative-render.md` | Revised (Tier A; 2026-11-22; upgraded at the Phase-7 exit) |
| R8.5 | `R8.5-png-metadata.md` | Landed 2026-11-23 — Step 0 probed (SkiaSharp writes no `pHYs`; layout `IHDR → sBIT → IDAT → IEND`); `PngExportEncoder` density patch + `PngCrc32`/`PngChunkReader`/`PngExportBytes`; `PngMetadataTests` byte-level pins with the wrong-density/unit positives and the replace-in-place arm (Raster 179/179) |
| R8.6 | `R8.6-atomic-write-validator.md` | Landed 2026-11-23 — Step 0 probed (`Replace`/`Move`/lock/read-only semantics; sharing violation 0x80070020); `PngFileValidator` + `AtomicPngFileWriter` + typed refusal taxonomy + `PngWriteSeam`; host-free failure matrix green; the live unwritable-path case owed to R8.8 |
| R8.7 | `R8.7-width-controls-preview.md` | Revised (Tier A; 2026-11-22; upgraded at the Phase-7 exit) |
| R8.8 | `R8.8-export-png-command.md` | Revised (Tier A; 2026-11-22; upgraded at the Phase-7 exit) |

### Phase 9 — recovery, resilience, and maintenance (Tier A; upgraded 2026-12-09 by R9.0; gate closed by OD1–OD5)

| ID | Guide | Status |
| --- | --- | --- |
| R9.0 | `R9.0-tier-a-guide-gate.md` | Authored (Tier A — gate); both halves upgraded 2026-12-09; **gate CLOSED 2026-12-09 on owner decisions OD1–OD5; Phase 8 closed** |
| R9.1 | `R9.1-cancellation-deadline.md` | Upgraded (Tier A; 2026-12-09 by R9.0) |
| R9.2 | `R9.2-structured-diagnostics.md` | Upgraded (Tier A; 2026-12-09 by R9.0) |
| R9.3 | `R9.3-corrupted-settings-recovery.md` | Upgraded (Tier A; 2026-12-09 by R9.0) |
| R9.4 | `R9.4-shape-ownership-repair.md` | Upgraded (Tier A; Option C, ADR-0019/ADR-0011 amended 2026-12-09) |
| R9.5 | `R9.5-accessibility-labels.md` | Upgraded (Tier A; 2026-12-09 by R9.0; OD3 option (a) records the RibbonX-only rule) |
| R9.6 | `R9.6-legacy-mapping-docs.md` | Upgraded (Tier A; docs-first; 2026-12-09 by R9.0) |
| R9.7 | `R9.7-crash-recovery-matrix.md` | Upgraded (Tier A; 2026-12-09 by R9.0; consumes the R10.1 matrix prerequisite) |
| R9.8 | `R9.8-offline-audit.md` | Upgraded (Tier A; 2026-12-09 by R9.0; no longer owns the Phase-10 upgrade) |

### Phase 10 — packaging and release-candidate checkpoint (Tier A; upgraded 2026-12-09 by R9.0; gate closed by OD1–OD5; unblocked; public certificate deferred as a release blocker; final release is R11.4 after Phase 11)

| ID | Guide | Status |
| --- | --- | --- |
| R10.1 | `R10.1-supported-office-matrix.md` | Upgraded (Tier A; 2026-12-09 by R9.0; OD1 records `release-owner` = Gekko and the owner-accepted `clean-win11` gap) |
| R10.2 | `R10.2-release-packaging.md` | Upgraded (Tier A; 2026-12-09 by R9.0) |
| R10.3 | `R10.3-code-signing.md` | Upgraded (Tier A; 2026-12-09 by R9.0; OD2: self-signed hook, public certificate **deferred release blocker**) |
| R10.4 | `R10.4-install-instructions.md` | Upgraded (Tier A; 2026-12-09 by R9.0; OD4 option (c): both routes, route (a) default) |
| R10.7 | `R10.7-sbom-freeze.md` | Upgraded (Tier A; 2026-12-09 by R9.0; **must precede R10.5**; OD5 option (a): structural validator only) |
| R10.6 | `R10.6-exploratory-workflow.md` | Upgraded (Tier A; 2026-12-09 by R9.0) |
| R10.5 | `R10.5-full-suite-run.md` | Upgraded (Tier A; 2026-12-09 by R9.0; depends on R10.7) |
| R10.8 | `R10.8-release-candidate.md` | Upgraded (Tier A; 2026-12-09 by R9.0; release-candidate checkpoint — Phase 11 follows and R11.4 owns the final release) |

> **Phase 11 follows.** R11.1, R11.2, R11.3/R11.3a–e and R2.12 change production/schema; R10.8 is the release-candidate checkpoint, and `R11.4-final-release.md` owns the final tag and final evidence manifest after Phase 11. Phase 12 then follows Phase 11 and R11.4; the index above is a Phase 2–12 snapshot and is not restated as the final roadmap row.

### Phase 12 — commercial packaging, signing, licensing, and handover (Tier A; planned 2026-12-09; post-R11.4)

| ID | Guide | Status |
| --- | --- | --- |
| R12.1 | `R12.1-msi-feasibility-spikes.md` | Planned (Tier A; 2026-12-09; spike-only — S1 registration/Trusted Location, S2 runtime prerequisite, S3 MSI determinism; each with a disposable host and a stop condition) |
| R12.2 | `R12.2-wix-msi-packaging.md` | Planned (Tier A; 2026-12-09; WiX v6 per-machine MSI, `ProgramFiles` layout, `UpgradeCode`/`ProductCode` policy, `MajorUpgrade`, launch condition, R10.4 migration, rehearsal) |
| R12.3 | `R12.3-commercial-signing-distribution.md` | Planned (Tier A; 2026-12-09; self-signed XLL + MSI signing, customer trust deployment, authenticated channel, rollback, SmartScreen/Trust Center evidence) |
| R12.4 | `R12.4-contractual-licence-record.md` | Planned (Tier A; 2026-12-09; contractual perpetual licence for the purchased major version, template, optional `ProgramData` record, About/Diagnostics display, no enforcement) |
| R12.5 | `R12.5-commercial-release-handover.md` | Planned (Tier A; 2026-12-09; commercial candidate and handover, customer-host rehearsal, licence record, update/support/rollback notes, commercial tag distinct from R11.4) |

> **Planned, not started.** Phase 12 is the **post-R11.4 commercial track**; R11.4 remains the final technical release and its artifact set remains the XLL. The five rows are **Tier A** because each fixes its questions, hosts, stop conditions, acceptance tests, and evidence commands, but **none has been implemented**: no MSI exists, there is no Microsoft-signed MSI programme, no commercial signing has been performed, and no commercial clean-machine gate has run. Decisions are [ADR-0084](../adr/0084-msi-installer-and-packaging.md), [ADR-0085](../adr/0085-contractual-enterprise-licensing.md), [ADR-0086](../adr/0086-commercial-distribution-and-updates.md) and [ADR-0087](../adr/0087-commercial-signing-route.md).

## Decision register (product decisions a guide may not make alone)

| ID | Decision | First needed by | Where recorded | Status |
| --- | --- | --- | --- | --- |
| D-G1 | Configuration-sheet table set, settings storage, and storage format | R2.7 | ADR-0007 | Accepted and landed |
| D-G2 | Destructive-command undo semantics | R2.7a | ADR-0008 | Accepted and landed |
| D-G3 | Mutation-testing tool and version | R3.13 | R3.13 guide | **Approved 2026-10-05** by the human's instruction to install and proceed — `dotnet-stryker` 5.0.0 pinned in `tool-versions.psd1`, gate wired into `ci.yml` (the `verify.ps1` step of the same name is a disabled stub pending the first full-Core baseline run). Pester guard in `scripts/mutation-gate.Tests.ps1` (26 tests, 12 positive); **a green mutation-gate run has not yet been observed** — the guard's first observed pass is recorded in `docs/STATUS.md` when it happens. No longer open. |
| D-G4 | Pinned-font provisioning | R8.2a | ADR-0070; R8.2a guide | **Resolved 2026-11-23** — Option B: use the Office-installed Aptos faces in place through the explicit SkiaSharp typeface loader with a fail-closed per-face identity check; no bundling (no redistribution right established); [ADR-0070](../adr/0070-font-pinning.md) |
| D-G5 | Code-signing certificate procurement | by Phase 8 | R10.3 guide | **Deferred release blocker (OD2, 2026-12-09)** — the public certificate is deferred; a self-signed certificate covers the R10.3 hook and internal testing, and public signing blocks the public Trust Center gate until a certificate is procured. The researched routes are recorded in R10.3. |
| D-G6 | PowerPoint interop dependency (typed PIA; package check) | R7.1 | R7.1 guide; ADR + `Directory.Packages.props` only if `ExcelDna.Interop` 16.0.0 does not expose the PIA | **Resolved 2026-11-21** — statically typed PIA; no `dynamic`/`Microsoft.CSharp`; Step 0 verifies the package |
| D-G7 | Named-style label/colour capability schema | R2.7b | ADR-0009 | Accepted 2026-09-23 |
| D-G8 | Defer R2.10 and R3.13 until after the R4.9 first-live slice | R2.9/R3.12 | ADR-0010 | Accepted 2026-09-23 |
| D-G9 | Label `Auto` cascade order and the blocked-label widest-gap truncation fallback | R3.6 | ADR-0015 | Accepted 2026-09-26 |
| D-G10 | Approved event-date display format | R3.11 | ADR-0016 | Accepted 2026-09-26 — `dd/mm/yyyy`, new `DateDisplayFormat` setting, schema 2→3 |
| D-G11 | Clipped-event date-label policy | R3.11 | Entity guide §23 revision 5; product owner 2026-09-26 | Accepted — a clipped event always shows the TRUE date; code-owned rule, not a workbook setting, so no schema advance |
| D-G12 | Shared scene ownership for a deduplicated entity | R3.10 | ADR-0017 | Accepted 2026-09-26 — third owner kind `Rows`; amends ADR-0013 |
| D-G13 | Text alignment gets its own enum | R3.11 | [ADR-0018](../adr/0018-text-alignment-is-not-a-label-position.md) | Accepted 2026-09-26 - add a closed `GanttTextAlignment` (`Left`, `Centre`, `Right`) and retype `SceneText.Alignment` and `SceneStyle.Alignment` from `GanttLabelPosition`. Section 4's centred-header rule is currently inexpressible because a label-position enum is being reused as a text-alignment enum. **Landed before `R3.12`**, which is the row that commits the golden scene snapshot. Landing it first avoided a golden-fixture regeneration, not a frozen format: `SceneSnapshot` carries an explicit `Version` and refuses anything else, so a later change is a version bump plus a regenerated fixture (ADR-0018 D2, which corrects the earlier "point of no return" claim). ADR-0013's real constraint is that *consumers* migrate together, and there are none yet. Rejected: adding `Centre` to `GanttLabelPosition` (entrenches the type confusion); shipping `Left`/`Right` only (a visible section 4 violation) |
| D-G14 | The per-entity equivalence field table is a **restatement** of the landed model, not an extension of it | R3.16 | R3.16 guide; entity guide revision 6 | **Accepted 2026-09-27 by the product owner**; proposed 2026-09-26 — product-owner approval required before the guide is edited.** Verified against the committed golden on 2026-09-26, which corrected three rows of the first draft: the panel row has no fixture, because panel primitives are emitted only when a `PanelTheme` is supplied and the reference build supplies none; the "Labels" row was two rows, since description/date labels sit at `ZLayer` 70 with lane and stack keys while a delineator label sits at `ZLayer` 75 with both null; and the header labels are separate identities at `ZLayer` 80, the year label using a `chart:year-label:` prefix and the period label appending `:label` to its rectangle's id. The delineator row now also states that a same-date pair shares one line but keeps one label per row. The table names only fields the model already carries; any cell needing a new field reads "not carried by the model; excluded", and no token value, z-layer, or label position changes. It is keyed to **primitive kind, owner, and lifetime** rather than to the guide's prose entity names, because one prose row bundles primitives with different owners and lifetimes, and owner plus lifetime are what change renderer behaviour. Chosen over extending the model to fill the table, which would make the contract fit the model instead of recording it, and over leaving the field lists in the test file, which leaves the renderer contract in an agent's reading rather than in the guide. The optional legend §25 becomes a row marked empty rather than an omission. **Identifier scope:** the role suffix and `{placeholder}` structure are contractual because the identifier is the shape name and the reconciliation key, but the formatting of an interpolated value is not — `chart:grid:{x}` formats a double `"R"` and `chart:period:{yyyy-MM-dd}` a date today, and changing either changes the identifier for every affected shape, so reformatting is an owned-set replacement rather than a cosmetic edit. `SceneGroup` membership and child order stay out (R6.4). The table states the panel row's contract but explicitly not its test coverage, because none exists. Instrument is a decision-register entry, not a new ADR, because no architectural rule changes — D-G14 makes an existing model rule explicit and consultable |
| D-G15 | A renderer **translates the chart bounds to a zero origin and carries the delta**, and the **outer padding stays inside the bounds on all four sides** | R3.15 (question it left open) | Entity guide §1 revision 7; R4.3 Step 0; R6.1 D1 | **Decided 2026-09-27 by the product owner; PROVISIONAL pending the R4.3 Step-0 probe.** `ChartBounds` is derived by expanding the content union by `ChartOuterPaddingPt` (`FrameBandsBuilder`), so a chart whose content starts at the origin has a **negative** bounds origin. That is legal in the scene — `RectD` permits negative coordinates deliberately — but Excel cannot express a negative shape offset, so placement must be computed rather than copied. Chosen over anchoring to the caller's `PlotBounds`, which would make the panel's measured relationship to the plot the chart's frame and reintroduce a second source of truth of exactly the kind R3.15 removed; and over refusing a negative origin, which would reject the catalogue's own default `ChartOuterPaddingPt = 6` for the ordinary panel-at-origin layout. The translation is uniform across every primitive kind — a rect's `Bounds`, a line's `From`/`To`, a polygon's `Points`, a text's `TextBounds` — and must change no relationship inside the scene, including whether a label sits outside the chart. **The padding is inside the bounds, not a renderer-side margin**, because §1 also says empty whitespace outside the bounds is not exported: a crop computed from an un-translated `ChartBounds` would silently drop exactly `ChartOuterPaddingPt` of margin, which is why R6.1 D1 now requires the delta. **Both rules were already true of the code before this decision** — the padding was always applied inside the bounds, and `FrameBandsBuilderTests` already asserted the resulting `-6` origin — so this records an existing behaviour and adds the placement rule rather than changing geometry. Provisional means exactly one thing: how the *host* handles a negative offset is unprobed, and R4.3 carries a named Step-0 obligation to establish whether it is rejected, clamped, or re-anchored. The rule is what the host must end up doing, not evidence that it does |

## Open release risks (2026-12-09)

| Risk | Owner | Blocks | Replacement gate |
| --- | --- | --- | --- |
| Public code-signing certificate deferred (D-G5; OD2); a self-signed certificate covers the hook and internal testing only | Gekko (release owner) | R10.3, R10.8, R11.4 | Publicly trusted signed and verified candidate; Excel loads it under production-like Trust Center policy |
| No clean Windows 11 target machine (ADR-0001 names one self-hosted runner; ADR-0005 says one is owed; owner-accepted, OD1) | Gekko (release owner) | R10.1, R10.5, R11.4 | An R10.1 matrix row with a recorded clean-machine host run; accepted as a release limitation for this release |
| SBOM/notices/inventory tooling not yet implemented; R10.7 fixes the generator as offline repository scripts with no new package, and OD5 option (a) records the structural validator | R10.7 | R10.7, R10.5 | Pinned generator; validated SBOM; third-party notices; package-inventory cross-check |
| Release install/update/rollback/uninstall procedure not written or rehearsed (OD4 option (c): route (a) default, route (b) gated on a named primary source) | R10.4 | Phase 10 exit, R11.4 | Dated four-phase clean-VM rehearsal record |

## Known drift resolved by revision 5

- KNOWN-LIMITATIONS L4 now names R8.4 as the first approved-PNG gate; R3.12 produces only the deterministic scene snapshot.
- The Show-Properties contract is defined by entity-guide revision 3. R5.9 still owns the separate undefined in-cell validation scope for `StyleKey`/`LabelPosition`.

## Authoring and reconciliation verification

The original 80-guide corpus was authored on 21 September 2026. Revision 5 added eight roadmap-guide records (seven R2 hardening rows and R5.6a), bringing the manifest to 88. The current local reconciliation is verified by Markdown link checking, roadmap-ID/guide existence checks, `git diff --check`, and the relevant automated test/gate commands as work items land. Office-host gates are never inferred from documentation-only authoring.
