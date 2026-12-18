
# Implementation roadmap — revision 22

<!-- SKILL-SUMMARY:START -->
Phase-by-phase work-item list (R0.x .. R12.5), the pre-Phase-9 Tier-A
guide gate (R9.0), the release-candidate checkpoint (R10.8), the final
technical release (R11.4) after Phase 11, the post-R11.4 commercial
track (Phase 12: MSI packaging, signing and distribution, contractual
licensing, handover), the cross-phase compatibility matrix, and the
scope-change protocol.

Do not get wrong:
- One roadmap row is normally one commit; split a row if the diff
  gets hard to review, never combine unrelated rows.
- Every acceptance criterion naming a test count, command, or
  artifact must link to a specific test or script step — drift
  between this doc and the code is itself a defect
  (docs/08-TEST-CHECKLIST.md section I).
- A phase exits only on its stated automated demonstration. A
  screenshot supports evidence; it never substitutes for it.
- Phase 8/9/10 status (revision 21, 2026-12-09): Phase 8 is closed by
  owner ruling; R9.0's gate is CLOSED on owner decisions OD1–OD5; all
  sixteen Phase 9/10 guides are Tier A; Phase 9 may start and Phase 10
  is unblocked. Release blockers stay separate: the public code-signing
  certificate is deferred and no clean Windows 11 target machine exists
  (owner-accepted).
- Phase 12 status (revision 21, 2026-12-09): **planned, not started**. It
  runs after R11.4 and is the **commercial** track; **R11.4 remains the
  final technical release** and its artifact set remains the XLL. No MSI
  exists, there is no Microsoft-signed MSI route, and no commercial
  clean-machine gate has run.
<!-- SKILL-SUMMARY:END -->

<!-- SKILL-TOOLS:START -->
- `github__list_commits` / `git_tool` — verify "one row is one commit" and Conventional Commit prefixes.
- `github__get_pull_request_status` — verify green CI before declaring a phase exit (the W-12 rule).
- `github__get_pull_request_files` — check the diff links to a specific test or script step.
- `dotnet_test` — run the named test or script step an acceptance criterion references.
- `combined-mcp-server__read_file` on `docs/work-items/` — confirm a work-item file exists before implementation.
- `memra_add` — record one work-item completion fact per landed item (3-5 lines: ID, commit, gates, Office status, next item). Not commit text or test counts — see `docs/06-LLM-PROTOCOL.md` "Persisting the ledger".
- `memra_add_decision` — record an irreversible design decision with the context that made it irreversible.
- `memra_bootstrap` — recall prior decisions at session start before restating unknowns.
<!-- SKILL-TOOLS:END -->

> **R3 composition remediation (28 September 2026, `docs/REMEDIATION-PLAN-A.md`)** — An external review of the R3.1–R3.13 composition and the R4.1–R4.5 adapters produced a remediation brief. Every claim was re-verified against source before acting and three were found incomplete or wrong; the verified plan is `docs/REMEDIATION-PLAN-A.md` and the brief itself is **not** a tracked source of requirements. Commit A is done (ADR-0021, ADR-0022) and closes the R3-side items: `Splitter`/`Spacer` reach lane layout for the first time, the §10 band is implemented, "empty scene" means "no visible scene-producing entity", and the delineator style has one authority. **No roadmap row is added, removed, renumbered, or re-scoped** — this is corrective work inside already-approved rows, and the row count is unchanged. The remaining items were the per-row `PanelCellGrid` and one panel-bounds authority (blocking R4.6+), the `ApplyZOrder` ownership preflight (blocking R4.7), and the R4.6/R4.7 sequencing the R4.7 work item already records. **All three are now closed** (remediation commits B, C, and D: ADR-0023 and ADR-0024 for the per-row measurement and the single panel-bounds authority, and the `ApplyZOrder` preflight, recorded in the later sections of [the repository map](REPO-MAP.md) and in R4.7's Step 0). **The golden scene snapshot was regenerated and approved in a separate human-reviewed commit** (`4278a49`, plan and verified delta in `docs/REMEDIATION-PLAN-GOLDEN-AND-D.md`), then regenerated once more after the label-suppression fix (`4c29675`); the D4 policy that regeneration be its own reviewed commit was followed both times.

> **Revision 10 (29 September 2026) — pre-R4.9 hierarchy, projection and orchestration.** Two tracked input documents, [`GanttCreator_R3_R4_Architecture_Roadmap_Review_REV5.md`](GanttCreator_R3_R4_Architecture_Roadmap_Review_REV5.md) and [`GanttCreator_Revised_Implementation_Plan_REV6.md`](GanttCreator_Revised_Implementation_Plan_REV6.md), propose the corrections the product model needs before Refresh can be locked: real parent/child rows, projected child shapes, Critical Interval as a user-authored child, uniform worksheet geometry, hidden engine metadata, Ribbon Row Styling, derived Duration, and a Refresh orchestrator. **They are governance inputs, not the contract** — ADR-0025 places them in `AGENTS.md`'s source-of-truth order below the entity guide, and [`PRE-R4.9-DECISION-REGISTER.md`](PRE-R4.9-DECISION-REGISTER.md) records which of their proposals were changed or rejected, because four of them conflict with landed behaviour and a fifth was implemented wrongly by an earlier draft of the plan. **This revision inserts nine rows, R4.7A–R4.7H and R4.8A, all of which must complete before R4.9.** No existing row is removed or renumbered; the cross-phase rows **R5.2, R5.3, R5.5 and R6.2 are re-scoped** (each is named in the Phase 4, Phase 5 and Phase 6 notes below, and in the summary that closes this revision). This revision contains **124** commit-sized work items, counted from the phase tables. Revision 9's stated 111 came from an earlier count that did not match the tables, so this figure is measured rather than inherited — the discrepancy predates this revision and is recorded here rather than silently absorbed.
>
> Three of the nine reverse landed behaviour and therefore carry ADRs. **R4.7D** removes live lane auto-growth, deleting `LaneLayoutBuilder`'s `Math.Max(LaneHeightPt, contentHeight)` and the `08-TEST-CHECKLIST.md` §B invariant that states the same rule, because a projected child must share its parent's lane and lane geometry has to flow from the worksheet into Core (ADR-0026). **R4.7E** keeps the Critical Interval a **filled rectangle** — the guide says every host renderer draws a line from the rect, and zero of the three do, so the reinterpretation is removed rather than implemented in three places; `CriticalFill` carries `#FF0000` and `CriticalLinePt` is retired (ADR-0027). **R4.7G** removes `Above`/`Below` and *amends* ADR-0015 rather than superseding it, because the existing truncation fallback is confirmed correct and is reused as built (ADR-0028). **R4.7C** advances the workbook schema 4 → 5 in place, with no migration (R4.7A already advanced it 3 → 4 for `SiblingOrder`), per the owner's confirmation that there are no active users (ADR-0029). Two of the nine — R4.7B and R4.7D — change scene geometry and so require human-reviewed golden regenerations; **CORRECTED 2026-09-30: this revision originally claimed R4.7E "does not" need a golden regeneration "because the committed golden contains no critical overlay primitive". That was FALSE — the snapshot does contain one.** The premise that let the divergence survive was never "the golden is silent" but "no renderer implemented the guide rule". In the event R4.7E geometry was pulled forward into commit `017199f` (owner ruling 2026-09-30: the critical interval is a parent-independent span half the predetermined `ActivityHeightPt`), it DID change the snapshot, and that regeneration shipped as its own commit `806a632`. **Each regeneration ships in its own dedicated, human-reviewed commit**, alongside its stated reason, per `AGENTS.md`'s golden policy.
>
> **R4.9 becomes integration and must invent no architecture.** It is the row that locks the Refresh sequence, so every contract it depends on lands first: R4.7A → R4.7B → R4.7D are strictly sequential; R4.7C, R4.7F, R4.7G and R4.7H are independent of one another; R4.7E needs R4.7B and R4.7C. R4.8A needs all eight (R4.7A–R4.7H). Cross-phase rows are rescoped rather than added — R5.3 loses the parent/child mechanics to R4.7A and keeps the permitted-Type selector and delete/promote UI, R5.2 hands the size-preset model to R4.7H, R5.5 rescopes to the horizontal-only label set, and R6.2's export panel becomes the collapsed top-level rows while all child graphics still render.

> Created 2 September 2026 under a new filename. Revision 9 (26 September 2026) inserts one row, `R3.16`, which gives the entity guide's per-entity **field** table its own commit. R3.14 could only *assemble* its three equivalence field lists, because the guide's "Entity-to-renderer equivalence" section states which representation each entity takes in each renderer, not which fields it carries — so the contract a renderer author must satisfy was assembled inside a test file rather than stated in the guide. Three gaps make the amendment necessary before Phase 4: the critical interval is a `SceneRect` one `CriticalLinePt` tall in the scene but a *line* in all three host renderers and the table never says so; two rows (data panel/header, validation indicator) draw no live host object at all and a reader cannot tell that from the current text; and seven of ten rows have no field-level proof. The row changes **no token value, z-layer, or label position** — it names only fields the landed model already carries, and any cell that would need a new field reads "not carried by the model; excluded". The optional legend (§25) becomes an eleventh row marked empty rather than an omission. The row is blocked on product-owner approval of the field lists before the guide is edited. No row is removed, renumbered, or re-scoped; this revision contains 111 commit-sized work items. Revision 8 (26 September 2026) inserts one row, `R2.7d`, which carries the approved event-date display format as a workbook setting. ADR-0016 names the value (`dd/mm/yyyy`) because entity guide §3 and §23 referred to "the approved display format" without specifying one, which armed R3.11's own stop condition: the twelve settings approved by ADR-0007 D3 contain no date-format key, and `PeriodLabelFormat` selects the period-header band label only. The row advances the workbook schema version 2 → 3 because ADR-0007 D3 makes the exact settings key set a schema contract. No row is removed, renumbered, or re-scoped; `R2.7d` lands ahead of R3.11 rather than inside it because it changes the schema contract R3.11 reads. This revision contains 110 commit-sized work items. Revision 7 (26 September 2026) records ADR-0015: the label `Auto` cascade order and the blocked-label outcome. Span `Auto` becomes `Right → Left → Inside`; the delay event's `Inside` is a style-level default evaluated once rather than a special case; and a label no candidate can accommodate takes the widest free gap, truncated with a single-character `…` and one warning. No roadmap row is added, removed, renumbered, or re-scoped by this revision — the work-item count is unchanged and every ID keeps its meaning — because ADR-0015 changes the contract R3.6–R3.8 implement, not the set of rows. Revision 6 (25 September 2026) inserts one row, `R2.7c`, which gives the Core style registry's resolved formatting its own commit. The StageInspect audit landed `GanttStyleResolver` as prerequisite work, but that resolver could only read `GanttCatalogues.StylePresets`, so a user-authored style was invisible to resolution — a gap against R2.7b's save/reopen gate and R5.6a's Custom Activity Refresh gate. R3.14 requires resolved style tokens in its equivalence field list, but it is blocked behind unimplemented R3.6–R3.12, so the registry payload lands first as its own tracked row rather than being folded into a test row. Revision 5 (23 September 2026) applied the approved R2 findings implementation plan: eight rows were inserted (`R2.1a`, `R2.2a`, `R2.4a`, `R2.4b`, `R2.5a`, `R2.6a`, `R2.7b`, `R5.6a`), ADR-0009 defines named-style capability columns, and ADR-0010 records the first-live-slice sequencing exception that moves R2.10 and R3.13 after R4.9 without removing or weakening either row. This revision contains 109 commit-sized work items. No existing ID was renumbered, reused, or removed, so work-item files, STATUS, and ADR references keep resolving. Revision 4 (21 September 2026) remains the historical basis for all unchanged rows and gates.

> **Revision 18 (9 December 2026) — Phase 9/10 plan correction.** This revision corrects the Phase 9/10 plan set after a code-review audit. It adds **R9.0**, the pre-Phase-9 Tier-A guide gate, which owns upgrading all 16 Phase 9/10 guides and resolving every deferred mechanism (R9.1 host-yield/cancellation contract, R9.6 document home, R10.1 matrix home, R10.2 determinism harness, R10.3 signing tool, R10.4 install mechanism, R10.7 SBOM tool). It removes the Phase-10 guide-upgrade clause from R9.8, makes the R10.1 supported matrix a Phase 9 prerequisite with an owner record, reorders Phase 10 so R10.7 precedes R10.5, renames Phase 10's outcome to the release-candidate checkpoint, and adds **R11.4**, the final release row after Phase 11. It also aligns R9.4 with the existing `OwnedShapeWithoutValidTag` → `Refuse` classification, corrects R9.6's schema facts to the 18-column `GanttTableSchema.Default`, and records the signing, clean-machine, SBOM, and release-install risks. **No row is removed or renumbered**; R9.8's obsolete Phase-10 upgrade clause is removed and R10.8 is reframed as the release-candidate checkpoint, and R9.0 and R11.4 are new IDs. The row count is not re-derived here; the phase tables remain the authority.
>
> **Revision 19 (9 December 2026) — R9.0 status closure.** Both halves of the pre-Phase-9 Tier-A gate are upgraded against landed code: **R9.1–R9.8 are Tier A except R9.5**, which is Tier A pending **OPEN DECISION 3** (the resource-backing rule for non-Ribbon error strings), and **R10.1–R10.8 are Tier A except R10.4**, which is Tier A pending **OPEN DECISION 4** (the production Excel add-in registration method); **R10.7's full-schema validator is conditional OPEN DECISION 5**. OPEN DECISIONS 1 (matrix approver identity and clean Windows 11 owner/date) and 2 (certificate owner/date, D-G5) also remain open. **The gate is not closed**, so Phase 10 has not started; R9.1–R9.8 may start once the human accepts the Phase 9 half. The R10.1 matrix home is [`docs/SUPPORTED-OFFICE-MATRIX.md`](SUPPORTED-OFFICE-MATRIX.md), linked from the R10.1 row and the Phase 10 note. Phase 10 remains the release-candidate checkpoint and R11.4 still owns the final release after Phase 11. **No row is added, removed, renumbered, or re-scoped**; only the R9.0/Phase 9/Phase 10 status text, the matrix link, and the revision heading change.

> **Revision 20 (9 December 2026) — owner decisions and gate closure.** Revision 20 supersedes the revision 19 gate status. The release owner (Gekko) recorded five decisions on 2026-12-09. **OD1** approves the supported Office matrix (`release-owner` = Gekko) with **no clean Windows 11 target machine**, so `clean-win11` stays `untested` as an owner-accepted release limitation. **OD2** uses a **self-signed certificate** for the R10.3 hook and internal testing and **defers the public certificate**, which remains a release blocker. **OD3 option (a)** keeps the **RibbonX-only** resource rule, so R9.5's three `CommandBoundary.Dialog.cs` constants are intentional. **OD4 option (c)** supports **both registration routes**, with route (a), the user-opened stable `current\...xll`, as the default and route (b) gated on a named Microsoft primary source at implementation. **OD5 option (a)** accepts the **offline structural CycloneDX validator** with no full schema validator. The same ruling **closes Phase 8**: the owner verified the copy-to-file remembered export folder, and the R8.6 unwritable-path case was not separately evidenced and is closed by that ruling. **The R9.0 gate is closed; all sixteen Phase 9/10 guides are Tier A; Phase 10 is unblocked.** The public certificate and the absent clean Windows 11 machine are recorded as **release blockers**, not gate blockers; R9.4's future missing-tag repair policy remains a future ADR question. **No row is added, removed, renumbered, or re-scoped**; only status text, the Phase 8/9/10 notes, and the revision heading change.
>
> **Revision 21 (9 December 2026) — post-R11.4 commercial track.** This revision adds five rows, **R12.1–R12.5**, as **Phase 12**, which runs **after R11.4**. **R11.4 remains the final technical release** and its artifact set remains the packaged **XLL**. Phase 12 is the **commercial** track for the one-company sale: MSI feasibility spikes, WiX v6 per-machine MSI packaging, self-signed signing with customer-deployed trust, a contractual perpetual licence covering the purchased major version with no in-product enforcement, and a commercial handover. Decisions: [ADR-0084](adr/0084-msi-installer-and-packaging.md), [ADR-0085](adr/0085-contractual-enterprise-licensing.md), [ADR-0086](adr/0086-commercial-distribution-and-updates.md), [ADR-0087](adr/0087-commercial-signing-route.md). **No existing row is removed, renumbered, or re-scoped, and no R10 fixed contract changes**: R10.2's two-clean-build determinism, R10.3's signing hook, R10.4's install routes, R10.5's suite, R10.7's SBOM and R10.8's candidate checkpoint stand for the technical release, and each of R10.2–R10.5, R10.7, R10.8 and R11.4 carries a one-paragraph cross-reference recording exactly that. Every Phase 12 spike and commercial evidence row is **planned/unknown**: **no MSI exists**, there is **no Microsoft-signed MSI programme** (the Store re-signs MSIX/AppX only, and AppSource/Microsoft Marketplace publishes Office web add-ins, not XLL/COM add-ins), and **no commercial clean-machine exit gate has run**. An agent must not describe the MSI, the signing or the handover as existing or passing.

> **Revision 22 (11 December 2026) — R9.6 deprecated.** The owner ruled that **R9.6 is deprecated and legacy mapping is no longer required**. The live walkthrough and the definition-of-done rows are **waived** and **no further work is required**. The guide, the synthetic fixture and the document tests are **retained** pending a separate removal decision that needs explicit owner approval. **No row is removed, renumbered, or re-scoped**, and the Phase 9 exit demonstration is unchanged.

## How to use this roadmap

- Complete items in order unless an approved ADR records why order changed. Order is table order; row IDs are stable historical labels.
- Row IDs are never renumbered or reused. A row inserted between two existing rows carries a letter suffix (for example `R2.7a`) so work-item files, STATUS, and ADR references keep resolving.
- One row is normally one commit. Split a row if the diff becomes difficult to review; do not combine rows merely because they are related.
- Create a work-item file before implementation. Record the exact acceptance tests and evidence.
- Every work-item acceptance criterion that names a test count, a command, or an artifact must link to a specific test or script step. Drift between the doc and the code is a defect (see `docs/08-TEST-CHECKLIST.md` section I).
- Every visual/layout/style/export work item names the affected sections of `docs/07-GANTT-ENTITY-GUIDE.md` and tests the defined cross-renderer contract.
- A row flagged *landed early* in a phase note was already satisfied by an earlier row's commit; implement only the residual the note describes, and link the acceptance criteria to the existing tests.
- A phase note's *picks up* clause lists deferrals recorded in earlier work items that the row owes; implementing the row without them is drift.
- Every code commit must pass `scripts/verify-quick.ps1`; every phase exit and pull request must pass `scripts/verify.ps1`.
- A phase exits only after its stated demonstration. A screenshot is supporting evidence, not a substitute for automated assertions.
- Use synthetic construction data. Do not add customer schedule data to tests or examples.

The **Automated gate** is run from the terminal and CI. A **Visual Studio / Office gate** marked `Required` must be demonstrated against desktop Excel or PowerPoint on Windows, normally launched or debugged through Visual Studio. `None` means the commit does not require Office; it does not waive the automated gate. A work item cannot be marked done when a required Office gate was not run.

A Required Office gate is either a **runner gate** — an assertion expressed as an `OfficeIntegration` test wired into `scripts/verify-office.ps1` on the self-hosted runner, following the R2.2/R2.4/R2.6 pattern of Moq contract tests plus a tagged live test — or a **human gate**, which needs a Visual Studio/manual session because it exercises judgement. Every Required gate that can be written as an assertion is a runner gate. A phase exits only when every item-level Required Office gate in the phase is recorded as run in `docs/STATUS.md` — a PASS, or a defect with an owner; pending gates are listed there explicitly rather than left implicit. Office-gate evidence records the host Windows and Office build every time, so the R10.1 supported matrix is assembled from phase-exit records instead of being discovered at the end.

## Phase 0 — repository and quality foundation

Goal: a clean solution that fails fast on warnings, formatting, dependency drift, and broken tests.

| ID | Reviewable commit outcome | Automated gate | Visual Studio / Office gate |
| --- | --- | --- | --- |
| R0.1 | Add governance kit, licence, security policy, and contribution entry point | Validate Markdown links, rule discovery, and skill schemas | None |
| R0.2 | Add `global.json`, solution, project folders, and allowed project references | Release build and architecture reference test | Required: open the solution and confirm every project and x64 configuration loads |
| R0.3 | Add central package management, locked restore, and approved initial packages | Locked restore succeeds twice from clean package state | None |
| R0.4 | Add `.editorconfig`, `Directory.Build.props`, analyzers, nullable, and warnings-as-errors | Format check plus a temporary warning that must fail before removal | None |
| R0.5 | Add xUnit test projects and one non-trivial sample test per test project | `dotnet test` discovers and passes every test project | Required: Test Explorer discovers the same test projects |
| R0.6 | Add quick/full verification scripts and coverage settings | Both scripts pass from a clean clone and enforce configured thresholds | None |
| R0.7 | Add Windows CI for restore, format, build, unit tests, and artifacts | Branch workflow passes and a deliberate failure produces a useful annotation | None |
| R0.8 | Add versioning and local rolling-log abstractions with privacy-safe defaults | Unit tests for version string, rotation, and redaction | None |

> **R0.8 note (do not skip):** while adding the rolling-log abstractions,
> also close the two tooling gaps deferred as **L6** and **L7** in
> `docs/KNOWN-LIMITATIONS.md` — lint the GitHub Actions workflow
> (actionlint or equivalent, pinned) and add unit tests for the PowerShell
> scripts in `scripts/` (Pester or equivalent, wired into
> `verify-quick.ps1`). Phase 0 does not exit until L6 and L7 are closed or
> re-dated by an approved decision.

Exit demonstration: a new developer clones the repository, runs one documented command, and gets a clean Release build and test report without opening Office.

## Phase 1 — Excel-DNA host and Ribbon shell

Goal: reliably load, debug, and unload the add-in before product behaviour is added.

| ID | Reviewable commit outcome | Automated gate | Visual Studio / Office gate |
| --- | --- | --- | --- |
| R1.1 | Add Excel-DNA 1.9 entry point with `AutoOpen`/`AutoClose` logging | Entry-point/log contract tests and Release build | Required: F5 loads the correct x64 XLL; `AutoOpen` and `AutoClose` breakpoints hit |
| R1.2 | Add minimal valid RibbonX resource with a Gantt Creator tab | Ribbon XML namespace, IDs, and callback contract tests | Required: Excel displays one Gantt Creator tab without Ribbon errors |
| R1.3 | Add diagnostics command showing add-in/Office/bitness identifiers | Callback/application-command unit tests | Required: click Diagnostics and hit the callback breakpoint in Visual Studio |
| R1.4 | Add one command error boundary with operation IDs and user-safe messages | A thrown fake command produces one log record and one translated result | Required: forced Excel callback failure shows one safe message and retains usability |
| R1.5 | Add Ribbon state service and invalidate mechanism | State getters are deterministic and side-effect-free | Required: controls enable/disable correctly as workbook state changes |
| R1.6 | Add deterministic add-in shutdown and owned-resource cleanup | Lifecycle and cleanup contract tests | Required: repeat Excel open/close five times with no add-in error or owned orphan process |

Exit demonstration: F5 launches Excel, the Ribbon appears, Diagnostics works offline, a breakpoint is hit, and forced failure produces one safe dialog and one useful log record.

## Phase 2 — worksheet contract and data access

Goal: create/read the visible single-sheet data model without rendering.

| ID | Reviewable commit outcome | Automated gate | Visual Studio / Office gate |
| --- | --- | --- | --- |
| R2.1 | Define table column names, event types, and schema version in Core | Enum, schema, and serialization round-trip tests | None |
| R2.1a | Pin stable Type machine identity separately from the 16 persisted display labels; clarify selectable Types versus visual guide sections | Exact enum name/value pins plus existing catalogue/display/schema tests | None |
| R2.2 | Implement `Initialise Sheet` to bring a workbook into the supported state: adopt the blank active worksheet as `tblGanttData`'s home, or create one, plus `_GanttCreatorConfig` | Adapter tests assert exact names, the adopted-blank path leaves one visible sheet and one `xlSheetVeryHidden` sheet and no others, the create path leaves two visible sheets (the preserved original and the new Gantt Data) and one `xlSheetVeryHidden` sheet, and typed refusals mutate nothing | Required: initialise a blank workbook and inspect table, plot anchor, helper visibility, and sheet count |
| R2.2a | Restrict worksheet adoption to pristine sheets; preserve cell-empty sheets containing non-cell user state and create a new Gantt sheet | Contract matrix for A1-only used range, shapes, comments/threaded comments, names, tables, pivots, queries, and hyperlinks proves preserved original plus exact create mutation set | Required: create a blank cell-only sheet with real shape/comment/name state and prove it remains unchanged |
| R2.3 | Add stable ID generation and preservation independent of row number | Insert, sort, move, and delete contract tests | Required: sort and insert rows in Excel; IDs remain stable and unique |
| R2.4 | Read cell values into neutral row DTOs without locale display parsing | 1900 date-system and multiple-culture conversion tests | Required: read representative real Excel dates under both supported locale formats |
| R2.4a | Isolate date-system support/refusal behind an Office-free converter while retaining ADR-0006's 1904 rejection | Converter support/serial tests and reader refusal-before-body tests | Required: existing live 1904 refusal remains deterministic |
| R2.4b | Preserve blank/value/Excel-error/unsupported states in neutral typed DTO cells | Known and future Excel error mapping, unsupported typed-value tests, and live error-cell round-trip | Required: real Excel error cells remain distinguishable from blanks |
| R2.5 | Map DTOs into Core events with all-errors validation | Table-driven valid, invalid, and all-errors tests | None |
| R2.5a | Make validation the deterministic cell-state normalizer and require Critical Interval parents to be valid mapped spans | Relevant/irrelevant cell-state matrix, new-validator positives, warning-event inclusion, and deterministic cross-row tests | None |
| R2.6 | Add row-level error reporting without mutating valid input | Fake-worksheet mutation and error-order tests | Required: invalid rows show actionable errors while original cells remain unchanged |
| R2.6a | Keep Notes a replaceable reporter and enforce protection-guard-first note mutation | Zero-mutation protected refusal, ownership preservation, and architecture mutation-discovery tests | Required: protected-sheet Validate changes no user or owned notes |
| R2.7 | Persist versioned workbook settings and style/metric tables on `_GanttCreatorConfig` | Settings/style/metric round-trip plus invalid/missing schema tests | Required: save/reopen and confirm the preserved-original-sheet-or-Gantt-Data visible sheet rule, one VeryHidden helper, and retained settings |
| R2.7a | Add the destructive-command policy ADR: confirmation, undo-or-no-undo semantics, and protected-sheet typed refusals | Policy contract tests for every mutating command: confirmation before delete, the approved undo semantics, and a typed refusal with no partial mutation when the target sheet or workbook is protected, extending R2.2's `TargetProtected` pattern | Required: exercise one confirmed destructive command and one protected-sheet refusal in Excel |
| R2.7b | Materialise each named style's default/allowed label positions and colour-override capability | Built-in projection, user-row round-trip, capability validation, and catalogue-hash tests | Required: save/reopen preserves custom style capabilities and hash |
| R2.7c | Carry each named style's resolved formatting and default label position in the Core style registry so resolution covers user styles, not only built-in presets | Registry-construction guard tests, built-in and user-style projection tests, resolver override-precedence and Type-default-fallback tests, and a round-trip proving a user style's formatting survives a writer/reader regeneration and resolves identically from a rebuilt registry (`A_user_style_resolves_identically_after_a_registry_rebuild`) | None |
| R2.7d | Add the approved `DateDisplayFormat` setting and advance the workbook schema version | Settings key-set, key-order, default-value, strict-parser refusal, and `en-GB`/`en-US` culture-invariance tests; schema-version pin | None |
| R2.8 | Add add-activity, add-milestone, and add-delineator row commands | Command/contract tests for defaults, IDs, and insertion position | Required: invoke all three Ribbon commands and inspect the resulting visible rows |
| R2.9 | Materialise the central Type catalogue and apply its named-range dropdown | Catalogue uniqueness/hash, type/style/date/capability mapping, defined-name, and validation tests | Required: full-name dropdown appears on existing/new rows and resolves only through `_GanttCreatorConfig` |
| R2.10 | Add VeryHidden configuration integrity, migration, and safe-repair workflow | Missing/corrupt/wrong-visibility/version/hash tests preserve valid custom styles or require confirmation | Required: damage/copy/remove configuration in synthetic workbooks and verify detection, repair, and the preserved-original-sheet-or-Gantt-Data visible sheet rule |
| R2.11 | Paste a two-to-four-column activity list into `tblGanttData` through a silent high-confidence path or the forced preview, then undo the batch | Core parser/date/classification tests; clipboard contract tests; AddIn command tests; ADR-0080 probe gate | Required: paste TSV/CSV/P6 text and inspect rows, classified types, Spacers, refresh and undo |
| R2.11a | Core paste parser: one quoted-field scanner for tab/comma/semicolon, column-wide trimming, profile/header/preamble, blank/footer/P6-WBS row kinds | Core unit tests | None |
| R2.11b | Core date normaliser (pinned 2029 pivot, wider patterns, time drop, serial/range guard), P6 `A` marker, activity/milestone classification, draft-only validation | Core tests; positive validator tests | None |
| R2.11c | Clipboard payload capability (`CF_UNICODETEXT`, validated CF_HTML) on the existing Win32 seam | Office contract tests | None |
| R2.11d | Step 0 bulk-insert probe, ADR-0080, `InsertMany`, read-back verification | probe evidence; Office contract/integration; architecture tests | Required: live probe matrix at N = 1/10/100/1,000 |
| R2.11e | Silent paste command, preview form, split button, status, selection and one refresh | AddIn tests; Office host gate | Required: paste with and without the preview |
| R2.11f | Identity-based undo session and batch-delete port | AddIn tests; live undo gate | Required: undo removes exactly the pasted rows; a second undo is a no-op |
| R2.11g | Evidence, `docs/STATUS.md`, `docs/REPO-MAP.md`, entity-guide note if table behaviour changed | `verify-quick`, `verify`, link checks | None |
| R2.11h | P6/format fixtures and the 1/10/100/1,000 performance probe | Core fixtures; probe evidence | None |
| R2.11i | Architecture-contract checks for scene-first, chart scoping, build traceability and ribbon wiring | architecture tests | None |

> **Phase 2 notes (revision 5):**
> - **R2.1a** pins the durable enum identity separately from persisted display labels; it adds no Type and no localisation.
> - **R2.2a** narrows adoption to pristine worksheets. A cell-empty sheet with non-cell artefacts is preserved and the create path is used.
> - **R2.4a/R2.4b** isolate date-system policy and preserve neutral Excel error/unsupported cell states; ADR-0006 keeps 1904 rejected.
> - **R2.5a/R2.6a** make the validator the deterministic normalizer and Notes a guarded, replaceable reporter.
> - **R2.7** must enumerate the complete first-release settings/style/metric catalogue from `docs/07-GANTT-ENTITY-GUIDE.md` before the first write. **R2.7b**, under ADR-0009, adds explicit named-style label/colour capabilities required by Custom Activity and R2.9.
> - **R2.7a** precedes R2.8 because R2.8's row commands are the first mutating commands after Initialise. COM-driven edits do not enter Excel's undo stack.
> - **R2.8** adds row insertion with catalogue defaults only. The delineator dialog, edit, delete, and ignored-field warnings are **R5.7**.
> - **R2.9** picks up the R2.5 deferrals: style-registry existence checks and the `Custom Activity` label/colour capability gates, now made representable by R2.7b.
> - **R2.10** picks up the R2.2 plot-anchor and R2.3 identity-repair deferrals. ADR-0010 moves it after R4.9; it remains mandatory and still requires its own approved safe-repair ADR before code.
> - **R2.11** is the paste capability. R2.11d cannot land the bulk insert before the Step 0 probe and ADR-0080 are approved; until then the silent path, preview, command and undo are not shipped.

Exit demonstration: initialise a blank workbook, enter representative data, use the full-name Type dropdown, validate it, and save/reopen it. Prove there is exactly one visible Gantt worksheet and one valid `_GanttCreatorConfig` worksheet with `xlSheetVeryHidden` visibility and no schedule data.

## Phase 3 — deterministic Core scene engine

Goal: generate the complete point-based drawing model with no Office process.

| ID | Reviewable commit outcome | Automated gate | Visual Studio / Office gate |
| --- | --- | --- | --- |
| R3.1 | Add point, size, rectangle, colour, and tolerance value objects | Boundary, equality, conversion, and invalid-number tests | None |
| R3.2 | Add immutable scene primitives, stable IDs, groups, and z-order | Serialization, ID, grouping, and deterministic-order tests | None |
| R3.3 | Add time-range validation and day-to-point mapping policy | Leap-day, boundary, monotonicity, and finish-policy tests | None |
| R3.4 | Add lane ordering, row height, and stack geometry | Property tests prove shuffled input produces the same geometry | None |
| R3.5 | Add plot frame, monthly/yearly header bands, and alternating time bands | Exact scene-geometry snapshots | None |
| R3.6 | Add span-event bar and label layout with clipping | Before, within, crossing, and after-range geometry tests | None |
| R3.7 | Add milestone marker and label layout | Same-date, boundary, size, and label-side tests | None |
| R3.8 | Add critical child interval overlay | Multiple disjoint, adjacent, and overlapping interval tests | None |
| R3.9 | Add multiple events on one lane using `StackIndex` | Two/three-event stack, gap, overflow, and collision tests | None |
| R3.10 | Add full-height delineator lines and labels | Plot-height, z-order, clipping, and duplicate-date tests | None |
| R3.11 | Add visible table/header scene primitives for editable export | Bounds, cell, grid, and text-style snapshots | None |
| R3.12 | Add scene invariant validator and representative 1,000-event benchmark | Zero invalid geometry and recorded benchmark under the Core budget | None |
| R3.13 | Add the mutation-testing harness for changed Core code (the R0.5 deferral) | A pinned mutation tool runs the Core suite through a new `scripts/verify.ps1` step with a Pester guard; the first full-Core run is archived as the baseline; the 80% changed-code threshold of `docs/04-TEST-STRATEGY.md` applies from the next Core change onward | None |
| R3.14 | Prove the scene model with a cross-renderer primitive-equivalence thin slice | A contract test walks one bar, one external label, and one milestone diamond through the built scene and asserts every field the entity-guide equivalence table requires of all four renderers; a missing field is a defect, not a renderer workaround. A gap that serialization alone cannot prove stops for a spike-plus-ADR under the scope-change protocol, with the spike kept outside production code | None |
| R3.15 | Make the scene's declared chart bounds the single source of truth | The scene's `ChartBounds` equals the `chart:background` primitive it contains, and a caller cannot supply a second, contradictory chart bounds; the now-unreachable `PlotOutsideChart` guard is deleted rather than left vacuous | None |
| R3.16 | State the per-entity equivalence **field** table in the entity guide | Every equivalence row names the scene primitive, its role-derived ID, its owner, and every field a renderer must read, transcribed from the landed model with no token change; a guard test fails if the guide and the test catalogue disagree | None |
| R3.17 | Make one header-label identifier convention | A year label names its parent by appending `:label` to the parent's ID, matching the period header and the row description label, and a convention test proves every `:label` text names a rectangle that exists | None |

> **Phase 3 notes (revision 5):**
> - **R3.1** is landed early: `PointD` already exists in Core with tests. The row completes the value-object set — size, rectangle, colour, tolerance — beside it; it must not re-implement or diverge from `PointD`.
> - **R3.3** picks up the plot-range policy groundwork deferred from R2.5 (decision U11). **R5.1** later adds the explicit range modes and the user-facing warnings.
> - **R3.11** header primitives follow the schema display names in `GanttTableSchema.Default`. `Duration` is not a schema v1 column; do not invent one. A derived `Duration` column requires a product-owner entity-guide amendment plus a schema ADR first.
> - **R3.12**'s artifact is the deterministic scene snapshot and the benchmark only. No PNG renderer exists until Phase 8, so the golden-PNG limitation (L4 in `docs/KNOWN-LIMITATIONS.md`) cannot close at this phase; its replacement gate is the first approved representative render (R8.4). Re-date L4 when `docs/KNOWN-LIMITATIONS.md` is next revised.

Exit demonstration: a command-line/test fixture produces a deterministic scene snapshot containing planned/actual overlaps, three events on one lane, critical segments, milestones, and two labelled delineators.

## Phase 4 — live native Excel renderer

Goal: render and refresh an owned set of Excel shapes beside the source data.

| ID | Reviewable commit outcome | Automated gate | Visual Studio / Office gate |
| --- | --- | --- | --- |
| R4.1 | Add narrow Excel application/workbook/worksheet/shape adapter interfaces | Architecture test keeps Core reference-clean; adapter contracts compile | None |
| R4.2 | Add application-state scope with restoration after success/failure | Fake-state tests cover every property and injected failure point | Required: force a live command failure and confirm Excel state is restored |
| R4.3 | Render basic rectangles/lines with explicit point geometry and ownership tags | Shape type, name, tag, and point-geometry contract tests | Required: inspect real Excel shape properties within the documented tolerance |
| R4.4 | Render text, font, alignment, and overflow policy | Text-frame, font, alignment, and overflow contract tests | Required: inspect representative labels at normal and clipped lengths |
| R4.5 | Render polygons/milestones and deterministic z-order | Shape count/type/order and milestone geometry tests | Required: inspect diamonds and overlaps in Excel, including same-date events |
| R4.6 | Map all scene styles including planned, actual, baseline, critical, and hatch patterns | Complete style-token-to-Office-property contract matrix | Required: compare all live styles against the approved visual specification |
| R4.7 | Add idempotent refresh and owned-shape reconciliation | Two refreshes produce identical owned IDs/counts/bounds | Required: refresh twice and confirm no duplicates, flicker defect, or selection corruption |
| R4.7A | Make `ParentId` authoritative and add engine-maintained `SiblingOrder`; assign identity on first meaningful entry; enforce the seven-child maximum; promote children on parent delete; reseed a cloned managed structure atomically | Hierarchy validator reports every broken, ambiguous, cyclic, or over-deep relationship (`GanttHierarchyLimitsTests`, `GanttRowValidatorTests`); paste and clone tests prove new identities and preserved relationships (`CloneReseedPlannerTests`); `IsSemanticallyEmptyRow` has one definition reused everywhere (`src/GanttCreator.Core/IsSemanticallyEmptyRow.cs`, `IsSemanticallyEmptyRowTests`) | Required: create a parent and seven children, refuse the eighth, collapse and expand, delete the parent and observe the children promoted |
| R4.7B | Introduce `EntityProjection` (`OwnLane`, `OverlayParent`, `StackOnParent`, `MilestoneOnParent`, `PlotGlobal`, structural) with a Core capability matrix, and separate `SourceRowVisible` from `RenderVisible` | Projection is resolved in Core before scene construction; a collapsed child renders with `SourceRowVisible = false`; Excel row-hidden is never mapped to `GanttEvent.Visible` | None |
| R4.7C | Classify every managed column; hide and lock the engine columns; add visible locked `Duration` and hidden `SiblingOrder`; add the `GanttRowHeightPt` token; advance the schema 4 → 5 in place with no migration (R4.7A advanced it 3 → 4 for `SiblingOrder`) | Column-classification contract; hidden/locked state is repaired if a user unhides it; config-integrity reports a version mismatch; `CriticalLinePt` absent, `CriticalFill` present | Required: confirm on a protected sheet that the engine columns and `Duration` reject edits while the authoring cells accept them, and that the version bump is detected |
| R4.7D | Derive live lane geometry from the measured worksheet row; normalise managed row heights to `GanttRowHeightPt`; **remove live lane auto-growth**; rebuild outline groups from `ParentId`; project children onto the parent lane | Every visible lane-owning row's lane Top/Height/Bottom equal its Excel row's; `LaneLayoutBuilder` no longer grows a lane; a projected child creates no lane; **human-reviewed golden regeneration** (`tests/GanttCreator.Core.Tests/Scene/GoldenSceneSnapshotTests.cs` over `tests/golden/scene/reference-scene.json`, in its own commit) | Required: expand and collapse a parent with children and confirm the lanes stay aligned with the visible rows in both states |
| R4.7E | Make Critical Interval a real projected child with independent dates and permitted styling; render it as a **filled rectangle** at half the predetermined `ActivityHeightPt`, **top-aligned with the top edge a full-height activity in its slot would have** (ADR-0034 D3, owner ruling 2026-10-02 — the one entity exempt from slot-centring) and derived from its **own** dates (owner ruling 2026-09-30 — it is **not** clipped to the parent, and its parent governs lane membership only); retire `CriticalLinePt` | `CriticalInterval` gains the `Fill` capability and the validator accepts it; the catalogue, validator and checklist change together; multiple intervals project onto one parent; the R3.16 field row is re-transcribed; the integration fixture carries a critical child | Required: style a critical child and read the fill back off the live host |
| R4.7F | Calculate `Duration` in Core from date-only semantics and write it back in one bulk pass | Inclusive span days correct for one-day and multi-day; milestones and delineators show the approved marker; structural rows blank; invalid dates produce no misleading value and a validation report | Required: edit dates and confirm `Duration` updates only on Refresh |
| R4.7G | Remove `Above`/`Below` from the enum, the capability sets, the planner's milestone order, the guide and the checklist; keep the delineator corners and splitter positions | The retained horizontal set resolves; the removed positions no longer parse; the ADR-0015 truncation and nothing-to-place outcomes still fire unchanged | Required: confirm a label placed to the right of a bar in Excel |
| R4.7H | Introduce first-class output size presets (A4, Presentation 16:9, Presentation 4:3) with a single plot-geometry authority | Text columns keep their measured widths; `PlotWidth = PresetWidth − TextPanelWidth − Margins`; title and time bands use the same composition geometry; insufficient remaining width **refuses** with an actionable error | Required: select each preset and confirm the plot reflows without resizing the text columns |
| R4.8 | Preserve unowned shapes/cells and active worksheet | Sentinel shape/cell and active-sheet adapter tests | Required: refresh with manual content present and prove it is unchanged |
| R4.8A | Add the production Refresh orchestrator and a testable `SceneBuildRequestFactory`; resolve plot bounds from preset, text-panel measurement, date range and scale; enforce the mutation-ownership boundary; make live-versus-export composition an explicit profile | `RefreshSheetCommand` stays thin and only checks availability, invokes the orchestrator, and presents the outcome; every validation, layout and scene step succeeds before any shape mutation; `LiveExcel` supplies no data panel | Required: exercise a full Refresh on a representative construction-delay workbook and record the host build |
| R4.9 | Wire Validate and Refresh Ribbon commands with guarded errors | Command, validation, and error-boundary tests | Required: exercise Validate/Refresh on valid and invalid workbooks |
| R4.10 | Profile 1,000-event refresh and remove only measured bottlenecks | Automated benchmark and no-regression threshold | Required: measure real Excel refresh on the reference machine and record Office build |
| R4.11 | Propagate label text colour through style resolution, the scene model, and the Office adapter, activating §17's inside/outside switch | Resolver, planner, scene, snapshot, mapper, and renderer tests; a non-delay control proves the switch is not widened | Required: read a label's font colour back off the live host on create and after an update |
| R4.7I | Anchor the **live** chart to the worksheet rather than the page ([ADR-0030](adr/0030-live-chart-vertical-anchoring.md)): the plot's top is the first body row's measured top and its height is the measured body height; the measured grid carries an absolute origin; one row is inserted above the table carrying the table title and year band; the header row carries the period band; no live title band | Every visible lane-owning row's lane Top/Height/Bottom equal its Excel row's **exactly**; the plot's bottom equals the last row's bottom; the size preset no longer bounds the live vertical extent; **human-reviewed golden regeneration** (`tests/GanttCreator.Core.Tests/Scene/GoldenSceneSnapshotTests.cs` over `tests/golden/scene/reference-scene.json`, in its own commit) | Required: refresh a representative schedule and confirm every bar sits in its own row, that the chart ends with the last row, and that a dragged row height is restored |

> **Phase 4 notes (revision 10):**
> - **R4.9** is the first-live-slice demonstration and the Phase 3 guide-upgrade gate. Blocking Refresh preserves the previous valid scene; normal worksheet/property edits never invoke rendering. **As of revision 10 it is also the gate that locks the Refresh sequence**, and every contract it depends on lands first: R4.7A-R4.7H and R4.8A all complete before it starts. R4.9 **integrates settled contracts and invents no architecture**; if it turns out to need a new contract, that is a stop condition, not a row to absorb.
> - **R4.7A → R4.7B → R4.7D are strictly sequential.** Identity feeds projection, and projection feeds measured geometry: a child must have a resolved render lane before lane geometry can be derived from the worksheet rather than from content. **R4.7C, R4.7F, R4.7G and R4.7H are independent of one another.** R4.7E needs R4.7B and R4.7C. **R4.8A needs all eight — R4.7A, R4.7B, R4.7C, R4.7D, R4.7E, R4.7F, R4.7G and R4.7H.** This text previously said "all seven", which under-counted the R4.7 rows by one and left a reader unable to tell which item had been dropped; **no item is excluded.** R4.8A composes a `SceneBuildRequest`, so it needs identity and hierarchy (A), projection (B), the classified schema (C), measured lane geometry and the outline groups (D), the critical-interval contract (E), derived `Duration` (F), the horizontal label set (G), and the single plot-geometry authority (H). Each of the eight is named because R4.8A assembles all of them and a reader implementing it must be able to check its own prerequisites against that list.
> - **Three rows require human-reviewed golden regenerations: R4.7B, R4.7D and R4.7I.** Each needs a stated reason and human review, and each ships **in its own dedicated commit**, per `AGENTS.md`'s golden policy; `4278a49`, `4c29675`, `806a632` and `b3af4d9` are the recorded examples. **R4.7I joins this list on 2026-10-02:** its own work item has always required a dedicated golden regeneration (lines 57, 74 and 127), and the ADR-0034 centring/top-alignment change it carries moved the snapshot in commit `b3af4d9`. This summary previously named only R4.7B and R4.7D, which under-counted the rows that regenerate the golden by one. R4.7E did not regenerate the golden *in the colour-capability change*: it adds a critical child to the **vertical integration fixture** rather than the canonical fixture, which is what lets the representation be pinned without another regeneration. **Corrected 2026-09-30:** the parenthetical here once read "the committed scene contains no critical overlay primitive", which was **false** — it contained one, and the geometry change in `017199f` resurrected a second that had been silently deleted for falling outside its parent, so `806a632` regenerated it. The no-regeneration claim now applies only to the later fill-contract commit.
> - **R4.7A owns hierarchy mechanics; R5.3 owns the user-facing UI for it.** The Add Child workflow, promote-on-delete and hierarchy repair land in R4.7A; R5.3 keeps the permitted child-Type selector and the delete/promote Ribbon surface over them. R5.4 (move up/down, expand/collapse) is retargeted at the outline groups R4.7D rebuilds.
> - From this phase onward, every Office evidence row records the host Windows/Office build, feeding the R10.1 matrix.

> **Phase 4 notes (revision 5):**
> - **R4.1** is landed early in part through the existing application/workbook/table/config/reporter ports. The row adds only missing narrow shape/render ports and must not duplicate them.
> - **R4.9** is the first-live-slice demonstration and the Phase 3 guide-upgrade gate. Blocking Refresh preserves the previous valid scene; normal worksheet/property edits never invoke rendering.
> - ADR-0010 moves **R2.10**, then **R3.13**, immediately after R4.9. **R4.10** follows them and profiles both 1,000-event scene/refresh and the existing 1,000-row Validate/report path.
> - From this phase onward, every Office evidence row records the host Windows/Office build, feeding the R10.1 matrix.

Exit demonstration: after R4.9, a valid workbook with the canonical construction-delay fixture renders a real owned Gantt beside `tblGanttData`; a blocking Refresh leaves it unchanged, and a second successful Refresh is idempotent. R2.10 and R3.13 then close their mandatory deferred gates before R4.10 performance evidence.

## Phase 5 — chart controls and construction-delay cases

Goal: complete the main authoring workflow and the screenshot-equivalent Ribbon controls.

| ID | Reviewable commit outcome | Automated gate | Visual Studio / Office gate |
| --- | --- | --- | --- |
| R5.1 | Add plot start/finish settings with automatic and explicit modes; a **mode-change warning** says what was wrong and what to do — an unparsable date is refused with an actionable message instead of a silent revert, and an inverted range (start after finish) is refused **before** the state is committed, so the workbook and the ribbon agree | Invalid, automatic, explicit, and boundary setting tests, plus the warning tests | Required: change both modes in Excel and confirm chart range and Ribbon state; type an invalid date and confirm the warning appears |
| R5.2 | Add the week scale (replacing year), the plot page margin, and the size-preset/width display | Geometry snapshots for every scale, margin, and preset choice; margin-clamp and reader-refusal tests | Required: inspect headers, bands, and page-width behaviour in Excel |
| R5.3 | Add parent/child commands and stable lane reassignment. **Add Child** inserts a new row as a child of the selected parent, and the **permitted child-Type selector** offers exactly the types the hierarchy catalogue permits for that parent | Sort, move, parent, child, and stable-ID contract tests. **Add Child** additionally: the planner refuses a parent that may not own children, a type that may not be a child, a parent at seven children, and a parent that is itself a child, each with a typed reason and a positive test; the dropdown and the planner accept the same types | Required: exercise parent/child commands and refresh the real worksheet |
| R5.4 | Add move-up/down commands, and **collapse/expand-all** display commands over the native Excel outline (the per-group `+`/`-` controls already work; the Ribbon surface acts on every relationship at once) | Deterministic ordering and visibility tests; the collapse plan, the guard-first refusal, and the row-scoped write | Required: exercise controls and confirm visible rows/shapes remain aligned |
| R5.5 | Add label visibility/position controls | Scene snapshots and Type-specific allowed-position tests for every option | Required: inspect label placement, clipping, and retained settings after coalesced refresh |
| R5.6 | Add style/theme settings using explicit local defaults; a **user style's own bar height is honoured**, and a style that names none inherits the height its entity kind carries (the chart-wide bar height stays code-owned); the **contrast warning is visible and non-blocking** — the write is applied and the dialog stays open to show it, and a pair the user did not change is **grandfathered** (no warning on open) | Style round-trip, validation, contrast-warning, and offline-dependency tests | Required: edit colours/heights/diamond size, compare Excel output with approved tokens, and confirm a low-contrast edit warns visibly without blocking the save |
| R5.6a | Create, **rename**, and delete approved user named-style presets with explicit label/colour capabilities, edited as **one style object with all of its properties** (fill colour and pattern, outline colour, width and line style, label colour and vocabulary, sizes). A rename is a **single operation**, not a delete plus a create, so the style keeps its identity and a row assigned to it keeps the assignment; the style's own key field stays read-only and the new key is typed into its own field | Unique-key, capability, built-in protection (case-insensitive, so it cannot be bypassed by the upper-cased key field), cancel-before-write, save/reopen, rename round-trip, Custom Activity consumption, and fill-pattern/stroke-dash round-trip tests | Required: create a custom style, assign it to Custom Activity, Refresh, and compare the live result |
| R5.6b | Add user-editable chart title and title-visibility settings, with the live title drawn as an **owned textbox in the reserved heading row** rather than a cell | Nonblank-title, exact-settings-write, cancel/no-mutation, save/reopen, and auto-refresh-on-success/cancel-no-refresh tests | Required: edit title, toggle visibility, save/reopen, and confirm the coalesced refresh updates the chart |
| R5.6c | Modernise the Theme settings dialog: every built-in style under **exactly one** family heading, both style tabs as **master–detail** views (the style list left, all of the selected style's properties right), and swatches that show the workbook's **current** colour rather than the code default | Grouping, geometry, and swatch tests: one heading per family and no duplicate, no control overflowing its group, no horizontal scroll bar, and the swatch matching the current colour | Required: open each tab and confirm the grouping, the layout, and the colours shown |
| R5.6d | Make the **chart chrome** (background, alternating band, minor and major grid, year band, period band) **persisted, editable settings**; give the **delineator** an editable line width and line type; make every chart border **one soft grey**; let a custom style's default label position be only one it permits; and let the workbook's metrics drive the sheet's row heights. The live data table's **own cell borders stay as Excel's table style** (owner ruling 2026-10-21) — the add-in writes no cell borders over the user's table | Setting round-trip, reader-refusal, delineator-line, border-token, label-position, and row-height tests, plus the scene and Office contract tests that prove the values reach the renderer | Required: edit a chrome colour, the delineator's line, and a border; Refresh; and compare the live result with the tokens |
| R5.6e | Draw the live chart's outer border on the **union of the chart and the measured visible data table**, so the title, the table and the plot read as one object | Scene and Office contract tests: the live frame's left rule is at the table's measured origin, the background is not, and the export compositions and the golden scene snapshot are unchanged | Required: Refresh a live sheet and confirm the border encloses the title, the table and the plot as one rectangle |
| R5.7 | Add Start-only delineator create/edit/delete workflow | Type/dialog creation, ignored-field warning, same-date, label, visibility, edit, delete, and auto-refresh commit tests | Required: create from dropdown and Add Vertical Line dialog; one coalesced refresh updates the chart |
| R5.8 | Add warnings panel/dialog for clipped, missing, and conflicting data | Deterministic grouping, severity, and message tests | Required: provoke each warning in Excel and confirm it does not mutate data |
| R5.9 | Complete Ribbon layout, icons, keytips, accessibility labels, and offline help | Ribbon XML/callback, resource, and offline-link contract tests | Required: keyboard, screen-reader label, high-contrast, and screenshot-layout review; **scope decision recorded (R5.9 Option B): entity guide §3 defines the Show Properties control and in-cell `StyleKey`/`LabelPosition` validation; implementation deferred to row `R5.9a`.** |
| R5.9a | Add the Show Properties control and in-cell `StyleKey`/`LabelPosition` validation defined by entity guide §3 | Ribbon XML/callback and column-visibility contract tests; validation positives; no-write pin | Required: toggle Show Properties and confirm the property columns hide/show without changing any cell value; a bad `StyleKey` is refused in-cell with the shared code |
| R5.9b | Make the structural ribbon controls selection-aware: disable Up at the top of its sibling run, Down at the bottom, Promote on a top-level or parent row, Demote when the row cannot be a child or no eligible parent exists above, and Remove outside the table body | Core `RowActionAvailability` rules with one positive test per refusal and a parity test against the promote/demote planners; `SelectionFacts.ActiveCellBodyIndex` contract tests; ribbon state pins for each gate | Required: select the top row, the bottom row, a parent, a child, a spacer, a header cell, and a multi-row range, and confirm each button's state matches the command's real precondition |
| R5.10 | Add single-expanded-entity selection and row fill/line/label overrides | Selection-context, capability, colour, label-position, inheritance, and persistence tests | Required: controls enable only for one expanded entity; edit rectangle/diamond fill and label position |
| R5.11 | Add coalesced automatic refresh and content-aware delta reconciliation for chart-affecting changes; retain explicit full Refresh | Full-table validation-before-mutation, trigger/non-trigger matrix, payload-delta/fallback, empty-initialise, error-recovery, and idempotence tests | Required: edit/reorder rows, dates/types/styles/theme, verify coalesced updates, invalid-input preservation, empty initialization, and full-refresh recovery |
| R5.12 | Select the Month period-label format (MM or MMM) from the Plot Time Scale ribbon | Ribbon XML/callback contract tests for the format dropdown; persist tests prove a user-chosen MM is stored and recalled and not clobbered by other settings; successful commits schedule refresh | Required: choose MM and confirm `01`-style month headers, then choose MMM and confirm `Jan`-style |
| R5.13 | Insert a row below a group child as a child of that group | Group-child join + regroup, top-level parent → first child, top-level leaf stays top-level, append stays top-level, and refused-positional-insert never reads/regroups tests | Required: insert below a group child, confirm the row joins the group and the native `-`/`+` controls reflect it without Refresh |
| R5.14 | Add a per-row date-label selector (Auto/Start/Finish; the delineator's cell names a label corner instead — third owner ruling 2026-10-14) in the Labels group | Date-label capability-matrix, exact-enum, and type-capability validation tests; scene snapshots; successful commit refresh and cancel/no-refresh tests | Required: set Auto/Start/Finish on a span and confirm labels update after coalesced refresh; set a delineator corner and confirm its date label moves |
| R5.15 | Prove feasibility of add-in-owned worksheet protection and record an ADR decision before any production adoption | Live Excel proof for editable/locked cells, table operations, add-in writes, reopen behavior, guard-first refusal, and preservation of user-owned protection | Required: prove supported operations and reopen behavior; retain current refusal policy unless proof and owner decision authorize an amendment; **decision recorded as ADR-0051 — retain the unprotected worksheet** |
| R5.16 | Show only a large Initialise sheet on an unconfigured workbook, consolidate the Data group into four split buttons plus Remove, and make insertion selection and location aware | Ribbon XML/state contract tests for three-mode visibility, the catalogue-partitioned menus, the Critical Interval data gate, and the append-to-end escape; inserter contract tests for candidate validation, nearest-parent attachment, and the typed refusal; R5.13 tests extended | Required: blank workbook shows only Get started and Diagnostics; Initialise swaps the full ribbon without a restart; each split-button default and item adds the right Type; the Critical Interval item is greyed with no eligible parent and enabled once an activity exists; a spacer added inside a group lands at the end of the table; every new control renders a glyph |
| R5.16a | Re-lay out the Gantt Creator tab: merge Ordering into Outline, merge Plot Area and Plot Time Scale into Chart, replace the four size presets with one dropdown, rename the placeholder group to Sheet, and give every control a distinct verified glyph. The Data group keeps its owner-tooled structure; only its labels (Repair, Elements) and icons change | Ribbon XML contract tests for the group list and order, the merged grids, the size dropdown items, the readout labels, the icon map, imageMso uniqueness, keytip uniqueness and label coverage; `scripts/check-ribbon-icons.ps1` verifies every id against the Office 2010 Icons Gallery and the `[MS-CUSTOMUI]` idMso table with its own positive test | Required: every control renders a glyph with no blank square and no duplicate, the Size dropdown shows and applies the stored preset, and the tab fits without a horizontally scrolled group |
| R5.16b | Gate the ribbon on the active sheet and restore the tab after a refresh: report whether the active worksheet owns the Gantt table, subscribe to worksheet activation, grey every table-scoped control on another sheet while keeping Initialise, Repair, Validate, Diagnostics and Open log reachable, and activate the Gantt Creator tab on sheet entry and after every completed refresh | Reader contract test for the active-sheet fact; adapter attach/detach/inert-subscription tests; state tests proving every non-exempt control greys on another sheet; `ActivateTab` tests proving one call per sheet entry and per completed refresh and none on selection change | Required: switch between the Gantt sheet, another sheet and a chart sheet and observe the greying; confirm a manual and a coalesced refresh put the Gantt Creator tab back after Excel shows Table Design, with no flicker loop |
| R5.17 | Rebuild a missing `tblGanttData` from the existing configuration when Fix runs in the Needs repair state, and never report a repair silently | Rebuild-trigger, one-sheet-target, typed-refusal, adoption-confirmation, and nothing-to-repair message tests (ADR-0057) | Required: delete the table, press Fix, confirm the table returns on the same sheet with its rows adopted, the Type rule applied, and the chart rendered; press Fix again and confirm it reports nothing to repair |
| R5.17a–d | With R5.17: repair a provable header/column structure, recreate a missing `_GanttCreatorConfig`, locate a renamed or colliding configuration by identity, and create a missing Gantt worksheet on confirmation — one pipeline, never a second helper or Gantt sheet | Core alignment/structure plans and the `ConfigSheetLocator` state machine with a positive test per state; Office enumeration contract tests; AddIn trigger, confirmation, and refresh-once tests | Required: delete the table only, clear one header cell, delete one column, delete the config sheet, rename the config sheet, and delete the Gantt sheet — each recovered by Fix with the correct spoken outcome and one refresh |
| R5.17e | Introduce the single-chart locator seam so a future multi-chart change is localised instead of spread across every adapter. **Slices 1-2 landed:** `GanttChartContract` owns the data-table identity comparison and the workbook contract owns the configuration-sheet and Gantt-label predicates; 34 inline comparisons in 20 adapters route through them keeping their existing strength, and `ChartLookupSingleAuthorityTests` is the guard. The `GanttChartRef`/`IGanttChartLocator` type and the fake two-chart locator wait for a second chart, because with one they are a dead abstraction | Predicate positives and negatives asserted against the contract constants (19 Core cases), the architecture guard with positive and negative controls, and the existing Office contract suite unchanged (1,359 tests) | Not applicable: no behaviour change and nothing new written to the workbook |
| R5.17f | Give the damage states with no repair owner an integrity finding: orphan or renamed owned shapes, a moved table origin, extra user columns, schedule data on the configuration sheet, a table on an unexpected sheet, and a copied Gantt sheet. **Slices 1-5 landed:** schedule data on the configuration worksheet is reported and refused, which is the arm that had a Refuse classification and no producer; a data table on a worksheet without the Gantt label is reported and refused, and the sheet-scoped anchor check no longer runs against a mislocated table; extra user columns beside the schema are reported and refused, and that scan stands down while a required column is missing so a rename keeps its R5.17a owner; a table off the contract origin is reported and refused through one `GanttSheetLayout` predicate; a shape named like an add-in shape whose ownership tag is missing or no longer matches is reported and refused, deleting nothing, with the repair matrix left to R9.4 so one state keeps one owner; the copied-sheet state is still owed and gated on the multi-chart ADR | Finding positives and healthy-workbook negatives; the orphan-shape report deletes nothing, and its repair matrix is R9.4's | Required: each damaged state is reported with the action that repairs it, and no user data is deleted without confirmation |
| R5.18 | Align the live Gantt's presentation with the owner's 2026-11-13 review, as `R5.18a`–`R5.18m`: a 1pt top-and-bottom inset on every row-anchored label box (`a`); horizontal frame rules that stretch with a column resize (`b`); a date format on every Start/Finish cell including empty ones (`c`); a table whose typography, alignment, borders and headings come from the chart's theme settings (`d`); a large Refresh beside a stacked Warnings/Lock cells/Lock chart (`e`); lock controls that name their state through two mutually exclusive padlock controls (`f`); split-button primaries that remember the last menu choice (`g`); a column visibility dropdown with ticked and blank items (`h`); child indentation by hierarchy depth (`i`); a current-calendar-year default so Initialise draws a chart (`j`); schema 23 with a spacer column as A, `Type` as B and the hidden columns after `Duration` (`k`); the Data panel label option removed with the Splitter defaulting to Plot centre (`l`); and a date-label choice of `Both`/`Start`/`Finish`/`None` whose default is `None` (`m`). **Landed: `a` and `m`, with one golden commit** | Bounds tests for the inset with a zero-inset control; capability matrix and validator positives for `Both`; host-size classifier positives and negatives; write-capture and no-write tests for every new presentation write; ribbon layout, visibility and label projection pins; depth-plan and rebuild-parity tests at the new origin | Required: an expand leaves no label behind, the frame follows a column resize, a typed date never shows as a serial, a theme change restyles the table, the two padlock states render, the dropdown ticks follow visibility, and an empty Initialise draws the current year |
| R5.18n | Close the four things the R5.18 batch handed forward rather than claiming: pin the data panel's width as the **sum** of its measured columns and the null-versus-empty `Events` guard pair, so the last two real `SceneBuilder` survivors die (D1, D2); record the live-host check that the ribbon actually paints the Lucide lock and tick glyphs, which no in-process test can observe (D3); name the forced-exit signal for what it measures -- the body bisect of 2026-11-18 showed an Excel shutdown race rather than an unreleased proxy chain, so D4 is closed on that finding, with the ceiling already retired because it measured suite size (D4); and keep the 780 s office deadline honest by measuring before any further raise (D5). Work item: `docs/work-items/R5.18n-deferred-close-out.md` | Scene tests for the panel rectangle and the two refusals; targeted Stryker runs over `SceneBuilder.cs` showing the named mutants killed; the office forced-exit signal measured and attributed per teardown; a STATUS row recording the manual ribbon pass | Required: the live pass in D3, because a ribbon render is not observable in-process, and `verify-office.ps1` for D4 |
| R5.19 | Make every ribbon glyph legible in every Office theme: replace all 21 `imageMso` ids on the Gantt Creator tab with Lucide geometry rasterised in a light and a dark palette at 16 and 32 px, generate the PNG pairs and a `RibbonGlyphCatalog.g.cs` from one script, serve them through a single `getImage` callback, resolve the palette from the observed `UI Theme` value with Windows-theme and high-contrast fallbacks, invalidate the ribbon when that value changes, and replace the `imageMso` gate with an asset gate. The four Size preset rows lose their glyph because `item` has no `getImage`; one glyph moves to `ddnSize`. Work item: `docs/work-items/R5.19-ribbon-icon-system.md` | Glyph-contract tests for full control and menu-row coverage, XML/catalogue agreement, slug uniqueness outside menu rows, and both palettes at the declared size; palette tests for each observed value `7`, `5`, `3`, `4` and `6`, an unknown value, an unreadable key and both high-contrast outcomes; `check-ribbon-glyphs.ps1` with its own negative self-test; no test may be dropped from the AddIn count | Required: every glyph paints in Colorful, White, Dark Gray and Black, a live theme change repaints the tab without restarting Excel, high contrast stays legible, no blank square appears, and menu row heights are unchanged |
| R5.20 | Let the owner switch the coalesced automatic refresh off and back on from a `toggleButton` inside the Refresh split button's menu, and persist the choice as `tblGanttSettings.AutoRefreshEnabled` (schema version 25) so reopening the file restores it. The scheduler suspends both edit- and command-driven passes while it is off and discards a pass already inside its debounce window; switching back on schedules nothing, and the explicit Refresh and the ADR-0058 activation reconcile are never suspended. Work item: `docs/work-items/R5.20-auto-refresh-toggle.md` | Switch suspend/resume and switch-plus-lock composition in the scheduler; the production constructor tracking the shared preference; off/on writes one key with the requested value; a refused write still applies the switch and is reported; the seed adopts the workbook's value and rejects a null map; pressed/label state; the Sheet group's splitButton shape, the `getLabel` rule and the gated-controls pin; 28 settings keys with the anchor moved to A100; schema 25 and the re-pinned catalogue hash | Required: the menu renders, the toggle paints its pressed state, off really stops a cell-edit render until Refresh chart, and the choice survives closing and reopening the workbook |
| R5.21 | Give the analyst a reference of their own: add the visible, user-authored `Activity ID` column directly after `Type`, keep the engine `Id` hidden and locked, offer the column in the ribbon's Show columns menu like the other visible columns, and carry its text into the live and exported data panels (schema version 26, ADR-0064). The plot anchor moves from column S to column T because it is derived from the column count, and the measured panel widens by the column so the plot narrows by the same width until the column is hidden. Visible columns take a 60-pixel (45pt) default width on Initialise and on a rebuilt sheet. The ribbon row id is `col` plus the display name with spaces removed (`colActivityID`), because RibbonX `id` is `ST_UniqueID` and rejected `colActivity ID` on the live host. Work item: `docs/work-items/R5.21-activity-id-column.md` | Schema order, required flag and `Authoring` classification; the toggleable set is the schema's visible order; the visibility round trip includes the new name; the reader maps the cell by header name and trims it; the validator carries it onto the event; the panel projection reproduces it and a blank stays null; the row scaffold leaves it blank; the ribbon XML rows equal `col` plus the spelled-contract ids, every id is space-free and the resolver round-trips; the layout title follows `Description` to D2; the visible-width pass writes 60pt for the visible set only and leaves a converged column alone; schema 26 and the re-pinned catalogue hash | Required: Initialise on a blank workbook writes the column, 60pt widths and the anchor naming column T; the ribbon loads with the `colActivityID` row and hides/re-shows it with the panel closing up; a typed value survives a Refresh and appears in the panel |
| R5.22 | Let the owner hide every user-visible table column and work with the chart alone: zero visible columns becomes a legal persisted state, and the ribbon's Columns control becomes a split button whose primary toggles all six columns (none hidden → hide all; any hidden → show all) while its menu keeps the per-column state rows. The live measurement, grid, frame, title and width readout accept a zero-column panel; the engine columns stay schema-owned; the export contract states that a hidden column is not exported and an all-hidden table exports the chart plot alone (ADR-0065). Work item: `docs/work-items/R5.22-zero-visible-columns.md` | Core `LastVisibleColumn` removal and the all/none toggle algebra; zero-column `PanelCellGrid` and a live `SceneBuilder` fact; the empty-list measurement and the `VisibleColumns` authority; the six-flag read-back and partial-apply rollback; the title fallback and the width-readout candidate set; the split-button XML, gating, callback and glyph facts; the persisted all-hidden repair and the Initialise alignment | Required: a live Excel 16.0 probe hid all six columns and read back zero widths with a readable origin and anchor; the Office gate must show the chart with a positive title, the hidden-cell selection restoring without error, the choice surviving Refresh, reopen and Repair, and the frozen-pane observation recorded |

| R5.23 | Heal the type-dependent cells when a row's `Type` changes, from one Core rule and on the change path: a style key is kept only when the new type can render it, `LabelPosition` is checked against the type's style-resolved set, a `DateLabelPosition` that crosses the which-date ↔ corner boundary is blanked (the shared `Auto`/`None` included), lane/stack/Finish are retained for a Delineator, and a `Custom Activity → Delineator` keeps its corners. The heal runs before the render decision, so it applies with the automatic refresh off or the chart unlocked. Work item: `docs/work-items/R5.23-type-change-transition.md` | The 17×17 ordered matrix through `EntityTypeTransition` with the validator's label and vocabulary codes; one fact per rule; the planner and validator style-usability facts; the scheduler heal-then-project fact; the ribbon out-of-set facts | Required: a live `Custom Activity → Delineator` with `AutoRefreshEnabled` off shows the four corners and the corner date-label vocabulary with no validation error before any explicit Refresh |
| R5.24 | Rewrite the contract tables in place when the live table already matches its shape, so no settings command deletes and re-creates a `ListObject` and perturbs the host's selection context: `WriteSettings` covers `tblGanttSettings`, and `WriteTheme` covers styles, metrics, settings and config. Anything off-shape, off-anchor or without the approved headers keeps the delete-and-recreate fallback, the settings Value column is formatted as Text before the body lands, and a refused in-place write rolls back from the pre-write snapshot. The settings-only commands lose their unconditional tab restore, and the refresh and selection-restoring commands keep theirs. The observable catalogue contract, including the exact approved key set, is unchanged (ADR-0007 D4a, ADR-0058 amendment 2026-11-28). Work item: `docs/work-items/R5.24-settings-in-place-write.md` | The in-place facts for the settings write and the theme write (no `ListObject.Delete`, no `AddTable`, the reader still reads), the header-shape, off-anchor and style-count fallbacks, the rollback fact through the body-write seam, the format-before-write ordering fact with a locale-sensitive date, and the two no-activate facts for the toggle and a column toggle | Required: on the live host with the chart locked and the automatic refresh off, changing Scale and Size must leave the Gantt Creator tab active, and the theme dialog's OK must restyle the chart without refocusing the tab |

| R5.25 | Let the owner show `Duration` as calendar days or working days: a `splitButton` in the Chart group whose menu holds two mutually exclusive mode toggles and a `Work day settings...` row, a modal form that edits the workbook's working week (default Mon–Fri) and a custom public/bank holiday list, and `Duration` text written as `n c/d` or `n w/d` (milestones and delineators keep `-`, splitters and spacers stay blank, and bar, lane and time-scale geometry are unchanged). The calendar is workbook-global (`WorkingDays`, `WorkingHolidays` in `tblGanttSettings`); the mode is per chart through `tblGanttChartSettings`, with the default chart writing the global row. Parsing is strict and refuses an unreadable calendar rather than silently defaulting to Mon–Fri. Schema 33 appends three keys so a version-32 workbook upgrades in place, both contract anchors stay unchanged, and the catalogue hash re-pins. Work item: `docs/work-items/R5.25-duration-working-days.md` | Working-day counting for the default week, a custom week, holidays, non-working endpoints, a zero-working-day span, a leap day and a year boundary; the inclusive-endpoint rule in both modes; parse positives for a bad mode token, a bad or empty day set, and a bad, duplicate, unsorted or over-cap holiday list; the suffixed text with an empty second plan; a stale bare number and a stale other-mode suffix both rewritten; a milestone keeps `-` and a splitter stays blank in both modes; the 32-key settings set, schema 33, the 32 → 33 additive plan, unchanged A104/A112 anchors and the re-pinned hash; the split-button shape, mutually exclusive toggles, the per-mode primary label and the gated-controls pin; the exported panel reproducing the cell text | Required: switch mode on a live chart and confirm the column and the editable copy read `n c/d` then `n w/d`; edit the working week and add a holiday and confirm the count changes with the chart geometry unchanged; reopen the workbook and confirm the calendar and the per-chart mode survive; confirm a second chart shares the calendar but keeps its own mode; with automatic refresh off confirm only the explicit Refresh applies it; review the form at 100, 150 and 200 % scaling and in high contrast |

| R5.26 | Reconcile the add-in's own worksheet protection when a workbook opens or a chart is entered: an activation-only typed event, a chart-entry trigger, one configuration read, one success-gated release → re-protect per chart, the toggles reset before the protect, no shape-lock sweep and no render, and a password or opt-out sheet never claimed. Work item: `docs/work-items/R5.26-open-time-protection-reconcile.md` | The contract facts in section 4 plus the existing arming, window, orchestrator, activation and architecture suites | Required: save → reopen → Add activity without Refresh on the chart sheet, on a non-chart open, in a two-chart workbook, on an opt-out workbook, on a password-protected sheet, and with a chart the user unlocked before saving |

| R5.27 | Condense the Gantt Creator tab from eleven groups to eight: fold the one-control Columns group into Data, merge Labels and Style into one Format group, move the Size rows into Chart, put Undo paste in the Paste split's menu, and give Copy editable a split whose menu carries Send to PowerPoint. Increment 3 then reverted the increment-2 date splits to the four siblings (label, edit box, icon-only picker, Auto), split Format into two columns with a theme split whose menu is the custom-style list (`sty1`..`sty20` plus `btnCustomStylesEdit`), made Size and Margin split buttons whose menus are flat preset rows (`spbSize`/`mnuSize`, `spbMargin`/`mnuMargin`; the primaries `btnSizeSetup`/`btnMarginSetup` name the current value and open the Page setup form), and retired the two edit boxes in favour of that form. Add disabled when SuperTips so a grey control explains itself. The shipped surface measures **100 command ids, 46 `onAction`, 2 `onChange`, 113 gate-map entries, 13 splits and 20 style rows; there is no gallery and no `ddnCustomStyle`/`lblCustomStyle`**. Work item: `docs/work-items/R5.27-ribbon-layout-reshape.md` | `RibbonLayoutContractTests` has thirteen facts: it pins the 100 command ids, the 46 `onAction` and 2 `onChange` name sets, the 113-entry id-to-`getEnabled` map for every command and all 13 split containers, the eight group ids, split shape, menu legality, box nesting, the date-row shape and the contiguous twenty-row style bank; three of those pins carry a mutation positive control (deleted id, both-sided rename, dropped gate); plus the updated structural pins in `GanttRibbonXmlTests`, `GanttRibbonChartTests`, `AddRowRibbonTests`, `RibbonStateGateTests` and `RibbonDropdownContractTests`, the preset-row and style-row arities in `RibbonCallbackSignatureTests`, and the glyph/icon gates | Required: the tab loads in a live Excel with 13 splits; both preset menus open on the current value and `Custom size...`/`Custom margin...` open the Page setup form with Custom preselected; the twenty style rows project the registry and hide past its count; the one-row dialog row opens the theme dialog; the stacked readouts render without growing the Chart group; the width/margin edit capability is now in the form; the eight groups' measured width and the Chart group's height at 1366/1920/2560 px are recorded (the absolute fit is a host measurement, never a modelled claim) |

| R5.28 | Refine the large ribbon faces and the Page setup form without changing any schema or scene behaviour: serve the theme glyph at its correct 32 px, promote Duplicate chart to a large Sheet-group button, drive the size split's face from the stored preset (four orientation glyphs plus `scaling` for Custom), disable the **whole** margin split while the size is Custom as D1 ruled, make the theme menu the live custom-style list (`sty1`..`sty20`, row 1 always visible on the chart arm and always reading `None`, rows 2-20 keyed on `CustomStyleOptions`, `getEnabled="GetCustomStyleRowEnabled"`, no gallery, no titled separator), remove `btnCustomStylesEdit` and its `sepThemeStyles` as a correction of an R5.27 increment-4 duplicate (D3, not a command retirement), and reshape the Page setup form as one grouped page (`Page size`, `Margins`) with Excel vocabulary, right-aligned labels, OK/Cancel/Esc, font scaling and no tabs, header/footer, sheet sections or preview (D4). Increment 7 (two-tone recolour and the generator manifest, D5) lands separately and last. The shipped surface after increments 1-6 measures **99 command ids, 46 `onAction`, 2 `onChange`, 112 gate-map entries, 13 splits, 20 style rows and 0 galleries**. Work item: `docs/work-items/R5.28-ribbon-icon-and-form-refinement.md` | `RibbonLayoutContractTests` re-pins the command set, the gate map (with `GetCustomStyleRowEnabled` on the 20 rows) and the menu shape; `GanttRibbonXmlTests` pins the 20-row bank and the ordered gates; `RibbonStateGateTests`/`RibbonStateSnapshotTests`/`GanttRibbonChartTests` pin the whole-split margin gate and the deleted arms; `CustomStyleRibbonTests` gains the zero-style `None` row, the visible-and-disabled row and the past-registry enablement positives; `RibbonGlyphAssetsTests` gains the size preset-to-asset fact (review P2-1); `PageSetupFormTests` covers the grouped page, the both-groups OK, font scaling and the `Error:` prefix; `check-ribbon-glyphs.ps1` restricts `GetSizeImage` to `btnSizeSetup` | Required: the tab loads in a live Excel, the margin split is wholly dead in custom size, the theme menu opens with zero and one style and shows the `None` row, each preset repaints the face, and the form renders at 100/150/200 % DPI in light, dark and high contrast with keyboard-only OK/Esc |

| R5.29 | Make the active custom style visible in the theme menu and redraw the ribbon ink neutral-first: the twenty `styN` rows become `toggleButton`s whose `getPressed="GetCustomStyleRowPressed"` marks the active row's style through the existing `GetCustomStyleSelectedIndex` projection (no row pressed for a non-style cell or a style past the twenty-row bank; `None` pressed for a blank, built-in or deleted key), and `OnCustomStyleRowPick` takes the toggle's `bool` argument and ignores it. Every glyph then draws a neutral mass (`#1F1F1F` light, `#F2F2F2` dark) with at most one declared accent from `{kroll-blue #14487F, sky-blue #4C9FC8, forest-green #215732, forest-green-lift #46B56A, punch #D95C52}`; the 14 system glyphs stay neutral and `refresh-chart`/`remove` are the only two solid-chromatic glyphs. Manifest v3 carries the role, a 0/1 `accentRoles`, `systemCategory`, the fourteen system reasons, a 3.0 `contrastFloor` and per-palette `surfaceBands`; ADR-0083 amends ADR-0063 D1. No command, gate, split, size or geometry moves. Work item: `docs/work-items/R5.29-ribbon-icon-colour-refinement.md` | The six pressed-state facts in `CustomStyleRibbonTests` (active style, unavailable selection, blank/built-in/missing key, past the bank, ignored toggle argument); the updated twenty-row bank pins in `RibbonLayoutContractTests` and `GanttRibbonXmlTests`; the `toggleButton` arity fact in `RibbonCallbackSignatureTests`; the manifest-v3 shape, role, accent-count, neutral-ramp, contrast, ink-separation and system-reason checks in `check-ribbon-glyphs.ps1`, each with a failing-input self-test; `gen-ribbon-glyphs.ps1 -Verify` at `114/114 byte-identical` | Required: the theme menu shows one check on the active style and none on a non-style cell, with 0, 1 and 20 styles; clicking the checked row keeps it checked after the invalidation; the five Office themes (Colorful, White, Light Gray, Dark Gray, Black) are sampled at the build under test and the ribbon command surface hex is recorded per theme; `refresh-chart` reads as one green and `remove` as one red in light and dark at 100/150/200 % DPI |

> **Phase 5 notes (revision 17):** inserts one row, `R5.27`, which re-groups the ribbon surface.
> Across its three increments it retires two command ids (`edtSizeWidthCm`, `edtMarginCm`) and the
> increment-2 date splits (`spbPlotStart`, `spbPlotFinish`), renames nothing, and adds the Page setup
> primaries, the flat preset rows and the twenty-row style bank; the shipped surface is **100 command
> ids with 46 `onAction`, 2 `onChange`, 113 gate-map entries, 13 splits and 20 style rows — no
> `gallery` element, no `ddnCustomStyle`/`lblCustomStyle`, no `lblSize`/`lblMargin` captions**. It
> changes no schema, no scene and no renderer. The truth-table edits are deleting the three retired
> group ids from `IsVisible`, adding `spbCopySend` to the existing `Ready + active Gantt sheet` arm,
> and arming the three new split containers and their primaries.
> Design record: `plans/RIBBON-LAYOUT-RESHAPE-PLAN.md` and its review.
> **Status (2026-12-08): implemented; the automated gates are green, and the live width and load
> observation are owed.** The plan's D2 stands: the 29% reduction is a model ratio, and the
> absolute fit is measured in the Office gate rather than claimed here.
>
> **Phase 5 notes (revision 16):** inserts one row, `R5.26`, which reconciles the add-in's own
> worksheet protection when a workbook opens or a chart is entered. It changes no schema and
> adds no worksheet: the `ProtectGanttSheet` marker, the per-chart arming memory and the one
> `_GanttCreatorConfig` sheet already exist. Only worksheet protection state changes, and no
> chart is rendered or scheduled at open.
>
> **Status (2026-12-06): implemented, and the live gate is green.** All implementation slices
> landed (phases 0-8), including the four live-host cases in
> `OpenTimeProtectionReconcileIntegrationTests`. The earlier red gate run is closed by three
> corrections: release success is observed from the sheet state, the TypeOptions validation write
> runs inside the release window, and the release supplies the 240-character namespaced sentinel
> instead of `Type.Missing` (ADR-0055 amendment), so a password-protected sheet refuses
> immediately rather than waiting in Excel's modal prompt. **Observed on 2026-12-06:**
> `verify-quick.ps1` **PASS in 256.0 s**; the focused live reopened-insert and password cases
> **PASS in 4 s each**; and `verify-office.ps1` **PASS**, 113/113 in 726.3 s with shard 0 exiting
> 0, all 111 discovered tests run, and the four R5.26 cases at 4.756 s, 4.511 s, 4.709 s and
> 4.491 s. The observed lines, findings and corrective changes are in
> `docs/work-items/R5.26-open-time-protection-reconcile.md`.

> **Phase 5 notes (revision 15):** inserts one row, `R5.25`, which makes the engine-owned
> `Duration` value displayable as calendar days (`n c/d`) or working days (`n w/d`) and adds a
> workbook-global working calendar (working week plus custom public/bank holidays) edited from a
> modal form behind the Chart group's new duration split button. It changes no geometry: bars,
> lanes, the time scale and the export bounds stay calendar-based, and only the `Duration` cell
> text changes. The row is a schema change — three appended `tblGanttSettings` keys take the
> version 32 → 33, which qualifies for the additive in-place repair (ADR-0073), moves the
> contract anchors are unchanged, and re-pins the
> catalogue hash. Owner decisions were recorded on 2026-12-02 and are transcribed in the work
> item: the calendar is workbook-global in `tblGanttSettings` on the VeryHidden configuration
> sheet, the display mode is per chart, the count is inclusive, a holiday on a non-working day is
> ignored, and a `0 w/d` span is legal but carries a non-blocking `DurationNoWorkingDays` warning
> that highlights the `Duration` cell and appears in the Warnings panel. Decision record:
> `docs/adr/0079-working-day-duration.md` (accepted 2026-12-02). **All implementation slices
> landed** (Core calendar and mode, schema 33, reader refusal, refresh warning, suffixed
> text, the Chart group's split button and the Work day settings form); the live Office host
> gate and the branch-final `verify.ps1` remain this row's open work.

> **Phase 5 notes (revision 14):** revises R5.11 from manual-only refresh to
> coalesced automatic refresh plus content-aware host-write deltas; adds
> proof-first R5.15 worksheet-protection feasibility; and makes settings/row
> command refresh behavior explicit. R5.11 requires full input validation and
> a complete desired scene before deltas; changed-row-only validation is not
> allowed. Owner direction on 2026-10-31 excludes R4.10 from this
> implementation: do not alter its benchmark flow or collect its measurements.
> Order: (1) R5.15
> protection feasibility/ADR, (2) R5.11 safe full-validation/delta foundation,
> (3) R5.8 non-modal current/last-rendered warning feedback, (4) successful-
> commit trigger integration across R5.1–R5.7/R5.10/R5.12–R5.14, (5) Office
> host exit evidence. Protection is not presumed: current ADR-0008/R2.7a
> refuses protected sheets, and moving engine/activity data to the VeryHidden
> sheet violates the product invariant. R5.6/R5.6a–e and other settings work
> follow the same commit rule; old “Refresh” acceptance wording means verify
> the rendered result, not require a manual refresh click.
>
> **Prior Phase 5 notes (revision 12):** inserts three rows, `R5.6c`, `R5.6d` and
> `R5.6e`, which extend R5.6's settings surface after the owner worked with it,
> and re-states two rows whose delivered scope grew.
> - **R5.6c** modernises the Theme settings dialog: every built-in style is
>   grouped under **exactly one** family heading (the two user-authored styles
>   are listed on the Custom styles tab, because a style-key type takes the
>   style the *user* wrote and its built-in fallback is only a placeholder),
>   both style tabs become **master–detail** views, and the colour swatches show
>   the workbook's **current** colour rather than the code default. A property
>   the renderer cannot honour is not offered: the hatch spacing and hatch line
>   width are not editable, because the host's patterned fill is a fixed-pitch
>   set with no member controlling either value.
> - **R5.6d** makes the **chart chrome** — background, alternating band, minor
>   and major grid, year band, period band — **persisted, editable settings**
>   whose defaults are the entity guide's own tokens (ADR-0045), gives the
>   **delineator** an editable line width and line type while every other
>   built-in style's dash, outline width and bar height stay code-owned, makes
>   every chart border **one soft grey** (ADR-0046), and lets a custom style's
>   default label position be only one it permits.
> - **R5.6e** draws the live chart's outer border on the **union of the chart
>   and the measured visible data table**, so the title, the table and the plot
>   read as one object (ADR-0048). Only the **border** uses the union: the
>   background still stops at the plot, because a background over the table
>   would paint the user's own cells. The export compositions and the golden
>   scene snapshot are unchanged.
> - **R5.6a**'s row now states the object-first editing the owner ruled for
>   (2026-10-19): one style object with all of its properties, not a bag of
>   option-kind rows. **R5.6b**'s row now states that the live title is an
>   **owned textbox in the reserved heading row** (ADR-0043) rather than a cell.
> - The live title's reserved-row placement and the frame's own top margin were
>   reconciled in ADR-0047: a frame whose top margin reached above the sheet is
>   shortened **at the top**, so its bottom edge stays where the geometry says.
>   The title-band reservation that caused the frame to end below the row it
>   belongs to was reverted.
> - No existing row is removed, renumbered, or re-scoped. This revision contains
>   **131** commit-sized work items, counted from the phase tables. The
>   revision-11 figure of **125** did not match the tables — they already held
>   **128** rows when it was written — so this figure is measured rather than
>   inherited, and the discrepancy is recorded here rather than silently
>   absorbed, exactly as revision 10 recorded revision 9's.

> **Phase 5 notes (revision 12):** inserts one row, `R5.16`, for the
> presentation and insertion contract recorded as ADR-0056. It changes no
> schema: the ribbon gains a `Get started` group and three-group visibility,
> the Data group becomes four large split buttons plus Remove, Add child is
> removed in favour of Demote, and the insert gains candidate validation, a
> nearest-parent rule for Critical Interval, and an append-to-end escape for
> rows that cannot be children. R5.13's group-join decision is retained.

> **Phase 5 notes (revision 11):** inserts one row, `R5.14`, which adds a
> per-row **date-label selector** to the ribbon's **Labels** group (the group
> R5.5's description-label dropdown owns). The selector writes a new
> engine-hidden `DateLabelPosition` cell — blank/`Auto` keeps the current
> behaviour (both date labels for a span, the start label for a milestone or
> delineator, none for a dateless type); `Start` and `Finish` restrict the row
> to one date label. This is **D5**, settled by the product owner 2026-10-14.
> The row advances the workbook schema version **14 → 15** because
> `tblGanttData` gains a column (ADR-0029 D6: no migration — a version-14
> workbook reports a mismatch and the remedy is Initialise, which materialises
> the column). The date-label capability is **derived** from the existing
> `EntityDateMode` catalogue metadata, so no catalogue row or stored hash
> changes. The selector is a second dropdown beside R5.5's, gated by the same
> single-row selection context R5.5 introduced. This revision contains 125
> commit-sized work items.

> **Phase 5 notes (revision 10):**
> - **R5.2** keeps the month/quarter/year **scale** selector. The **size-preset
> model** (A4, 16:9, 4:3) and the single plot-geometry authority move to R4.7H,
> because Refresh derives plot bounds from the preset and R4.8A needs that
> authority to exist before it can assemble a `SceneBuildRequest`. R5.2 consumes it.
> - **R5.3** is rescoped by R4.7A. Add Child, promote-on-delete, hierarchy repair
> and `SiblingOrder` are R4.7A's mechanics; R5.3 keeps the **permitted child-Type
> selector and the delete/promote Ribbon surface** over them, plus the
> capability matrix's user-facing side.
> - **R5.4** is retargeted at the Excel outline groups R4.7D rebuilds from
> `ParentId`, and at `SiblingOrder`-based ordering rather than raw row number, so
> a user sort cannot silently redefine the hierarchy.
> - **R5.5** is rescoped by R4.7G to the horizontal-only label set: `None`,
> `Auto`, `Left`, `Right`, and `Inside` (shown as Centre), plus the delineator
> corners. `Above`/`Below` are removed and must not appear as options.
> - **R5.10** operates on **row-based selection**: the user selects a worksheet
> row, the command resolves it to the hidden stable ID, and Row Styling styles
> only that entity. A collapsed parent gives group context for navigation and
> expand/collapse, but it is **not** a styleable group — Row Styling must never
> implicitly style children.
> - **R5.12** is rescoped from the automatic MMM→MM fit ladder (ADR-0039,
> superseded) to an explicit **format** dropdown in the Plot Time Scale group:
> the user chooses `MM` or `MMM` and the selected form is emitted verbatim.
> The ladder was rejected because a per-interval step makes the band
> non-uniform and is effectively unobservable live (a three-character month at
> the 8pt measuring seam is narrower than the 18pt `MinimumHeaderLabelWidthPt`
> suppression floor). `PeriodLabelFormat` is already a stored setting with a
> closed-set parser, so this needs no catalogue, schema, or format-enum change.
> ADR-0041 then makes period-label **visibility** measured-fit (show iff the
> interval is at least as wide as the label measures), so the shorter `MM` form
> survives on narrower intervals than `MMM`; the year band keeps the floor and a
> failed measurement falls back to it.

> **Phase 5 notes (revision 4):**
> - **R5.7** extends R2.8's add-delineator row command; it does not replace it. R2.8 is row insertion with defaults; R5.7 is the dialog, edit, delete, and ignored-field warnings.
> - **R5.8** extends R2.6's cell notes and counts-only summary; it covers scene-level warnings — clipping and the plot-range warnings deferred from R2.5 — and the deterministic warning list. It must not duplicate or re-surface R2.6's row-level notes.
> - **R5.6b** owns only the user-editable `ChartTitle`/`ShowTitle` settings surface approved by ADR-0014. It reuses R5.6's approved settings-dialog infrastructure where compatible, writes only those two settings, and schedules refresh only after successful settings commit; cancel/refusal does not render.
> - **R5.9** scope check: `docs/07-GANTT-ENTITY-GUIDE.md` defines a dropdown only for the `Type` column. The show/hide property-columns control and any in-cell validation for `StyleKey`/`LabelPosition` are undefined there; each needs a product-owner decision before this row can complete. Until then the Validate command is the only guard for those columns.

Exit demonstration: first Initialize produces one valid empty chart frame/title, and a repeat does not duplicate it. A user can select Types from the worksheet dropdown, edit one expanded entity's colour and label position, and add a Start-only delineator. Successful edits coalesce into automatic refreshes; selection/navigation and cancelled or refused edits do not render. Invalid input preserves the last valid chart with non-modal row/field feedback. Explicit Refresh performs a full validation/reconciliation pass. The host run confirms the representative delay visual with overlapping planned/actual/critical activity, multiple events on a lane, milestones, and labelled vertical lines.

## Phase 6 — editable composition and clipboard

Goal: copy the whole selected Gantt as one editable Office shape group.

| ID | Reviewable commit outcome | Automated gate | Visual Studio / Office gate |
| --- | --- | --- | --- |
| R6.7 | Run the copy-after-delete/delayed-rendering compatibility spike — first in this phase, ahead of the composition rows it de-risks | Spike records deterministic format/shape assertions and proposed ADR outcome | Required: test copy-after-cleanup on every supported Excel/PowerPoint build |
| R6.1 | Add export-selection and bounds model without creating shapes | Core tests for chart-only and table-plus-chart bounds | None |
| R6.2 | Compose table/header cells as native rectangle/text shapes | Shape count, bounds, cell text, style, and z-order contract tests | Required: inspect a real staged table composition in Excel |
| R6.3 | Compose complete chart scene at a staging origin | Contract proves group bounds equal scene bounds within tolerance | Required: stage beside real content and confirm no cell or view corruption |
| R6.4 | Group all temporary shapes and preserve stable child order | Contract test inspects group membership and deterministic child order | Required: group and ungroup in Excel; all expected children remain editable |
| R6.5 | Add staging lifecycle with cleanup after each injected failure point | Fault-injection tests leave zero temporary shapes | Required: force a mid-composition failure and inspect cleanup/state restoration |
| R6.6 | Copy the group and verify expected clipboard drawing formats | Windows clipboard-format contract test | Required: copy in Excel and inspect actual Office drawing clipboard formats |
| R6.8 | Wire one-click Copy Editable and concise success/failure feedback | Command, result, and failure-message tests | Required: one click, manual paste to Excel and PowerPoint, then edit/ungroup children |

> **Phase 6 note (revision 10):** the exported **data panel contains the visible parent/top-level rows after collapse**, while the exported **Gantt still contains every render-visible child shape and label** — Critical overlays, child activities and child milestones all render. Data-panel inclusion and Gantt-shape inclusion are separate decisions, and a child graphic is never excluded merely because its source row is hidden. R6.2 composes the collapsed panel; R6.3 composes the full scene. `LiveExcel` is a distinct profile that supplies **no** data panel at all, because the live sheet's real cells are already the panel — the live renderer must never cover worksheet cells with panel shapes.

> **Phase 6 note (revision 4):** **R6.7** now runs **first** in this phase. A spike that can produce an ADR never follows the work it validates; its ID is unchanged so existing references keep resolving.

Exit demonstration: a user clicks once, pastes into PowerPoint manually, ungroups or edits individual elements, and no staging shapes or extra worksheets remain.

## Phase 7 — direct PowerPoint transfer

Goal: one click places an editable shape group on the intended slide without saving or closing user work.

| ID | Reviewable commit outcome | Automated gate | Visual Studio / Office gate |
| --- | --- | --- | --- |
| R7.1 | Add PowerPoint application/presentation/slide adapters and ownership rules | Fake-adapter lifecycle and ownership tests | None |
| R7.2 | Resolve attach/start and active-slide cases with typed outcomes | Complete decision-matrix tests | Required: test existing/new PowerPoint and missing/active slide cases |
| R7.3 | Call `PasteSpecial(ppPasteShape)` and validate returned `ShapeRange` | Adapter tests reject null, empty, and zero-bound results | Required: real `ppPasteShape` integration test on each supported Office build |
| R7.4 | Fit/position pasted group within slide margins preserving ratio — **superseded by R7.8 (ADR-0082)** | Geometry tests for 4:3, 16:9, and custom slides | Required: inspect placement and editability on each slide size |
| R7.5 | Handle protected/no-slide/unsupported-format/COM-busy failures | Typed mapping, bounded retry, and cleanup tests | Required: reproduce safe supported failure cases without hanging or data loss |
| R7.6 | Wire Send to PowerPoint and retain user's presentation ownership | Command and application-ownership tests | Required: confirm no automatic save/close and no termination of existing PowerPoint |
| R7.7 | Repeat 25 transfers and inspect orphaned Office processes/proxies | Harness records counts, timings, and cleanup assertions | Required: run 25 real transfers and inspect processes, shapes, memory, and logs |
| R7.8 | Leave the pasted group at PowerPoint's paste origin and natural size — removes the R7.4 fit (ADR-0082) | Contract tests prove no box write follows the paste and the fit types are gone | Required: confirm natural size, editability, and z-order on 4:3, 16:9 and a custom slide |

Exit demonstration: one click transfers an editable group to the active slide, verifies it, leaves it at its natural size and paste origin, and never saves, closes, or terminates user-owned PowerPoint.

> **Phase 7 notes (21 November 2026 — plan revision, no row change).** The seven
> Phase-7 work items were revised in place against the Phase-7 review in
> [`plans/phase7-powerpoint-transfer-review.md`](../plans/phase7-powerpoint-transfer-review.md).
> **No row is added, removed, renumbered or re-scoped**, and the phase dependency order is
> unchanged. The decisions recorded are: (1) PowerPoint interop is **statically typed
> against the PowerPoint PIA**, not late-bound `dynamic`; `dynamic` and
> `Microsoft.CSharp` are removed from the production and test paths, with the package
> check in R7.1 Step 0; (2) the host probe is folded into **R7.1 Step 0** as one evidence
> commit, so no `R7.1a` row exists; (3) the transfer composes **`EditableExport`** and
> never switches to `SceneCompositionProfile.PowerPoint` silently; (4) the pre-flight
> refuses a resolved `ExportBounds.Bounds` that is not finite and strictly positive as
> `InvalidBounds`, and the transfer consumes `Bounds` without re-applying
> `PlacementDelta`; (5) `ExportGroup` is visible only in `Mode == Ready`, and Copy
> Editable / Send to PowerPoint enable only on the Gantt sheet with a readable table
> **and** a present configuration; (6) the 25-transfer soak is a `TransferSoak` category
> with its own measured gate, excluded from the routine 780 s `OfficeIntegration` run;
> (7) `PowerPointFixture` may only close/quit a PowerPoint it started and writes the
> shared owned-PID manifest. The Phase 6/7 matrix subset and the Phase-8 Tier-A upgrade
> remain Phase-7 exit obligations.

> **Phase 7 status (22 November 2026 — R7.4 complete).** R7.4 is closed: the pasted group is
> fitted and positioned once, preserving the export aspect ratio, and both Step-0 decisions are
> recorded. **D-R7.4 margin** — a uniform inset from the chart's own outer padding
> (`ChartPaddingPt.Uniform` of `ChartOuterPaddingPt`, 4 pt at scene scale) that **scales with the
> group**, so `SlideFit` computes
> `Scale = min(slideWidth / (groupWidth + 2·inset), slideHeight / (groupHeight + 2·inset))` and
> the slide margin is `inset × scale` on the binding axis. **Route** — (a), one absolute
> `Left`/`Top`/`Width`/`Height` write of the single placement onto the `msoGroup`; routes (b) and
> (c) preserve the aspect but do not position, and (c) needs `RelativeToOriginalSize = msoFalse`
> on a group. Evidence: `SlideFitTests` for 4:3, 16:9 and two custom aspects with every refusal
> positive; the nine-cell route probe; the Phase-3 `PowerPointSlideFitIntegrationTests` gate
> (read-back deltas 0 on every member, margin exactly `inset × scale`, a second apply refused
> `AlreadyApplied`, 81 editable shapes after ungroup, no added label overflow, zero residue);
> `verify-office.ps1` 99/99 in 19 m 46 s. **Open and deliberately not worked around:** the staged
> composition already overflows four of 81 text children (wrap off, no autosize, fixed font), and
> two remain at 4:3 after placement, so D5's absolute rule needs an owner decision — fix the
> header-label composition in a separate item or accept the residue. The gate asserts the
> placement-side rule until that ruling is recorded.
>
> **Phase 7 status amendment (5 December 2026 — R7.4 superseded by R7.8).** The owner
> removed the post-paste fit: [R7.8](work-items/R7.8-remove-post-paste-slide-fit.md) and
> [ADR-0082](adr/0082-remove-post-paste-slide-fit.md) withdraw R7.4's scale, margin and
> route (a). The transfer pastes, validates, and leaves the group at PowerPoint's paste
> origin and natural size; the placement port, stage, adapter write, mapper arm and fit
> tests are removed. D-R7.4 is superseded, not rewritten. The paste prerequisite (R7.3)
> and the cleanup policy (R7.5) stand. The new live gate is natural size, editability and
> z-order on 4:3, 16:9 and a custom slide.

## Phase 8 — 300-DPI PNG export

Goal: export an exact-size PNG from the scene without depending on the Excel clipboard.

| ID | Reviewable commit outcome | Automated gate | Visual Studio / Office gate |
| --- | --- | --- | --- |
| R8.1 | Add width/unit parsing, aspect calculation, rounding, and safety limits — **re-scoped by revision 13** to the chart-size points conversion | Table-driven rounding, aspect, and extreme-size tests at the chart's own size (`tests/GanttCreator.Raster.Tests/ExportSizeTests.cs`; the cm/in/px grammar is withdrawn — see revision-13 note) | None |
| R8.2 | Add SkiaSharp renderer for rectangles, lines, polygons, clipping, and z-order | Primitive pixel/golden tests and deterministic rerender comparison | None |
| R8.2a | Decide pinned-font provisioning for raster text and golden images (ADR) | The ADR records installed-versus-bundled-versus-fallback with licence evidence; a font-presence probe reports the exact resolved font on the reference machine; the golden-image policy states what a missing pinned font does — a clear error or approved fallback, never a silent substitution | None |
| R8.3 | Add deterministic text and hatch/pattern rendering | Pinned-font golden, clipping, and pattern tests | None |
| R8.4 | Render the complete representative Gantt at several widths | Exact dimensions and visual-diff tests at approved widths | None |
| R8.5 | Add PNG `pHYs` 300-DPI metadata writer | Chunk order, CRC, unit, and 11811-pixels-per-metre tests | None |
| R8.6 | Add atomic file writer and post-write validator | Corrupt, locked, invalid, and partial-file failure tests | None |
| R8.7 | Add width/unit Ribbon controls and calculated-height preview — **withdrawn by revision 13**; the PNG uses the chart's own size | The controls, session state, preview, and their tests are removed in the revision; the Export group keeps only the export action with its target toggle | None (the cm/in/px exercise is superseded by R8.8's revised exit demonstration) |
| R8.8 | Wire Export PNG at the chart's own size with clipboard-first delivery and exact scene crop | Command plus independent dimensions, density, crop, and aspect tests; clipboard-format and folder-memory tests; the three font-fallback arms | Required: from a freshly opened workbook, export to clipboard and to file with no manual refresh, then inspect the image, the target flow, and the remembered folder |
| R8.9 | Add a **custom width** in centimetres: the width is the whole composition width (data table plus plot), page presets and the margin maths are ignored while Custom is active, and every export reproduces the live composition at its own size (ADR-0072) | CustomSizeCm band and clamp, width-budget geometry, factory width-only resolution, ribbon/state/persistence facts, live width and height readouts | Required: select Custom, type a width, refresh, and verify the plot takes the width, the table does not move, and PNG / Copy Editable / PowerPoint reproduce the composition |
| R8.9a | Make a one-step, settings-only schema bump repair in place: add `SizeWidthCm`/`SizeHeightCm` (schema 29), detect the exact-prefix append, append defaults, preserve metrics/styles/settings/workbook ID, and name Repair rather than Initialise (ADR-0073) | Core planner refusals, checker additive finding, narrow-writer preservation and idempotence, repairer routing, and the updated mismatch-message test | Required: open a version-28 workbook and confirm it upgrades without Initialise and with the user metric edits intact |
| R8.9b | Add the Custom width ribbon surface and the live readouts: width box, margin gate, current-width prefill, workable-minimum clamp, measured `SizeHeightCm` mirror, and centimetres-only readouts for presets and Custom; the withdrawn custom height and export canvas are removed (ADR-0072) | CustomSizeCm and clamp facts, factory width-only facts, ribbon XML/state/persistence facts, prefill and workable-minimum facts, height-mirror and readout facts | Required: select Custom from a 16:9 chart, type a narrow width, refresh, and verify the clamp, the live readouts for a preset and for Custom, and that no point value appears |

> **Phase 8 closed by owner ruling (2026-12-09).** The owner verified the
> copy-to-file remembered export folder and confirmed it works as intended.
> The R8.6 unwritable-path case was **not separately evidenced** and is
> closed by the same owner ruling — an owner closure, not a recorded test
> result; no live test is claimed here. The exit demonstration below
> remains the phase's contract, and its remembered-folder half is
> owner-verified.

> **Phase 8 notes (revision 13) — owner ruling 2026-11-23.** The PNG export is
> revised to the chart's own contract: the image uses the chart's pre-existing
> fonts and its own page size/width (the export composition's bounds at 300 DPI),
> so the separate width box, unit dropdown, preset dropdown, and calculated-height
> preview (R8.7) are withdrawn and removed with their session state, width grammar,
> and the per-refresh aspect machinery. The image is copied to the clipboard by
> default; the Export PNG split button's menu toggles the main action to a verified
> file write whose dialog defaults to the workbook's folder and remembers the user's
> folder choice (settings keys `PngExportTarget`/`LastPngExportFolder`, schema 28,
> ADR-0007 D3 amendment). The command identifies font compatibility through the
> pinned resolver and falls back to the pinned-font raster render with a reported
> substitution (ADR-0070 D3 amendment) — never a silent swap and never a
> whole-export refusal. The button is no longer gated on a prior refresh; the command
> runs the explicit-refresh pipeline itself only when the workbook has not rendered
> since it was opened. R8.1's cm/in/px grammar is withdrawn with the width input;
> `ExportSize` is re-scoped to the points-to-pixels conversion at 300 DPI, keeping its
> rounding and safety limits, so the R8.4 goldens reproduce their recorded pixel
> dimensions without regeneration.

> **Phase 8 notes (revision 12):** a named style now carries an **outline dash
> pattern** (ADR-0044), so the raster renderer must honour it: the PNG is
> rendered from the scene rather than pasted from Excel, and a renderer that
> dropped the dash would silently produce an export that does not match the
> chart. The obligation belongs to **R8.2/R8.3** alongside the hatch, which is
> the same kind of style-driven fill/line property. The chart chrome colours
> (ADR-0045) and the live frame that encloses the visible table (ADR-0048)
> add **no** export obligation: the chrome colours are already scene values,
> and the export composition draws its own panel and its own frame, exactly as
> it did before ADR-0048.

> **Phase 8 notes (revision 10):** **R8.7** consumes the size-preset contract R4.7H owns rather than defining its own widths, and R8.1's `ExportSize` aspect calculation continues to govern the PNG's height. Raster remains an exporter of the scene as built: because the critical interval is a **filled rectangle** in the scene (ADR-0027), the raster renderer draws a filled rectangle with no critical-specific reinterpretation, exactly as Excel does.

> **Phase 8 notes (revision 4):**
> - **R8.1** is landed early: `ExportSize` — added as the R0.5 sample and later hardened with `MaxTotalPixels` — implements width/unit parsing, aspect calculation, rounding, and safety limits, with `tests/GanttCreator.Raster.Tests/ExportSizeTests.cs`. The row verifies only the residual, the R8.7 preview value that will feed `ExportSize`, and links its acceptance criteria to the existing tests.
> - **R8.2a** precedes R8.3 because deterministic text rendering and every later golden image depend on the font decision.
> - Phase 8 consumes only the Phase 3 scene and the Raster project; it is independent of Phases 6 and 7. Executing it directly after Phase 4 requires one ADR recording the order change under the scope-change protocol — an order change, not a design change.

Exit demonstration: from a freshly opened workbook with no manual refresh, export the chart at its own size to the clipboard and then to a file, and independently verify the exact pixel dimensions, aspect ratio, 300-DPI metadata, and absence of surrounding whitespace; confirm the split-button target toggle, the remembered export folder, and the reported font-fallback substitution.

## Phase 9 — resilience, accessibility, and migration support

Goal: make normal failures safe and the transition from the macro tool understandable.

| ID | Reviewable commit outcome | Automated gate | Visual Studio / Office gate |
| --- | --- | --- | --- |
| R9.0 | Upgrade all 16 Phase 9/10 work items to Tier A and resolve every deferred mechanism: R9.1 host-yield/cancellation contract, R9.6 document home, R10.1 matrix home and Phase 9 prerequisite owner, R10.2 determinism harness, R10.3 signing tool, R10.4 install mechanism, R10.7 SBOM tool | Every R9.1–R9.8/R10.1–R10.8 guide names exact files, types, seams, tests, and evidence commands; no "upgrade at Phase 8/9 exit" text remains; the R10.1 matrix approver is recorded; **status 2026-12-09: gate CLOSED by owner ruling — all 16 guides Tier A (OD1–OD5); Phase 8 closed; Phase 9 may start and Phase 10 is unblocked** | None (documentation and design verification; no host behaviour changes) |
| R9.1 | Add cancellation/deadline model for long non-COM rendering operations | Cancellation/deadline tests leave no partial output | Required: cancel through Excel UI and confirm host remains responsive |
| R9.2 | Add structured local diagnostics and log rotation/redaction | Privacy, redaction, rotation, and operation-ID tests | Required: provoke a live error and inspect the user message and local log |
| R9.3 | Add corrupted-settings recovery without losing worksheet data | Missing/corrupt/version-mismatch recovery contract tests | Required: open a corrupted synthetic workbook and confirm data remains intact |
| R9.4 | Add duplicate/orphan shape ownership repair and report-only detection for missing or mismatched ownership tags | Repair is idempotent, touches only provably owned shapes, and preserves unowned sentinels; missing or mismatched tags are reported with zero mutations | Required: damage owned shapes manually, run repair, and inspect the worksheet |
| R9.5 | Add keyboard, high-contrast, and screen-reader labels to Ribbon/errors | Resource and accessibility metadata tests | Required: keyboard, high-contrast, and screen-reader review in Excel |
| R9.6 | **Deprecated 2026-12-11 — legacy mapping is no longer required (owner ruling).** Historical outcome: document manual recreation/mapping from legacy workbook columns | Documentation checks and synthetic mapping example validation (artefacts retained; no new work required) | Deprecated: no Office gate required |
| R9.7 | Add crash-recovery test matrix for each export stage | Complete fault-injection suite passes with cleanup assertions | Required: repeat host-specific failure points and inspect workbook/Office state |
| R9.8 | Complete offline operation audit | Static dependency/network-call audit and package inspection | Required: disconnected-machine Excel, clipboard, PowerPoint, and PNG acceptance run |

> **Phase 9 notes (revision 18):**
> - **R9.0 is the pre-Phase-9 gate.** It upgrades every Phase 9/10 guide to Tier A against landed Phase 8 code and resolves the deferred mechanisms before R9.1 starts. The R10.1 supported Office matrix is a **Phase 9 prerequisite**, not a Phase 10 discovery; R9.0 records its home and owner. If the owner cannot be named, R9.0 records an OPEN DECISION and Phase 9 does not start.
> - **R9.8 no longer owns the Phase-10 guide upgrade.** R9.0 does. R9.8 keeps the offline audit, the standing network-API guard, and the disconnected-machine acceptance run.
> - **R9.4 consumes the existing `OwnedShapeWithoutValidTag` → `Refuse` classification** (`src/GanttCreator.Core/ConfigIntegrity/ConfigIntegrity.cs:254`). Missing or mismatched tags are detected and reported, never repaired; repair is limited to provably owned duplicates and orphaned tags.
> - **Status (revision 20, 2026-12-09):** the Phase 9 half is upgraded against landed code and the gate is closed. R9.1–R9.8 are all Tier A; R9.5 records **OD3 option (a)** — the RibbonX-only resource rule stands and the three `CommandBoundary.Dialog.cs` constants are intentional. R9.4 is rewritten under Option C with the ADR-0019/ADR-0011 amendments. **Phase 8 is closed by owner ruling 2026-12-09**: the owner verified the remembered export folder, and the R8.6 unwritable-path case was not separately evidenced and is closed by the same ruling.
>
> - **R9.6 is deprecated (owner ruling 2026-12-11).** Legacy mapping is no longer required: the live walkthrough and the definition-of-done rows are waived, no further work is required, and the guide, fixture and document tests are retained pending a separate removal decision. R9.6 is excluded from the Phase 9 exit; the exit demonstration is unchanged and does not depend on it.
>
> - **Phase 9 is closed by owner ruling 2026-12-11.** The owner ruled to accept the remaining R9 items and move to completing the R10 items. R9.6 was deprecated earlier the same day (`58bb9bdc`). The three remaining human-judgement rows are accepted without the human observation — a waiver, not evidence: R9.5 Observations 2–7 (keyboard traversal, confirmation-dialog, screen-reader and high-contrast rows; Observation 1's environment rows were measured in `e7f9409f`), R9.8's disconnected-machine acceptance run, and R9.1's live cancel (the owner observed the progress window load but it closed before interaction). Each evidence file carries a dated acceptance note at its top and its recorded `Not recorded` text is kept intact. No observation is claimed for any waived row.
>
> **Prior Phase 9 notes (revision 4):**
> - **R9.2** is landed early in part: `RollingLog`, `Redactor`, and `IRollingLog` shipped in R0.8 with privacy tests. The row adds structured diagnostics for real command flows and verifies redaction against them; it does not re-create the abstractions.
> - **R9.3** consumes the R2.10 integrity/safe-repair workflow. It verifies end-to-end recovery from synthetic damage and must not re-specify the repair policy.

Exit demonstration: forced failures at worksheet, clipboard, PowerPoint, and file stages leave the workbook usable, Office state restored, temporary artifacts removed, and diagnostics actionable.

**Phase 9 exit — satisfied by owner ruling 2026-12-11, not by fabricated evidence.** The exit demonstration above is accepted as satisfied by that ruling together with the recorded agent-side and live evidence for R9.2, R9.3, R9.4 and R9.7 and the waived rows noted above (R9.1 live cancel, R9.5 Observations 2–7, R9.8 disconnected-machine run; R9.6 deprecated). No waived observation is claimed as performed.

## Phase 10 — packaging and release-candidate checkpoint

Goal: produce a signed, installable, reversible release candidate supported by evidence; the final release is R11.4 after Phase 11.

> **Sequencing (revision 18).** **R10.1 runs first**, before R9.7 and R10.5: both consume the supported/evidence matrix, so defining it after them inverts the dependency. The matrix home and the Phase 9 prerequisite owner are fixed by R9.0, and OD1 records the approver. **R10.7 precedes R10.5**, because R10.5's gate list names the SBOM and security evidence R10.7 produces. **Phase 11 follows this phase and changes production/schema**, so R10.8 tags only a **release candidate**; the final tag and final evidence manifest are **R11.4**, after Phase 11 lands and its gates re-run.

| ID | Reviewable commit outcome | Automated gate | Visual Studio / Office gate |
| --- | --- | --- | --- |
| R10.1 | Define supported Office/Windows matrix and reference test machines — matrix home and Phase 9 prerequisite owner fixed by R9.0 at [`docs/SUPPORTED-OFFICE-MATRIX.md`](SUPPORTED-OFFICE-MATRIX.md); a machine with no recorded run stays unsupported | Matrix/schema validation and explicit unsupported-case list | Required: record actual Windows/Office versions, channels, bitness, and machine roles |
| R10.2 | Add deterministic Release packaging, SHA-256 checksum manifest, and release version identity | Two clean Release builds compared per artifact; every binary variance explained; checksum manifest produced; packaged version matches the release semver | Required: load the packaged XLL rather than a developer output |
| R10.3 | Add code-signing hook with secret-free local/CI configuration | Build works without secrets; controlled signing verification checks chain/timestamp | Required: Excel loads the signed candidate under production-like Trust Center policy |
| R10.4 | Add install, update, rollback, and uninstall instructions | Installer/package smoke automation where practical | Required: clean-VM install, update, rollback, and uninstall rehearsal |
| R10.7 | Freeze dependency versions, third-party notices, and SBOM; enforce the vulnerability scan and SHA-pinned CI actions | Locked restore, `scan-vulnerable-packages.ps1 -FailOnVulnerability` with a positive, SBOM validation, notices review, package-inventory cross-check, and SHA-pinned action check | Required: confirm packaged native/runtime files match the approved inventory |
| R10.5 | Run complete automated, Office integration, visual, performance, and offline suite | All CI, coverage, mutation, golden, security, and package gates pass; the signed evidence manifest references every R10.1 matrix row and the R10.2 checksums | Required: complete supported Office matrix with signed evidence manifest |
| R10.6 | Run exploratory user workflow from blank workbook to PowerPoint/PNG | Record issues and link every fix/defer decision; the Phase 10 exit demonstration is executed from the recorded procedure | Required: human end-to-end authoring, editable transfer, and PNG review |
| R10.8 | Tag the **release candidate** only after human go/no-go review; the final release tag and final evidence manifest are R11.4 after Phase 11 | Verify commit, version, checksums, evidence links, and clean tree; record that Phase 11 rebaselines the candidate | Required: human accepts all gates and known limitations before tagging the candidate |

> **Phase 10 note (revision 20, 2026-12-09):** **The gate is closed and Phase 10 is unblocked.** All eight rows are **Tier A**: R10.1 under **OD1** (`release-owner` = Gekko; `clean-win11` stays `untested` as an owner-accepted limitation), R10.3 under **OD2** (self-signed certificate for the hook and internal testing; the public certificate is deferred), R10.4 under **OD4 option (c)** (both registration routes, route (a) the user-opened stable `current\...xll` as the default, route (b) gated on a named Microsoft primary source), and R10.7 under **OD5 option (a)** (offline structural validator, no full schema validator). The R10.1 matrix home is [`docs/SUPPORTED-OFFICE-MATRIX.md`](SUPPORTED-OFFICE-MATRIX.md) and its approver is recorded. **Release blockers, separate from this gate:** the **public code-signing certificate is deferred** (D-G5; R10.3 proves the hook and internal testing only, and no public Trust Center pass is claimed), and **no clean Windows 11 target machine exists** (owner-accepted; the `clean-win11` row is `untested` and R10.5 records the gap). R9.4's future missing-tag repair policy remains a future ADR question, not a blocker. R10.5 still follows R10.7. **Phase 10 implementation is unblocked by R9.0. The Phase 10 exit demonstration requires a clean supported machine; the owner ruling of 2026-12-09 retains that requirement. R10.6/R10.8 exit and the release remain blocked until one is available.** **Superseded in part 2026-12-13:** a clean Windows 11 host now exists and `clean-win11` is `supported` (commit `b3195347`); the remaining gate is the clean-PC exit demonstration owed, not machine availability.
>
> **Owner Phase 10 confirmations and waivers (2026-12-18):** the release owner confirmed R10.1 clean-win11 About Excel `Version 2611 Build 16.0.20625.20232` (Channel remains `Not recorded`, no Licence ID recorded), R10.2 installed AppData payload is just `.xll` and `.dll` (consistent with the unchanged two-file R10.7 approved inventory), R10.3 the self-signed signed candidate works (**self-signed hook evidence only**; public Trust Center gate D-G5/L22 remains open/blocked and is not waived), and R10.7 the install sequence works on a clean machine (inventory confirmation recorded; PowerPoint PIA licence terms remain unrecorded/open). R10.5 is marked **deferred and accepted in principle** as owner-accepted limitation L31, with actual gate statuses unchanged and no deferred gate marked passed (`G-SIGN` not green; `G-OFFICE`/`G-FONT` not run; no collector/`evidence.json`/`evidence.cat`). The remaining R10.6/R10.8 exploratory/exit-demonstration/candidate requirements are **waived/accepted closed** ("R10.6/R10.8 - not required, proven it works. move on") as a waiver, not evidence: no unobserved replay is claimed executed and no candidate tag is created; R11.4 remains the final release row. Historical "clean-PC exit demonstration owed" markers remain dated pre-waiver history.

Exit demonstration: a non-developer installs the packaged release candidate on a clean supported machine, builds a Gantt, transfers editable shapes to PowerPoint, exports a verified 300-DPI PNG, and uninstalls without residual configuration. This is the **candidate checkpoint**; R11.4 repeats the final release evidence on the post-Phase-11 tree.

## Phase 11 — core code-health remediation

| ID | Reviewable commit outcome | Automated gate | Visual Studio / Office gate |
| --- | --- | --- | --- |
| R11.1 | Close the eight ranked `GanttCreator.Core` review findings with behaviour-preserving refactors, plus the owner-ruled `#RRGGBBAA` acceptance for per-row colour overrides | `GanttCreator.Core.Tests` green; no golden baseline change | Not required: Core only, no COM path or rendered-pixel change |
| R11.2 | Chart framing cleanup: splitter is a fill only, the plot grid and its three controls are retired (schema 30), the plot's four sides are unconditional, one rule at the table/chart seam, and each header edge has one owner | Core, Office contract, AddIn, Architecture and Raster suites green; scene golden regenerated with a printed delta; schema-30 repair path covered | Required: inspect a live chart and an editable copy for the splitter band, the plot's four sides, the single seam, the header edges and the band contrast |
| R11.3 | More than one visible Gantt chart sheet served by one shared `_GanttCreatorConfig` (ADR-0078): a sheet-scoped `GanttCreator.ChartId`, a `tblGanttData_N` scheme, one `IGanttChartLocator` every adapter resolves through, per-chart settings overrides (schema 32), chart-keyed session state, and a ribbon Duplicate sheet command that copies and normalises the active chart | Core, Office contract, AddIn and Architecture suites green; schema-32 additive path covered; the architecture guard fails on any direct table walk or label comparison outside the locator and contracts | Required: duplicate a live chart, edit the two charts independently, delete the copy and confirm the orphan finding, and copy a chart with Excel's own Move or Copy and confirm Fix repairs the duplicate identity |
| R11.3a–e | Probe first: a `Category=OfficeIntegration` chart-sheet copy probe records the four undocumented host facts, then the slices land identity and locator (b), per-chart settings (c), chart-keyed session state (d), and the command with native-copy repair and per-chart recovery (e) | The probe matrix is committed before R11.3e's design freeze; each slice carries its own positive tests and no golden baseline changes | Required: `verify-office.ps1` for the probe, then the live duplicate cycle in the row above |
| R2.12 | Mutation-harden the R2.11 paste parser (`src/GanttCreator.Core/Paste/`) slice by slice — date formats, HTML table offsets, text scanner, table shape, then the activity parser — until the changed-Code mutation gate clears 80 % with no threshold change and no mutant exclusion | `pwsh ./scripts/verify.ps1` on a clean tree: every step PASS, changed-Code mutation at or above 80 %, no `Stryker disable` and no `ExcludeFromCodeCoverage` added | Not required: Core only, no COM path or rendered-pixel change |
| R11.4 | Final release after Phase 11: re-run the release gates on the Phase 11 tree, refresh the signed evidence manifest, verify checksums/SBOM/notices and the R10.1 matrix, and tag the final release only after human go/no-go | Full `verify.ps1`/`verify-office.ps1` on the post-Phase-11 tree; manifest/checksum/SBOM verification; the R10.4 install/update/rollback/uninstall rehearsal on the final artifact | Required: human accepts the final gates and known limitations before the final tag |

> **Phase 11 note (revision 18):** Phase 11 changes production/schema (R11.1–R11.3, R2.12), so a candidate tagged at R10.8 is **not** the final release. R11.4 owns the final tag and final evidence manifest after Phase 11 lands; R10.8 is the candidate checkpoint that de-risks the release before the code-health work.

## Phase 12 — commercial packaging and licensing (post-R11.4)

> **Sequencing (revision 21, 2026-12-09).** Phase 12 is the **post-R11.4
> commercial track** and runs **after R11.4**. **R11.4 remains the final
> technical release**: its artifact set remains the packaged XLL, its tag is the
> technical tag, and none of its gates move. Phase 12 extends the **commercial**
> artifact set for a one-company sale — a signed per-machine MSI, a
> customer-deployed trust anchor, an authenticated update channel, a contractual
> licence record, and a commercial handover — and it changes **no** R10 fixed
> contract: R10.2's determinism, R10.3's signing hook, R10.4's install routes,
> R10.5's suite, R10.7's SBOM and R10.8's candidate checkpoint stand for the
> technical release. Decisions: [ADR-0084](adr/0084-msi-installer-and-packaging.md),
> [ADR-0085](adr/0085-contractual-enterprise-licensing.md),
> [ADR-0086](adr/0086-commercial-distribution-and-updates.md),
> [ADR-0087](adr/0087-commercial-signing-route.md). Every Phase 12 spike and
> commercial evidence row is **planned/unknown**. Because Phase 12 runs after
> R11.4, L22 (public certificate) remains an open release blocker and
> transitively gates Phase 12; Phase 12 does not waive it. L23's remaining
> clean-PC exit-demonstration/candidate requirement was waived/accepted closed
> by the owner on 2026-12-18 as a waiver, not evidence (no unobserved replay
> claimed, no tag created), so it no longer gates Phase 12. L22 remains
> open/blocked.

| ID | Reviewable commit outcome | Automated gate | Visual Studio / Office gate |
| --- | --- | --- | --- |
| R12.1 | Run and record the three go/no-go spikes: **S1** XLL registration and Trusted Location route against a Microsoft primary source, **S2** .NET 10 Desktop Runtime prerequisite versus self-contained, **S3** MSI byte determinism and `ProductCode` policy. Each spike has a question, a disposable host, a recorded result, and a stop condition | No production change; the recorded results name their host, observation, verdict and stop condition; the documentation gates pass | Required: the disposable host runs for each spike, with its Windows and Excel builds recorded |
| R12.2 | Add WiX v6 per-machine MSI packaging: CI build, `%ProgramFiles%` layout, stable `UpgradeCode`, fixed `ProductCode` per release version, `MajorUpgrade` after `InstallExecute`, .NET 10 Desktop Runtime launch condition, migration from the R10.4 per-user layout, and an install/upgrade/uninstall rehearsal | The packaging job is green twice; MSI property pins; the runtime launch condition is proven present and absent; MSI and payload hashes are emitted; the MSI variance matches the R12.1/S3 record | Required: install, upgrade and uninstall on a disposable Windows host; the migration removal-then-install sequence is exercised |
| R12.3 | Add self-signed XLL and MSI signing with timestamps, customer trust deployment (GPO/Intune/certutil), an authenticated update channel, and rollback | Both artifacts are signed, timestamped and verified; both SHA-256 hashes are recorded; an unsigned build still succeeds and is labelled; no secret is in the repository | Required: a customer-like host shows the untrusted and trusted states; the authenticated download is reachable; the rollback is rehearsed |
| R12.4 | Record the contractual perpetual licence for the purchased major version: licence record template, optional `%ProgramData%` record file that is **not** an MSI component, About/Diagnostics licensee display, and the vendor issuance process; no in-product enforcement and no key generator | Template review with no prefilled values; if a record file lands, tests prove display-when-present, silence-when-absent, no network call, and survival of uninstall | Required: About/Diagnostics shows the licensee from a delivered record and shows nothing when it is removed |
| R12.5 | Commercial release candidate and final handover: install/upgrade/uninstall on the customer host, licence record, update procedure, support and rollback notes, and a commercial tag distinct from R11.4 | Handover checklist: hashes recorded, the MSI component list carries no licence record, the documentation gates pass, and no product file changed, or — if R12.4's About/Diagnostics display landed — the affected product gates were re-run and recorded as passed | Required: the customer-host walkthrough, the licence-record survival, the channel access and the rollback are recorded |

> **Phase 12 dependencies and stop rules.** R12.1 runs first and is go/no-go. A
> `no-go` or `blocked` on **S1** falls back to R10.4's documented one-time user
> open per user of the XLL — **no per-machine registration key is invented**; on **S2** it
> proposes a Burn-bundle amendment to ADR-0084 D5 instead of building one; on
> **S3** it records payload-only hashing as the R10.2 amendment. R12.2 depends on
> all three S verdicts; R12.3 depends on R12.2; R12.4's document and template
> slices may run in parallel with R12.2/R12.3, but its About/Diagnostics display
> needs the commercial build; R12.5 is last and is the phase's only exit. **A
> Phase 12 failure does not roll back R11.4**: the technical release stands and
> the commercial track is reported as not completed.

Exit demonstration: **planned, not run.** A customer-host install of the signed
MSI loads the add-in; Diagnostics reports the expected version and, when a record
was delivered, the licensee; an upgrade and a rollback are performed from the
recorded channel; an uninstall removes the add-in and preserves the licence
record; and the handover record links the hashes, the signer thumbprint, the
licence reference and the accepted limitations. No part of this demonstration
has been executed, and no clean-machine commercial gate is claimed.

## Cross-phase compatibility matrix

Test at phase exits and before release:

| Dimension | Minimum coverage |
| --- | --- |
| Office architecture | x64 primary; x86 only if approved as supported |
| Workbook structure | one or more visible Gantt chart sheets (each with a contract-named table and a sheet-scoped `ChartId`), one valid `_GanttCreatorConfig` VeryHidden sheet, no others; a hand-made "Move or Copy" duplicate is reported and repaired by Fix |
| Excel zoom | 75%, 100%, 125%, 150% visual check |
| Windows display scale | 100%, 150%, 200% visual check |
| Workbook date system | 1900 required; 1904 either supported by tests or rejected clearly |
| Locale | one day-month-year and one month-day-year locale |
| Slide size | 4:3, 16:9, custom |
| Gantt size | empty, 1 event, representative, 1,000 events |
| Date boundaries | leap day, year boundary, one-day activity, same-date events |
| Failure | invalid row, protected sheet, clipboard unavailable, PowerPoint absent/busy, unwritable PNG path |
| Multiple open workbooks | commands act only on the active workbook; Ribbon state follows the active workbook (R1.5); no cross-workbook mutation |

Phase-exit subsets: the phase-exit evidence records which matrix rows ran, and a phase cannot exit with an applicable, unexercised row.

- Phase 2 exit: workbook structure, workbook date system, locale, Gantt size (empty, 1 event, representative), failure (invalid row, protected-sheet read paths).
- Phase 4 exit: adds Excel zoom, Windows display scale, Gantt size 1,000, failure (protected-sheet write paths).
- Phase 6/7 exit: adds slide size and failure (clipboard unavailable, PowerPoint absent/busy).
- Phase 8 exit: adds failure (unwritable PNG path) at the approved widths — the R8.6 unwritable-path case was **not separately evidenced** and is closed by the owner ruling of 2026-12-09, not by a recorded run.
- Phase 9 and R10.5: the complete matrix on every `supported` row with the signed evidence manifest; the `clean-win11` row is `supported` since 2026-12-13 and its gate results are carried into the manifest when recorded. The Phase 9 run uses the matrix established as the R9.0 prerequisite; R10.5 re-runs it on the candidate; R11.4 re-runs it on the final tree.

## Scope-change protocol

If evidence invalidates a fixed design:

1. Stop the current implementation.
2. Preserve the minimal spike and exact results outside production code.
3. Write an ADR with options, consequences, and a recommendation.
4. Obtain human approval.
5. Update architecture, roadmap, tests, and agent rules together.
6. Resume with a new work item.

No agent may convert a discovered limitation into an unreviewed fallback.
