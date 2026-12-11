# R10 audit — Phase 10 work items against current code

Audited: 2026-12-11, at commit `e7f9409f` on `main`. Scope: every R10 work item
([`R10.1`](../work-items/R10.1-supported-office-matrix.md) …
[`R10.8`](../work-items/R10.8-release-candidate.md)) and the Phase 10 section of
[`docs/03-ROADMAP.md`](../03-ROADMAP.md), verified against the current tree. No R10
item is implemented by this audit; no production source or test behaviour changes.

**Classification vocabulary.** *Agent-doable now* — the agent can land the item's
agent-side work on this host without a human step. *Agent-doable with a human host
step* — the agent-side work is doable now, but the item's Required Office gate needs
a human on a host. *Blocked on a clean Windows 11 machine* — the item cannot exit
until a clean machine exists; the owner has recorded that no clean machine is
available (OD1, 2026-12-09; [`docs/KNOWN-LIMITATIONS.md`](../KNOWN-LIMITATIONS.md)
L23), which blocks the Phase 10 exit demonstration.

## Summary

| Item | Classification | Smallest first slice |
| --- | --- | --- |
| R10.1 supported Office matrix | Agent-doable now (record step needs a human host read) | `SupportedOfficeMatrixTests` schema test + positive controls |
| R10.2 release packaging | Agent-doable now (packaged-XLL load needs a human host step) | `-Version`/`-DryRun` on `build-release.ps1` + `publish-addin.ps1` with Pester tests |
| R10.3 code signing | Agent-doable now (self-signed hook); public Trust Center gate blocked on the deferred certificate (D-G5/L22) | `sign-release.ps1` secret-free hook + Pester tests |
| R10.4 install instructions | Agent-doable now (installer + smoke tests); rehearsal blocked on a clean machine | `install-addin.ps1` route (a) + nine smoke facts |
| R10.5 full suite run | Blocked on a clean Windows 11 machine (exit); collector is agent-doable now | `collect-release-evidence.ps1` + Pester tests |
| R10.6 exploratory workflow | Blocked on a clean Windows 11 machine (exit); checklist is agent-doable now | Commit `R10.6-exploratory-checklist.md` |
| R10.7 SBOM freeze | Agent-doable now (inventory confirmation needs a human host step) | `generate-sbom.ps1` + structural validator + Pester tests |
| R10.8 release candidate | Blocked on a clean Windows 11 machine (exit); checklist assembly is agent-doable later | None until R10.1–R10.7 land; then the twelve-item checklist |

Counts: **4 agent-doable now** (R10.1, R10.2, R10.3, R10.7 — each with a human-host
Required gate), **1 agent-doable now with its rehearsal clean-machine blocked**
(R10.4), **3 blocked on a clean Windows 11 machine at exit** (R10.5, R10.6, R10.8).
No item is wholly agent-doable end to end: every item carries a Required Office gate.

## R10.1 — supported Office matrix

- **Outcome (one line):** the supported Office/Windows matrix and reference test
  machines are defined, machine-validated, and carry an explicit unsupported-case
  list, finalised from recorded host builds.
- **Definition of done (one line):** the matrix exists at its fixed home with all ten
  columns, the schema facts and positive controls pass, the unsupported list is
  explicit, the record step is complete, the approver is recorded, and `clean-win11`
  stays `untested` as an owner-accepted limitation.
- **Already exists:** the seed matrix at
  [`docs/SUPPORTED-OFFICE-MATRIX.md`](../SUPPORTED-OFFICE-MATRIX.md) (authored
  2026-12-09 by R9.0) with the ten-column table, the `runner-primary` `supported`
  row resting on the 2026-11-24 Office gate entries in
  [`docs/STATUS.md`](../STATUS.md), `dev-host` and `clean-win11` as `untested`, the
  four seeded `unsupported` rows, and the `release-owner` = Gekko approval (OD1).
  The R9.5 environment measurement (`e7f9409f`) now records the channel the seed
  left as `Not recorded — R10.1 record step owed` (Current Channel, build
  `16.0.20625.20174`), but the matrix row still cites the older build
  `16.0.20625.20142` and has not been updated.
- **Missing:** `tests/GanttCreator.Architecture.Tests/SupportedOfficeMatrixTests.cs`
  (absent — verified by directory listing) with the five schema facts and five
  positive controls; the record step (channel/build/bitness/machine roles written
  into the matrix from live hosts); the `dev-host` same-physical-machine statement.
- **Classification:** agent-doable now for the schema test; the record step is a
  human host read (File > Account > About Excel), so the item as a whole is
  agent-doable with a human host step. It is **not** clean-machine blocked: OD1
  accepts `clean-win11` staying `untested`.
- **Smallest first slice:** `SupportedOfficeMatrixTests` — the five facts
  (`Every_matrix_row_has_the_ten_columns_in_order`,
  `Every_result_is_in_the_closed_set`,
  `A_supported_row_cites_an_existing_evidence_path_and_a_date`,
  `An_unsupported_row_states_its_reason`, `The_clean_windows_11_row_is_untested`)
  plus the five positive controls, in
  `tests/GanttCreator.Architecture.Tests/`. Exclusions: no matrix row changes, no
  support promises beyond recorded evidence, no CI-runner changes. Acceptance:
  `dotnet test tests/GanttCreator.Architecture.Tests --filter SupportedOfficeMatrix`
  green; `check-md-links.ps1`, `check-status.ps1`, `check-cline-skills.ps1` green.
- **Conflicts:** none with current code or `AGENTS.md`. One staleness note, not a
  conflict: the seed's `runner-primary` Office build (`16.0.20625.20142`) predates
  the build measured in `e7f9409f` (`16.0.20625.20174`); the record step reconciles
  it. The guide's "no roadmap edit in this change" exclusion is noted for the
  implementing change.

## R10.2 — release packaging

- **Outcome (one line):** release packaging is deterministic — two clean Release
  builds produce identical artifacts (or every variance is explained), checksums are
  published, and the packaged X64 XLL loads in Excel.
- **Definition of done (one line):** the two-build comparison is green with
  explanations, the checksum manifest is produced in the fixed format, the
  version-identity positive holds, and the packaged-X64-XLL load is recorded.
- **Already exists:** [`scripts/build-release.ps1`](../../scripts/build-release.ps1)
  (build only, no version parameter) and
  [`scripts/publish-addin.ps1`](../../scripts/publish-addin.ps1) (publish only, no
  version or output-path parameter); `Deterministic=true` and CI-mode
  `ContinuousIntegrationBuild=true` in `Directory.Build.props` (lines 53–54);
  `Version` defaulting to `0.0.0` (line 81) and `InformationalVersion` to
  `$(Version)+local` (line 82); the locked-restore proof in
  [`scripts/test-locked-restore.ps1`](../../scripts/test-locked-restore.ps1).
- **Missing:** `-Version`/`-DryRun` on both scripts;
  `scripts/compare-release-builds.ps1`; `scripts/write-checksum-manifest.ps1`;
  `docs/evidence/R10.2-variance-allowlist.json`; the four Pester suites
  (`build-release.Tests.ps1`, `publish-addin.Tests.ps1`,
  `write-checksum-manifest.Tests.ps1`, `compare-release-builds.Tests.ps1`) — all
  verified absent. The loose-`libSkiaSharp.dll` question is still open: the R9.1
  record shows a packed XLL without the native beside it refusing at
  `export.preflight` with `TypeInitializationException`, which is evidence the
  native must sit beside the XLL in the publish layout — but the guide's Required
  gate (load the packaged XLL) has not been run against a release artifact.
- **Classification:** agent-doable now for the harness, manifest writer and tests;
  the Required gate (load the packaged XLL rather than a developer output) is a
  human host step. Not clean-machine blocked.
- **Smallest first slice:** add `-Version` and `-DryRun` to
  [`scripts/build-release.ps1`](../../scripts/build-release.ps1) and
  [`scripts/publish-addin.ps1`](../../scripts/publish-addin.ps1) (the three version
  properties plus `-p:PublishDir`), with `scripts/build-release.Tests.ps1` and
  `scripts/publish-addin.Tests.ps1` pinning the property mapping. Exclusions: no
  signing (R10.3), no installer (R10.4), no new dependency. Acceptance: the two
  Pester suites green, including the no-version and never-invokes-dotnet cases;
  `verify-quick.ps1` green.
- **Conflicts:** none with `AGENTS.md`. Recorded, not resolved: the two project
  comments still disagree on whether the packed XLL embeds `libSkiaSharp` (the
  guide's "Unverifiable now"); the R9.1 live record is evidence for the
  beside-the-XLL answer, and the guide's completion rule consumes whichever answer
  the packaged-XLL load proves. The harness also requires a clean tree, so it
  cannot run while `.roo/mcp.json` / `GanttCreator.slnx` carry uncommitted changes
  in this working copy — an environment fact for the implementing change, not a
  guide conflict.

## R10.3 — code signing

- **Outcome (one line):** a code-signing hook signs the packaged artifacts without
  secrets in the repository, local and CI runs work secret-free, verification
  checks signature and timestamp, and Excel loads the signed candidate under
  production-like Trust Center policy.
- **Definition of done (one line):** the secret-free contract is green with its
  positives, the self-signed signed-candidate load is recorded as hook evidence
  (no public pass claimed), the signing evidence manifest is present, and no
  secrets appear anywhere.
- **Already exists:** nothing in `scripts/` or `.github/` — verified: no
  `sign-release.ps1` exists. The decision record exists: OD2 (self-signed now,
  public certificate deferred as release blocker D-G5) and
  [`docs/KNOWN-LIMITATIONS.md`](../KNOWN-LIMITATIONS.md) L22.
- **Missing:** `scripts/sign-release.ps1` and `scripts/sign-release.Tests.ps1`
  (both absent); the Step-0 `.xll` capability probe record; the human Trust Center
  load record (`docs/evidence/R10.3-signed-load.md`).
- **Classification:** agent-doable now for the hook and its tests on the self-signed
  route; the Trust Center load is a human host step; the **public** Trust Center
  gate is blocked on the deferred public certificate (D-G5/L22), which is a
  procurement blocker, not a clean-machine blocker.
- **Smallest first slice:** `scripts/sign-release.ps1` (secret-free hook:
  `-AllowUnsigned` unsigned record, env-injected certificate, verify-after-sign,
  `signing.json` evidence) with `scripts/sign-release.Tests.ps1` (the seven named
  facts, including the bogus-certificate positive). Exclusions: no certificate
  procurement by an agent, no secrets committed, no Trust Center changes, no tool
  installation. Acceptance: the seven Pester facts green; `verify-quick.ps1` green
  on the secret-free path.
- **Conflicts:** none with current code or `AGENTS.md` (the stop condition on
  credentials/signing secrets is honoured by the env-only design). One sequencing
  fact: R10.3 depends on R10.2's packaged artifacts, so its signed run cannot
  precede R10.2's harness.

## R10.4 — install instructions

- **Outcome (one line):** install, update, rollback and uninstall instructions exist
  and are proven by a clean-VM rehearsal of all four phases leaving no residual
  machine configuration, with smoke automation where practical.
- **Definition of done (one line):** the four-phase rehearsal is recorded,
  instructions are version-exact, the smoke automation is green, and route (a) is
  documented and uninstalls cleanly (route (b) only with its named Microsoft
  primary source).
- **Already exists:** the development launch documentation in
  [`docs/01-ENVIRONMENT.md`](../01-ENVIRONMENT.md) and `.START-HERE.md`;
  [`scripts/publish-addin.ps1`](../../scripts/publish-addin.ps1) publishes only.
  [`docs/KNOWN-LIMITATIONS.md`](../KNOWN-LIMITATIONS.md) L25 records that no release
  procedure exists.
- **Missing:** `scripts/install-addin.ps1` and `scripts/install-addin.Tests.ps1`
  (both absent — verified); the release bundle layout; the rehearsal record
  `docs/evidence/R10.4-install-rehearsal.md`; any production registration step.
- **Classification:** agent-doable now for the installer and its nine smoke facts;
  the Required clean-VM rehearsal is **blocked on a clean Windows 11 machine** —
  no clean machine is available (OD1/L23), so the item cannot exit.
- **Smallest first slice:** `scripts/install-addin.ps1` implementing route (a) only
  (per-user version folders, `current` junction, `install.json`, checksum/version
  verification, `-Register`/`-Unregister` refusing until the Microsoft primary
  source is recorded) with `scripts/install-addin.Tests.ps1` (the nine named smoke
  facts under a temp `-Root`). Exclusions: no invented registry key or value, no
  machine-wide writes, no workbook migration or deletion, no Excel launch in the
  smoke tests. Acceptance: the nine smoke facts green including the one-byte
  checksum positive; `verify-quick.ps1` green.
- **Conflicts:** none with `AGENTS.md` — the guide's route (b) refusal-until-sourced
  rule matches the anti-hallucination rule. Sequencing fact: R10.4 depends on
  R10.2 (artifacts) and R10.3 (signed candidate), so the rehearsal cannot precede
  them.

## R10.5 — full suite run

- **Outcome (one line):** the complete release suite runs green on the complete
  supported Office matrix with a signed evidence manifest collected.
- **Definition of done (one line):** every supported row has green `G-OFFICE` and
  `G-FONT` results, every host-free gate is green, the signed `evidence.cat`
  verifies, zero waivers, and the `clean-win11` row is recorded `untested`.
- **Already exists:** every named gate as a script —
  [`scripts/verify-quick.ps1`](../../scripts/verify-quick.ps1),
  [`scripts/verify.ps1`](../../scripts/verify.ps1) (coverage + mutation),
  [`scripts/verify-office.ps1`](../../scripts/verify-office.ps1),
  [`scripts/test-locked-restore.ps1`](../../scripts/test-locked-restore.ps1),
  [`scripts/scan-vulnerable-packages.ps1`](../../scripts/scan-vulnerable-packages.ps1)
  with `-FailOnVulnerability`, and the Raster golden suites inside
  `verify.ps1`. The R9.8 offline guard exists as the `G-OFFLINE` evidence base.
- **Missing:** `scripts/collect-release-evidence.ps1` and its Pester suite (both
  absent — verified); the R10.2 determinism harness (`G-DETERMINISM`), the R10.3
  signing step (`G-SIGN`) and the R10.7 SBOM/notices/inventory (`G-SBOM`) it
  consumes; any evidence manifest or catalog.
- **Classification:** **blocked on a clean Windows 11 machine at exit** — the
  complete supported-matrix run and the Phase 10 exit require a clean supported
  machine, which does not exist (OD1/L23). The collector script itself is
  agent-doable now, but it has nothing complete to collect until R10.1–R10.4 and
  R10.7 land.
- **Smallest first slice:** `scripts/collect-release-evidence.ps1` with
  `scripts/collect-release-evidence.Tests.ps1` (the eight named facts, including
  the tampered-catalog positive), consuming fixture gate results under a temp
  root. Exclusions: no new tests of product behaviour, no gate weakening, no
  unsupported-machine runs counted. Acceptance: the eight Pester facts green;
  `verify-quick.ps1` green. The slice proves the collector, not the run.
- **Conflicts:** none with current code. One recorded tension, not resolved here:
  the guide's D3 ("a red gate stops the run; no waivers in this row") sits against
  the owner's 2026-12-11 waiver pattern for R9 — if the owner later waives a
  Phase 10 gate, that is an owner ruling recorded against D3, not an agent
  decision. Also recorded: `G-OFFLINE` names the R9.8 disconnected-run record,
  which the owner has now accepted without the run; the manifest would cite a
  waived record, and the collector's completeness check must not silently treat
  the waiver as a green run.

## R10.6 — exploratory workflow

- **Outcome (one line):** a human runs the exploratory end-to-end workflow from
  blank workbook to PowerPoint/PNG, with every issue recorded and every
  fix/defer decision linked.
- **Definition of done (one line):** the checklist and run record are committed,
  the Phase 10 exit demonstration is replayable, every finding is dispositioned,
  and limitation rows are updated.
- **Already exists:** the product workflow through R8.8/R7.8 and the R5.29 ribbon;
  [`docs/KNOWN-LIMITATIONS.md`](../KNOWN-LIMITATIONS.md) as the deferral home. No
  exploratory record exists (verified: no `R10.6-*` file under `docs/evidence/`).
- **Missing:** `docs/evidence/R10.6-exploratory-checklist.md` (absent); the dated
  run record; the Phase 10 exit demonstration procedure.
- **Classification:** **blocked on a clean Windows 11 machine at exit** — the run
  depends on R10.4's installed candidate on the clean machine, and the exit
  demonstration is the non-developer clean-machine path (OD1/L23). The checklist
  file itself is agent-doable now.
- **Smallest first slice:** commit
  `docs/evidence/R10.6-exploratory-checklist.md` with the fifteen numbered cases
  (E1–E15) exactly as the guide fixes them, before any run. Exclusions: no run, no
  findings, no checklist edits during a future run. Acceptance:
  `check-md-links.ps1`, `check-status.ps1`, `check-cline-skills.ps1` green.
- **Conflicts:** none with current code or `AGENTS.md`. The guide's stop condition
  ("the run cannot be performed by the human release owner → stop") is the
  operative constraint alongside the clean-machine block.

## R10.7 — SBOM freeze

- **Outcome (one line):** dependency versions are frozen, third-party notices are
  complete, and an SBOM validates, with packaged native/runtime files confirmed
  against the approved inventory.
- **Definition of done (one line):** the freeze is enforced, notices are complete,
  the SBOM validates with its positives, the inventory is confirmed on the
  candidate, and every workflow action is SHA-pinned.
- **Already exists:** central pins in `Directory.Packages.props`, committed
  `packages.lock.json` files, `RestorePackagesWithLockFile=true`, the locked-restore
  proof in [`scripts/test-locked-restore.ps1`](../../scripts/test-locked-restore.ps1),
  and [`scripts/scan-vulnerable-packages.ps1`](../../scripts/scan-vulnerable-packages.ps1)
  with `-FailOnVulnerability` (exit 2) plus its positive in
  `scripts/scan-vulnerable-packages.Tests.ps1`. The R9.8 package inspection table
  in [`R9.8-offline-acceptance.md`](R9.8-offline-acceptance.md) is a recorded
  evidence base for the notices.
- **Missing:** `scripts/generate-sbom.ps1`, `scripts/generate-third-party-notices.ps1`,
  `scripts/check-release-inventory.ps1`, `scripts/check-workflow-action-pins.ps1`
  and their four Pester suites (all absent — verified);
  `docs/THIRD-PARTY-NOTICES.md` (absent);
  `docs/evidence/R10.7-approved-inventory.json` (absent). Two current-state facts
  verified against the tree: `.github/workflows/ci.yml` still calls the scan
  **without** `-FailOnVulnerability` (line 205) and labels it informational, and
  the four workflow actions are still referenced by mutable major-version tags
  (`actions/checkout@v7`, `actions/setup-dotnet@v6`, `actions/cache@v6`,
  `actions/upload-artifact@v7`).
- **Classification:** agent-doable now for the generators, the inventory check, the
  CI enforcement edit and the action pinning; the Required gate (confirm the
  packaged inventory on the installed candidate) is a human host step. Not
  clean-machine blocked for the agent-side work.
- **Smallest first slice:** `scripts/generate-sbom.ps1` (CycloneDX 1.5 JSON from the
  committed lock files, deterministic `serialNumber`, structural validation with
  lock-file equality) with `scripts/generate-sbom.Tests.ps1` (the five named
  facts). Exclusions: no version upgrades, no new dependency, no network call, no
  full JSON-schema validator (OD5 option (a)). Acceptance: the Pester facts green
  including the injected-extra-entry and missing-purl positives; two runs
  byte-identical; `verify-quick.ps1` green.
- **Conflicts:** none with `AGENTS.md` (offline, no new dependency). Two recorded
  facts for the implementing change: the PowerPoint PIA nuspec carries no licence
  element (recorded in the R9.8 inspection), so the notices generator's
  exit-2-on-no-licence rule will fire on that package unless the guide's
  cross-reference handling covers it — the guide says notices are never
  hand-written, so this needs the implementing change to record how the PIA is
  noticed, not a silent exception; and the four action SHAs must be read from
  each action's repository at implementation time (the guide invents none).

## R10.8 — release candidate

- **Outcome (one line):** the release candidate is tagged only after a human
  go/no-go review verifies commit, version, checksums, evidence links and a clean
  tree, with all gates and known limitations explicitly accepted.
- **Definition of done (one line):** the twelve-item checklist is complete with
  artifacts referenced, per-limitation accept/defer decisions are recorded, and
  the candidate tag `v<semver>-rc.<n>` is created on the verified commit when the
  human instructs it.
- **Already exists:** nothing — verified: `git tag -l` is empty, and no
  `docs/evidence/R10.8-release-candidate.md` exists. The inputs it verifies
  (R10.2 checksums, R10.3 signing, R10.5 catalog, R10.6 record, R10.7 SBOM) do not
  exist yet.
- **Missing:** everything downstream of R10.1–R10.7: the evidence bundle, the
  go/no-go record, and the candidate tag.
- **Classification:** **blocked on a clean Windows 11 machine at exit** — the
  twelve-item checklist includes the R10.6 exit demonstration on a clean machine
  and the R10.5 complete-matrix run, both blocked (OD1/L23); the guide states the
  checkpoint cannot be tagged before a clean machine is available. Checklist
  assembly is agent-doable only after R10.1–R10.7 land.
- **Smallest first slice:** none now. The first slice, when its prerequisites
  exist, is the verification checklist run itself (items 1–12 verified from
  artifacts) producing `docs/evidence/R10.8-release-candidate.md` — no tag, no
  gate re-runs beyond the checklist. Exclusions: no tagging without the human's
  explicit go in that session, no final `v<semver>` tag (R11.4's), no late fixes.
  Acceptance: every checklist item verified with its artifact referenced; the
  human's per-item acceptance recorded.
- **Conflicts:** none with current code. One recorded tension, not resolved here:
  the guide's D2 requires per-limitation accept/defer decisions with no blanket
  approval, while the owner's 2026-12-11 ruling accepted the remaining R9 rows
  wholesale — if the owner applies the same pattern at R10.8, that is an owner
  ruling against D2 to be recorded as such, not an agent shortcut. Also recorded:
  `AGENTS.md` forbids tagging unless explicitly asked, so the tag act itself is
  the human's, per the guide's D3.

## Cross-item findings

- **Sequencing is intact.** R10.1 first (matrix), R10.7 before R10.5, R10.2 before
  R10.3/R10.4, R10.4 before R10.6, R10.1–R10.7 before R10.8 — every dependency the
  guides name is still unmet in the same order, and no guide contradicts the
  roadmap's revision-18 sequencing note.
- **The clean-machine block is the Phase 10 exit block.** L23 is explicit: the
  matrix track is owner-accepted with `clean-win11` `untested`, but the Phase 10
  exit demonstration is not waived. R10.5, R10.6 and R10.8 cannot exit until a
  clean supported machine exists; R10.4's rehearsal is likewise clean-VM bound.
  Everything else in Phase 10 is agent-doable now on this host.
- **No guide conflicts with `AGENTS.md` invariants.** The recurring patterns —
  secret-free signing (R10.3), no invented registry values (R10.4), no new
  dependency or network call (R10.7), agents verify / humans decide (R10.8) — all
  match the always-on contract. The two tensions recorded above (R10.5 D3 and
  R10.8 D2 against wholesale owner waivers) are owner-ruling territory, reported
  here rather than resolved.
- **Stale current-state notes in the guides** (verified 2026-12-09, still true at
  `e7f9409f` except where noted): the matrix seed's `runner-primary` build predates
  the `e7f9409f` measurement; CI still runs the vulnerability scan informationally
  and the actions are still tag-pinned; the loose-`libSkiaSharp.dll` question now
  has R9.1 live evidence pointing one way but no packaged-XLL load record. None of
  these changes a guide's design; each is consumed by its item's first slice.
