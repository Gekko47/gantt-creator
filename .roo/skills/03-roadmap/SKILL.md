---
name: 03-roadmap
description: Work-item and phase map for the Gantt Creator repository (R0.x through R12.5, including letter-suffixed rows), with per-item automated and Office gates, the pre-Phase-9 Tier-A guide gate (R9.0; gate CLOSED 2026-12-09 on owner decisions OD1–OD5), the release-candidate checkpoint (R10.8), the final technical release (R11.4) after Phase 11, the post-R11.4 commercial track (Phase 12: MSI packaging, signing and distribution, contractual licensing, handover), the cross-phase compatibility matrix, and the scope-change protocol. Part of the gantt-creator index. Trigger on which-work-item, which-phase, which-gate, next-safe-action, or scope-change questions.
---

# Roadmap and work items

Mirror of [`.cline/skills/03-roadmap/SKILL.md`](../../../.cline/skills/03-roadmap/SKILL.md),
generated from [`docs/03-ROADMAP.md`](../../../docs/03-ROADMAP.md). The canonical doc wins on
any disagreement.

## Index

- Index first: `gantt-creator-contract`; `00-ponytail` before any code change.
- The current approved work item in `docs/work-items/` is source-of-truth item 1, above the
  roadmap. Pair with `05-git-quality` for commit/CI rules and `04-test-strategy` for the
  test evidence a row must carry.

## Do not get wrong

- One roadmap row is normally one commit; split a row when the diff becomes hard to review,
  never combine unrelated rows.
- Every acceptance criterion naming a test count, command, or artifact must link to a specific
  test or script step — drift between doc and code is itself a defect
  (`docs/08-TEST-CHECKLIST.md` section I).
- A phase exits only on its stated automated demonstration. A screenshot supports evidence; it
  never substitutes for it.
- Phase 8/9/10 status (revision 21, 2026-12-09): Phase 8 is closed by
  owner ruling; R9.0's gate is CLOSED on owner decisions OD1–OD5; all
  sixteen Phase 9/10 guides are Tier A; Phase 9 may start and Phase 10
  is unblocked. Release blockers stay separate: the public code-signing
  certificate is deferred and no clean Windows 11 target machine exists
  (owner-accepted). The Phase 10 exit demonstration still requires a
  clean supported machine; R10.6/R10.8 exit and the release remain
  blocked until one is available. **R10.8** tags only the release
  candidate, and **R11.4** owns the final release after Phase 11.
- Phase 12 status (revision 21, 2026-12-09): **planned, not started**. It
  runs after R11.4 and is the **commercial** track; **R11.4 remains the
  final technical release** and its artifact set remains the XLL. No MSI
  exists, there is no Microsoft-signed MSI route, and no commercial
  clean-machine gate has run.
- A work-item file must exist before implementation. If it does not, stop and ask.
- Letter-suffixed rows (e.g. `R5.6a`–`R5.6e`) normalise to their numeric row for `check-status`,
  so a missing row will not be caught for you — verify the ID exists in the roadmap.
- Phase 7 was revised 2026-11-21 without a row change: typed PowerPoint PIA (no `dynamic`),
  the host probe folded into R7.1 Step 0, `ExportBounds.Bounds`/`PlacementDelta`/
  `InvalidBounds` corrections, the `RibbonState` `Mode == Ready` gate, and the
  `TransferSoak` gate split.

## Tools here

`read_file` (`docs/03-ROADMAP.md`, `docs/work-items/`, `docs/STATUS.md`) ·
`codebase_search` / `search_files` (trace an acceptance criterion to a real test) ·
`execute_command` (`git log`, `git status`, `dotnet test` on the named project, and
`pwsh -NoProfile -File scripts/check-status.ps1`).
