---
name: 03-ROADMAP
description: Work-item list R0.x-R10.8 with per-item automated and Office gates, the cross-phase compatibility matrix, and the scope-change protocol. Trigger on which-work-item, which-phase, which-gate, or next-safe-action questions.
---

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

---

## Tools

- `github__list_commits` / `git_tool` — verify "one row is one commit" and Conventional Commit prefixes.
- `github__get_pull_request_status` — verify green CI before declaring a phase exit (the W-12 rule).
- `github__get_pull_request_files` — check the diff links to a specific test or script step.
- `dotnet_test` — run the named test or script step an acceptance criterion references.
- `combined-mcp-server__read_file` on `docs/work-items/` — confirm a work-item file exists before implementation.
- `memra_add` — record one work-item completion fact per landed item (3-5 lines: ID, commit, gates, Office status, next item). Not commit text or test counts — see `docs/06-LLM-PROTOCOL.md` "Persisting the ledger".
- `memra_add_decision` — record an irreversible design decision with the context that made it irreversible.
- `memra_bootstrap` — recall prior decisions at session start before restating unknowns.

---

## Where to read more

- Full reference: `docs/03-ROADMAP.md` (this is the canonical source; there is no separate copy under .cline/skills/)
