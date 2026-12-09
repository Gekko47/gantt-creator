---
name: 03-ROADMAP
description: Work-item list R0.x-R10.8 with per-item automated and Office gates, the cross-phase compatibility matrix, and the scope-change protocol. Trigger on which-work-item, which-phase, which-gate, or next-safe-action questions.
---

Phase-by-phase work-item list (R0.x .. R11.4), the pre-Phase-9 Tier-A
guide gate (R9.0), the release-candidate checkpoint (R10.8), the final
release (R11.4) after Phase 11, the cross-phase compatibility matrix,
and the scope-change protocol.

Do not get wrong:
- One roadmap row is normally one commit; split a row if the diff
  gets hard to review, never combine unrelated rows.
- Every acceptance criterion naming a test count, command, or
  artifact must link to a specific test or script step — drift
  between this doc and the code is itself a defect
  (docs/08-TEST-CHECKLIST.md section I).
- A phase exits only on its stated automated demonstration. A
  screenshot supports evidence; it never substitutes for it.
- Phase 9/10 status (revision 19, 2026-12-09): both halves are upgraded
  by R9.0. R9.1–R9.8 are Tier A except R9.5 (OPEN DECISION 3) and
  R10.1–R10.8 are Tier A except R10.4 (OPEN DECISION 4), both Tier A
  pending; R10.7's full-schema validator is conditional OPEN DECISION 5.
  The gate is NOT closed, so Phase 10 has not started.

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
