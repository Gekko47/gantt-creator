# Supported Office matrix

> **Status**: Seed authored 2026-12-09 by
> [R9.0](work-items/R9.0-tier-a-guide-gate.md). **R10.1 finalises this
> table from recorded host runs.** A row is `supported` only with a
> recorded run and a root-relative evidence path that resolves; a build
> nobody ran is `untested`; an excluded platform is `unsupported` with a
> reason. The `clean-win11` row is `supported` since the owner's
> 2026-12-13 clean Windows 11 runs recorded in
> `docs/evidence/R10.4-install-rehearsal.md`; the 2026-12-09 "no clean
> machine" premise (OD1) is superseded by that evidence. No support claim
> outside this table is authorised.
>
> **Approved by role**: `release-owner` (Gekko), approved 2026-12-09
> (OD1 in R9.0).
>
> **Record step**: read **File > Account > About Excel** and the Windows
> build on each host; replace `Not recorded` values with the observed
> channel/build and set the row's `Result`, `Evidence`, and `Date`.
> The `runner-primary` record step completed 2026-12-14 from
> owner-supplied live values (see Notes); the `clean-win11` Office build
> was updated 2026-12-18 from owner-supplied About Excel value
> `Version 2611 Build 16.0.20625.20232`, while its Channel cell stays
> `Not recorded` because no channel value was supplied.

| Host ID | Role | Windows build | Office edition/SKU | Office build | Channel | Bitness | Result | Evidence | Date |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| `runner-primary` | self-hosted runner | Windows 11 25H2 26200.9974 | Microsoft 365 desktop (O365HomePremRetail) | 16.0.20625.20174 | Current Channel | x64 | `supported` | `docs/evidence/R10.1-supported-office-matrix-record.md` (owner-supplied live About Excel values recorded 2026-12-14; supersedes the 2026-11-24 build `16.0.20625.20142` cell) | 2026-12-14 |
| `dev-host` | development host | Windows 11 25H2 26200 | Not recorded | Not recorded | Not recorded | x64 | `untested` | Same physical machine as `runner-primary` (owner statement 2026-12-14: two machines only — this dev host and `clean-win11`); no dedicated host run recorded | — |
| `clean-win11` | clean reference machine | Windows 11 26H2 26300.10251 (registry `ProductName` reads Windows 10 Pro; build number trusted) | Microsoft 365 desktop (MSO Version 2611) | 16.0.20625.20232 | Not recorded | x64 | `supported` | `docs/evidence/R10.4-install-rehearsal.md` (owner-run clean-PC load, PNG export and two four-phase installer rehearsals, 2026-12-13; host identity, bundle SHA-256s and clipboard PNG export recorded 2026-12-14; owner-supplied About Excel build `16.0.20625.20232` recorded 2026-12-18; Channel not supplied) | 2026-12-18 |
| `x86-office` | additional reference machine | Any | Any | Any | Any | x86 | `unsupported` | Roadmap: x64 primary, x86 only if separately approved; no approval recorded. The 32-bit packed XLL is a build side-effect, not a release artifact | — |
| `excel-online` | additional reference machine | Any | Excel for the web | Any | Any | n/a | `unsupported` | Not a desktop COM host; the add-in is an Excel-DNA XLL | — |
| `excel-mac` | additional reference machine | macOS | Excel for Mac | Any | Any | n/a | `unsupported` | No COM, no XLL, no RibbonX host | — |
| `office-nondesktop` | additional reference machine | Any | Office Server / non-desktop | Any | Any | n/a | `unsupported` | Platform constraint; the product is a Windows desktop add-in | — |

## Consumers

- **R9.7** runs its live crash-recovery matrix only on rows whose
  `Result` is `supported`; `untested` rows are listed, not run.
- **R10.5** runs `G-OFFICE` on every `supported` row and records one
  manifest entry per `Host ID`; `untested` rows are carried into the
  manifest as `untested`, never omitted.
- **R10.8** verifies that the R10.5 evidence manifest covers every
  `supported` row before any candidate tag.

## Notes

- The `runner-primary` row's `supported` result rests on the recorded
  Office gate runs in `docs/STATUS.md` (2026-11-24 entries: Excel
  16.0.20625.20142 x64, `O365HomePremRetail`, en-US) and, from
  2026-12-14, on the owner-supplied live human-host values recorded in
  `docs/evidence/R10.1-supported-office-matrix-record.md`: Windows 11
  25H2 build 26200.9974, Excel 16.0.20625.20174, Current Channel, x64.
  Those values supersede the row's older `16.0.20625.20142` build cell
  and its `Not recorded — R10.1 record step owed` channel cell; the
  channel is recorded from the live read, not inferred. The values are
  owner-supplied, not agent-measured.
- The `dev-host` row is deliberately `untested` until it has its own
  recorded run. ADR-0005 records the host build, not a separate test
  run, and the matrix must not turn one host's evidence into another's.
- The `clean-win11` row is `supported` since 2026-12-13: the owner ran
  the add-in all day on a clean Windows 11 PC — load, successful PNG
  export after `db512fee` (commit `f4f04e03`), and two complete
  four-phase installer rehearsals (`56556e93`, `2ea2c6aa`) — recorded in
  `docs/evidence/R10.4-install-rehearsal.md`. It supersedes the
  2026-12-09 OD1 premise that no clean machine existed; the row is owner-
  run on one clean host, not a lab sweep, and its version cells stay
  `Not recorded` where the evidence records no value. On 2026-12-14 the
  owner supplied the clean-PC host values now in the row (Windows build
  26H2 `26300.10251`, Office build `16.0.20625.20206`, date 2026-12-14)
  and confirmed the two-machine inventory: `dev-host` is the same
  physical machine as `runner-primary`, and `clean-win11` is the only
  other machine. On 2026-12-18 the owner supplied the clean-win11 About
  Excel value `Version 2611 Build 16.0.20625.20232` (owner-supplied,
  not agent-measured), superseding the row's 2026-12-14 Office build
  cell; the row Date is 2026-12-18. The `clean-win11` Channel cell stays
  `Not recorded` because the literal Channel value was not supplied and
  none is inferred. An account Licence ID supplied with the About Excel
  read is not recorded: it is not a support-matrix field.
- The unsupported rows are the roadmap's exclusions or platform
  constraints; they are never counted as tested rows.
