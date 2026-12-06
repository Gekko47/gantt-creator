# ADR amendments for R5.26 — exact text and anchors

Apply these in phase 8, **with** the behaviour commit that makes them true, not before. Line numbers
are the 2026-12-06 baseline; re-read the quoted anchor before editing. Every amendment is additive
except the three ADR-0055 statements that the new behaviour makes false.

---

## 1. `docs/adr/0055-add-in-owned-sheet-protection.md`

### 1.1 Clause 2 — the marker is intent, not proof

**Anchor** (line 47-49):

> 2. **Ownership is recorded in the workbook** as the `ProtectGanttSheet` setting (schema version
>    **22**). The key is both the ownership record and the user's switch: `FALSE` means the add-in
>    neither protects nor re-protects, and the sheet behaves exactly as it did before.

**Replace the opening sentence** "The key is both the ownership record and the user's switch:" with:

> The key is the user's switch and the record of intent: `FALSE` means the add-in neither protects
> nor re-protects, and the sheet behaves exactly as it did before. The key alone is **not** proof
> that the protection currently on the sheet is the add-in's — the successful release-and-protect in
> clause 3 is that proof.

### 1.2 Clause 3 — establish ownership on open and on chart entry

**Anchor** — the paragraph ending at line 62:

> ... and in the second case the existing, actionable `TargetProtected` refusal is kept rather than
> replaced by a host error halfway through a write.

**Insert a new paragraph immediately after it:**

> Ownership is also established when the add-in re-applies protection on workbook activation or on
> entry to a chart sheet. When the workbook's `ProtectGanttSheet` marker is `TRUE` and the sheet is
> protected, the add-in reads the state, releases the sheet, re-applies its own
> `Protect(DrawingObjects, Contents, UserInterfaceOnly)` with no password, and **only then** records
> arming and ownership. A release the host refuses (a password this add-in does not have) records
> nothing and keeps the actionable `TargetProtected` refusal. A protect the host refuses records
> nothing. The marker is the user's switch, not proof; the successful release-and-protect is the
> proof. The same rule gates the refresh's arming path: a refused release never marks the chart
> armed, so ownership is never claimed over protection the add-in cannot release.

### 1.3 Clause 4 — no shape-lock sweep on open

**Anchor** (line 72-74):

> ... because `ListOwned` runs on every refresh and reading `Locked` once per shape per pass would
> cost more than the write it avoids. `Shape.Locked` is a `Boolean` on this PIA, not an `MsoTriState`.

**Append one sentence:**

> The open-time reconcile deliberately does **not** sweep: `Locked` persists in the saved file, and
> the sweep remains the refresh path's one-time back-fill, not a per-open host read of every owned
> shape.

### 1.4 Clause 5 — the reconcile is the second arming path

**Anchor** — the first bullet of clause 5 (line 79-82):

> - **Arm once per session** (`WorksheetProtectionArming`): read the state → release if protected →
>   lock the owned shapes → record the arming. It ends with the sheet **released**, because
>   protecting here would stop the first write the arming exists to enable.

**Append one paragraph below the bullet, before the "Write inside the window" bullet:**

> The open-time reconcile is the second arming path and has the opposite end state: because it runs
> with no write phase to enable, it releases and immediately re-protects, then records the arming.
> Both paths are success-gated; neither records arming after a refused release, and the reconcile
> additionally records nothing after a refused protect.

### 1.5 Measured-host paragraph — narrow the pre-refresh refusal

**Anchor** (line 154-156):

> Two further facts from the same run: a workbook protected by an earlier session refuses a command
> that runs before the first refresh (`TargetProtected`), because ownership is only established by a
> refresh; and the "out of range" message names no cause, so the log line matters more than the text.

**Replace the first clause** with:

> Two further facts from the same run: a command that runs on a workbook protected by an earlier
> session refuses `TargetProtected` when the open-time reconcile cannot adopt that protection — the
> marker is `FALSE`, the configuration is unreadable, no chart is active, or the host refuses the
> release (typically a password) or the protect; and the "out of range" message names no cause, so
> the log line matters more than the text. A workbook whose marker is `TRUE` and whose sheet the
> add-in can release is adopted on activation or on first entry to the chart, so its first command
> no longer waits for a manual Refresh.

### 1.6 Consequences — replace the reopen bullet

**Anchor** (line 177-179):

> - Losing `UserInterfaceOnly` on reopen is silent; the recovery is the next refresh, so a workbook
>   opened and never refreshed stays fully protected. Accepted: that is the desired user-visible
>   state.

**Replace the whole bullet with:**

> - Losing `UserInterfaceOnly` on reopen is silent. When `ProtectGanttSheet` is `TRUE` and the
>   release succeeds, the add-in re-applies protection and claims ownership on workbook activation
>   and on entry to a chart sheet, so the first command needs no manual Refresh. A workbook whose
>   marker is `FALSE`, whose configuration is unreadable, whose active sheet names no chart, or
>   whose protection cannot be released stays fully protected, and its commands refuse
>   `TargetProtected` until an explicit Refresh (or until the user enters the chart, which
>   reconciles it).

### 1.7 Consequences — state the passwordless-adoption ruling

**Anchor** — the bullet at line 174-175:

> - A user who protects the sheet themselves with "protect shapes" but without our marker still
>   gets `SheetProtected`: we only authorise protection we can prove we own.

**Insert a new bullet immediately after it:**

> - Open-time adoption of **passwordless** protection is intended. A user who protects the sheet by
>   hand for the session and saves it, with the workbook's marker left at its default `TRUE`, gives
>   the add-in a release it can perform; the add-in re-applies its own `Protect` arguments and claims
>   ownership, because this feature is accident protection, not a security boundary (clause 1). A
>   sheet protected with a password is **never** adopted: the release is refused, nothing is
>   claimed, and the `TargetProtected` refusal is kept.

---

## 2. `docs/adr/0011-config-safe-repair-policy.md`

**Anchor** — the first decision bullet (line 7):

>   - Repair is an explicit **Repair configuration** command. It is never run on workbook open,
>     normal cell edits, Type changes, or Validate.

**Insert a new bullet immediately after it:**

>   - Reading `ProtectGanttSheet` and re-asserting the add-in's own worksheet protection on workbook
>     activation or chart entry is **not** a configuration repair. It writes no configuration row,
>     creates, deletes and renames nothing, and leaves the VeryHidden configuration worksheet
>     untouched. It is ADR-0055's protection lifecycle, not the repair pipeline.

---

## 3. `docs/adr/0058-ribbon-tab-context-and-active-sheet-gating.md`

**Anchor** — append a new dated section at the end of the file, after the
"Amendment — 2026-11-28: a settings-only command does not restore the tab" section (line 125).

**Append:**

> ## Amendment — 2026-12-06: entering a chart also reconciles its protection
>
> Entering a chart sheet may re-assert that sheet's protection under ADR-0055's open-time reconcile
> (R5.26). This is the one worksheet write the activation path performs. It is still **not** a
> render: no scene is built, no shape is created, moved or deleted, no automatic refresh is
> scheduled, and the add-in tab activation rule is unchanged. A workbook opened on a non-chart sheet
> performs no protection write until the user enters a chart sheet, and a multi-chart workbook
> touches only the chart that was entered.

---

## 4. `docs/adr/0078-multi-chart-sheets.md`

**Anchor** — the end of D7 (line 94-96):

> **D7 — Session state is keyed by chart.** The shape-delta cache, protection arming and protection
> ownership are keyed by `ChartId`; the workbook-scoped highlight name gains the chart id for
> non-default charts and keeps its current name for the default chart.

**Append one sentence to D7:**

> Arming at open is per chart: a workbook opened on a non-chart sheet arms a chart when the user
> first enters it, not every chart at open, and ownership is recorded for exactly the chart whose
> sheet was released and re-protected (R5.26).

---

## 5. Cross-checks after applying

- `rg "the recovery is the next refresh" docs/` returns no match.
- `rg "because ownership is only established by a refresh" docs/` returns no match.
- `rg "The key is both the ownership record and the user's switch" docs/` returns no match.
- `docs/adr/0055...` clause 3 and the consequences no longer promise a manual Refresh as the only
  recovery, and they explicitly say a password-protected sheet is never adopted.
- `docs/adr/0011...` still says repair is never run on open; the new bullet distinguishes protection
  re-assertion from repair.
- `docs/adr/0058...` still says a sheet change renders nothing; the new amendment names the one
  protection write and keeps the no-render rule.
- `docs/adr/0078...` D7 still says session state is keyed by chart; the new sentence states the
  open/entry granularity.
- `pwsh -NoProfile -File scripts/check-md-links.ps1` and
  `pwsh -NoProfile -File scripts/check-cline-skills.ps1` pass. The `.cline` skills are generated from
  `docs/`; if any skill claims the next refresh is the only recovery, update the canonical doc and
  run `pwsh -NoProfile -File scripts/sync-cline-skills.ps1` rather than hand-editing `.cline`.
