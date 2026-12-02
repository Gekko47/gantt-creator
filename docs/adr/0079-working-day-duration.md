# ADR-0079 — Duration display in calendar or working days, with a workbook working calendar

- **Status**: Accepted 2026-12-02. Slices 1–3 are implemented and green (the Core calendar
  and mode, the schema-33 settings addition, the refresh integration and the
  zero-working-day warning); the ribbon split button and the Work day settings form are the
  owed UI slice and are tracked in the work item.
- **Work item**: [`docs/work-items/R5.25-duration-working-days.md`](../work-items/R5.25-duration-working-days.md)
- **Supersedes**: nothing. **Amends**: R4.7F / ADR-0029 D6 (the `Duration` display rule).
- **Related**: ADR-0007 (settings contract), ADR-0016 (date display format), ADR-0029
  (schema versioning), ADR-0073 (additive settings repair), ADR-0078 (chart-scoped settings).

## Context

`Duration` is a visible, locked, engine-written table column introduced by R4.7F and defined as
an **inclusive calendar-day** count (`Finish.DayNumber - Start.DayNumber + 1`) written as text
and never used for geometry. Nothing in the product currently models a working calendar, and
ADR-0029 D6 explicitly recorded that "working duration" was not implemented because no calendar
existed.

Construction schedulers normally express duration in working days and need regional public and
bank holidays excluded. The owner asked for a ribbon control that switches the displayed
duration between calendar days (`n c/d`) and working days (`n w/d`) and a form that edits the
working week (default Monday–Friday) and a custom holiday list, with the calendar shared by
every chart sheet in the workbook.

## Decision

1. **The `Duration` display text gains a unit suffix.** Calendar mode writes `"{n} c/d"`, working
   mode `"{n} w/d"`. One space, lowercase, invariant integer, no thousands separator, no
   pluralisation, English in v1. Point entities keep `-`; `Splitter`/`Spacer` stay blank. Bare
   numbers are retired, so every `Duration` cell rewrites on the first pass after upgrade.
2. **Counting is inclusive of both endpoints.** `Start` and `Finish` both count. Binding
   examples: Monday→Monday `1 c/d` / `1 w/d`; Monday→Wednesday `3 c/d` / `3 w/d`;
   Friday→Monday `4 c/d` / `2 w/d`.
3. **Working mode counts only days that are in the working week and not a listed holiday.**
   A non-working endpoint simply does not count and the duration is still produced. A span
   containing no working day is `0 w/d`.
4. **A holiday on a day that is not a working day is ignored.** It is stored and listed; it has
   no effect while that day is non-working, and becomes effective if the pattern later makes that
   day working.
5. **The working week and holiday list are workbook-global.** They are stored as two settings
   rows in `tblGanttSettings` on the VeryHidden `_GanttCreatorConfig` worksheet — the only
   workbook-scoped home, and content the invariant permits (versioned settings and configuration
   metadata). No visible sheet, schedule row, description, geometry date, shape, calculation or
   log entry holds the calendar.
6. **The display mode is per chart.** It is stored as `DurationMode` in `tblGanttChartSettings`
   for a non-default chart, and in the global `tblGanttSettings` for the default chart, resolved
   through the single overlay rule (ADR-0078 D7). Every other ribbon setting already behaves this
   way.
7. **Storage format is culture-invariant and canonical.** `WorkingDays` is an ordered set of
   invariant three-letter tokens (`Mon`…`Sun`); `WorkingHolidays` is a comma-separated list of
   ISO `yyyy-MM-dd` dates, ascending, de-duplicated, capped at 512. Display uses the workbook's
   `DateDisplayFormat` (ADR-0016).
8. **The parse is strict and refusing.** A bad mode token, a bad day token, a bad date, a
   duplicate, an unsorted list, an empty working week or an over-cap list is a blocking
   configuration error naming the key and the remedy. It never defaults silently to Mon–Fri,
   because a silent different calendar would change every duration in the workbook.
9. **A `0 w/d` span is a non-blocking warning.** It raises one `GanttValidationIssue`
   (`Field = "Duration"`, code `DurationNoWorkingDays`, severity `Warning`), which paints the
   `Duration` cell amber through the existing highlight reconcile, appears in the Warnings panel
   and writes the cell note. It never changes the value and never blocks the pass.
10. **Geometry is unchanged.** Bars keep the inclusive calendar-day width, the time scale and
    the plot range are calendar-based, and no renderer recomputes a duration. Only the cell text
    and the exported panel text change.
11. **The export follows the cell verbatim.** `GanttEvent.DurationText` is the worksheet text and
    `PanelRowProjection` reproduces it, so the editable copy, PNG and PowerPoint panel cannot
    disagree with the live cell.
12. **Schema 32 → 33 with three appended keys** (`DurationMode`, `WorkingDays`,
    `WorkingHolidays`), which qualifies for the additive in-place repair (ADR-0073). R11.2 had
    retired three settings keys, so the appended three return the table to 32 keys and **both
    contract anchors are unchanged** (`ConfigAnchor` stays A104 with its blank row 103,
    `ChartSettingsAnchor` stays A112). The catalogue hash is re-pinned. No `tblGanttData`
    column changes.
13. **One settings write per commit**, through the existing settings writer on its in-place path
    (R5.24), guard-first, inside one application-state scope, with `finally` restore. A
    settings-only commit does not restore the ribbon tab; the coalesced refresh that follows
    does.
14. **The form is a modal WinForms dialog** on the Excel STA thread, with OK/Cancel. Cancel
    mutates nothing and builds no request; a refused write is reported and keeps the stored
    calendar.

## Alternatives considered

- **Numeric value with a custom number format (`0" c/d"`).** Rejected: `Duration` is already text
  and the export reproduces the cell text, so a number format would introduce a second text
  authority and a renderer change. It would also change the sort semantics without a user need.
- **Skipping weekends in bar geometry and the time scale.** Rejected: it changes the time scale,
  the label-fit ladders, the plot geometry and the export contract, and it is not what was asked
  for.
- **A dedicated `tblGanttHolidays` table with holiday names.** Rejected for v1: names are
  decorative, and a new contract table means a new anchor, writer, reader and repair surface.
  If names are required later, that is a separate ADR and schema row.
- **Per-row or per-resource calendars.** Rejected: no resource model exists, and one workbook
  calendar matches the stated requirement.
- **A fail-open default to Mon–Fri on an unreadable calendar.** Rejected: silently changing
  every duration is worse than refusing and naming the bad cell.
- **Warning on a non-working endpoint.** Rejected: the count is still correct and the value is
  self-explanatory; only a zero-working-day span is warned.

## Consequences

- Every `Duration` cell in an upgraded workbook is rewritten on its next pass. The change is
  intended and visible, and a workbook opened without the add-in still reads `5 c/d`.
- Text sort order applies to the column, as it already did.
- A corrupt calendar cell blocks the refresh with an actionable message until it is corrected;
  that is deliberate.
- The duration plan is computed before the validation report so its warning can join the single
  highlight and note pass. The write itself stays at step 7 and its result is unchanged.
- Two new Core value types and one new validation code enter the contract; the entity guide's
  duration rule and the architecture settings table must be amended in the same change.
- A golden baseline containing a `Duration` cell moves, and must move in its own reviewed commit.

## Compliance

- No new production dependency, no Office permission, no network or external data source.
- The calendar is workbook data, not code-owned catalogue content; it is excluded from the
  catalogue hash apart from the keys themselves, which are part of the settings contract.
- Deterministic identifiers, ordering, culture, time and rounding; `DateOnly` arithmetic only.
