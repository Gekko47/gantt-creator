# Review 3 — paste activity list plan, revision 3

VERDICT: Ship with fixes.
SCOPE: [`plans/paste-activity-list-plan.md`](paste-activity-list-plan.md) revision 3 (743 lines),
checked against the schema, `ExcelGanttRowInserter`, `WindowsClipboardFormatReader`,
`GanttRowValidator`, the ribbon command surface, Excel-DNA 1.9.0 and the Excel 16.0 PIA.
Not reviewed: the preview form's visual layout, and live Excel behaviour of the multi-row insert.
COUNTS: 0 blockers, 5 high, 8 medium, 4 low.

TOP RISK: the silent path can insert an unrelated three-column table with dates, and the only
brake is a status-bar line plus undo.

## Findings

| # | Severity | Where | Issue |
| --- | --- | --- | --- |
| 1 | P1 | plan §6.3 | The fallback "existing `Insert` in a loop" repeats the reverse-order bug §6.1 warns about. |
| 2 | P1 | plan §4.3, §4.7 | Delimiter rules are wrong: "any tab in the first line" and "exactly one delimiter occurs" misread quoted tabs and multi-tab rows. |
| 3 | P1 | plan §4.1 vs §4.7 | HTML precedence contradicts itself: "text absent" versus "text has no delimiter". |
| 4 | P1 | plan §7.2-§7.4 | The silent path has no forced-preview escape and only status-bar feedback; a non-schedule 3-column table inserts silently. |
| 5 | P1 | plan §6.2, §7.1 | `InsertMany` omits the Type-options pass and the empty-body reusable blank row, so it diverges from the single-insert contract. |
| 6 | P2 | plan §6.1 vs §7.4 | Header selection is an anchor in §6.1 but a preview condition in §7.4. |
| 7 | P2 | plan §11, §17 | "Append-only" is no longer true, and decisions 1-3 still describe the superseded design. |
| 8 | P2 | plan §7.1 | `GanttRowDto.RowNumber` is the body-row index, not the clipboard input line. |
| 9 | P2 | plan §6.3, §13, §15 | One probe has two names, 1/10/100/1,000 is not consistent, and key probe cases are missing. |
| 10 | P2 | plan §4.4, §4.6, §7.2 | P6 headers `Actual Start`/`Actual Finish` are not aliases, and `Activity ID` is discarded even in the preview. |
| 11 | P2 | plan §5.2 | `Start == Finish` is always a one-day activity; P6 milestones often export equal dates. |
| 12 | P2 | plan §8 | Undo deletes row by row through the user-facing remove path, with no batch delete or session clear. |
| 13 | P2 | plan §6.2, §7.2 | The application state scope is missing, and the preview does not re-parse on a date-grouping change. |
| 14 | P3 | plan header, §6.4, §12 | Status says revision 2; `Type` round-trip says "chosen type"; date parsing omits the pinned pivot. |
| 15 | P3 | plan §6.2 | `Rows[anchorRow].Resize(N)` needs the PIA's optional-argument form. |
| 16 | P3 | plan §10 | "One multi-row insert" is not true if the probe picks the `ListRows.Add` loop. |
| 17 | P3 | plan §4.5, §11 | "Confirm pastes" and "append-only" language predates the silent lane. |

## Detail

### 1. The fallback loop repeats the bug the plan warns about (P1)

Where: plan §6.3, last paragraph.

What happens: if the bulk insert is refuted, the plan falls back to "the existing `Insert` in a
loop with the reserved-row and outline passes hoisted out of the loop".

Why it matters: §6.1 correctly says "Do not call `Insert` N times: each call re-reads the active
cell". The fallback does exactly that. After the first insert, the active cell is still the
selected row, so the second insert lands directly below it and pushes the first row down. The
pasted order reverses. `DecideParent` also runs per call and may assign a parent to the first
row only.

Proof: [`GetInsertionPosition`](../src/GanttCreator.Office/ExcelGanttRowInserter.cs:441) reads
`Application.ActiveCell` on every call; the single insert does not move the active cell after
the write.

Fix: the fallback must loop the **row-insert primitive** at `anchor + i`, not `Insert`. Hoist
the fill/border/height/outline passes exactly as the bulk route does.

### 2. The delimiter rules are wrong (P1)

Where: plan §4.3 and §4.7.

What happens: §4.3 says "Any tab in the first non-empty line → TSV". §4.7 says "Exactly one of
tab, comma or semicolon occurs outside quotes".

Why it matters: a CSV whose first description contains a quoted tab is misdetected as TSV. A
normal TSV has many tabs, so "exactly one" is not the rule the implementation needs. A tabular
paste with commas inside descriptions is also normal and must not become "ambiguous".

Fix: choose the first candidate delimiter (tab, then comma, then semicolon) that yields a
consistent 2-3 field table on **every** data row, ignoring delimiters inside quotes. A
lower-priority delimiter is not a candidate once a higher-priority one yields a consistent
table. State that rule once, in §4.3 and §4.7.

### 3. HTML precedence contradicts itself (P1)

Where: plan §4.1 bullet 3 versus §4.7 row `CF_HTML`.

What happens: §4.1 uses HTML when text is "absent or has no tab/comma/semicolon"; §4.7 requires
"text/plain is absent".

Why it matters: a browser or Google Sheets copy can put a non-tabular text/plain payload beside a
valid HTML table. The implementation cannot satisfy both rules. It either skips a usable table or
parses the rendered text as data.

Fix: one rule: use `CF_UNICODETEXT` when it yields a consistent table under finding 2; otherwise
use `HTML Format` when its header and fragment validate. "Text is present but not tabular" is not
a reason to refuse HTML.

### 4. The silent path has no escape and weak feedback (P1)

Where: plan §7.2-§7.4.

What happens: one ribbon button silently inserts whenever the high-confidence rules pass; the
only feedback is a status-bar line and the undo command.

Why it matters: a three-column table with dates from any source (a meeting list, an invoice
export, a web page) matches the structural rules. The command cannot know intent. Silent insertion
of schedule rows is a data-integrity risk, and a status-bar line is easy to miss, especially for
screen-reader users.

Proof: the rules in §4.7 are structural only; they carry no source signal. `RibbonStatusBar.Warn`
writes to the status bar ([`RibbonStatusBar`](../src/GanttCreator.AddIn/RibbonStatusBar.cs:19)).

Fix: keep the silent default, but add:

- a split button whose menu carries **Paste with preview...** (force the dialog) beside the
  silent primary;
- a screentip that says the action may add rows without a dialog and that **Undo paste**
  reverses it;
- a status-bar summary that names the count and the first inserted row, and is mirrored in the
  ribbon's accessible text;
- the undo command enabled and reachable by keyboard immediately after the paste.

No modal is added, so the silent requirement holds.

### 5. `InsertMany` omits two single-insert obligations (P1)

Where: plan §6.2, §7.1.

What happens: the batch obligations cover protection, anchor, insert, fill/border, matrix,
height, reserved rows, outline and proxy release. They omit:

1. `ITypeOptionsMaterialiser.EnsureCurrent()`, which the single insert calls after the write and
   rolls the row back when it fails;
2. `GetReusableInitialBlankRow`, which the single insert uses when the body is empty so the first
   insert does not leave a trailing blank row.

Why it matters: the requirement is to reuse the Add Entity path. A batch that skips the Type
options can leave the Type dropdown stale after inserting rows. A batch that ignores the reusable
blank row changes the empty-table result and can leave a blank row inside the table. The single
insert treats a Type-options failure as `TypeOptionsUnavailable` with a rollback
([`ExcelGanttRowInserter`](../src/GanttCreator.Office/ExcelGanttRowInserter.cs:350)); the batch
must do the same for all N rows or call it before the insert.

Fix: call `EnsureCurrent()` **before** the matrix write so a failure mutates nothing, or roll
back the N-row range on failure. Handle the reusable blank row as the first destination when the
body is empty. Add both to the probe.

### 6. Header selection is contradictory (P2)

Where: plan §6.1 versus §7.4.

What happens: §6.1 says `GetInsertionPosition` returns `1` when the header is selected; §7.4 says
the silent path requires "the active cell is a body row".

Why it matters: two implementers will build different behaviour for the same click. The single
insert supports a header anchor, so the quick path can too, but the plan must choose.

Fix: allow the header as a valid anchor (insert at the top of the body) and say so in §7.4, or
route a header selection to the preview and remove it from the silent anchor list. Recommend the
first: it matches the Add Entity rule and is predictable.

### 7. "Append-only" and three decisions are stale (P2)

Where: plan §11 and §17.

What happens: §11 says "Append-only"; §17 decisions 1-3 still say `Type` is supplied by the
command, placement is append-only, and ambiguous dates are a day-first policy choice.

Why it matters: revision 3 changed all three. A reader who follows §11 or §17 will build the
superseded design.

Fix: change §11 to "Insert-only: no existing row is overwritten, reordered, or re-parented".
Rewrite decisions 1-3: `Type` is classified; placement is below the selection with append as the
fallback; ambiguous dates route to the preview and are never guessed.

### 8. `RowNumber` is not the input line (P2)

Where: plan §7.1.

What happens: the plan says the validation issue's `RowNumber` lets the preview name the clipboard
input line.

Why it matters: [`GanttRowDto.RowNumber`](../src/GanttCreator.Core/GanttRowDto.cs:101) is the
one-based **body** row index; [`GanttValidationIssue.RowNumber`](../src/GanttCreator.Core/GanttValidationIssue.cs:9)
copies it. It has no relationship to the clipboard line, especially after headers and blanks are
skipped.

Fix: the parser result carries an `InputLineNumber` per row and the preview displays that. Do not
derive it from `RowNumber`.

### 9. Probe name and cases are inconsistent (P2)

Where: plan §6.3, §13 R2.11h, §15.

What happens: §6.3 names `scripts/probe-bulk-row-append.ps1`; §13 and §15 name
`scripts/probe-paste-multirow-insert.ps1`. §6.3 times 1/100/1,000; §10, §13 and §15 use
1/10/100/1,000.

Why it matters: one probe cannot be run from two names, and the missing 10-row case hides the
fixed-cost versus per-row-cost knee.

Fix: one name, one matrix. Add probe cases for the Type-options survival, the empty-body reusable
blank row, the header anchor, the `Resize` header/overlap constraint, and table validation after
growth.

### 10. P6 headers and `Activity ID` (P2)

Where: plan §4.4, §4.6, §7.2.

What happens: the aliases cover `start`/`finish` but not `planned start`, `planned finish`,
`actual start` or `actual finish`. `Activity ID` is left blank everywhere; extra columns are
ignored in the preview.

Why it matters: a P6 export with `Activity ID, Activity Name, Actual Start, Actual Finish` has
four columns and non-matching header aliases, so it always falls back to the preview and even
there the ID is discarded. That is the export the feature is explicitly aimed at.

Fix: add the four aliases. In the preview, map a header alias `activity id` to the existing
`Activity ID` authoring column; the quick path still uses 2-3 columns and leaves it blank. Add
the alias and the mapping to R2.11a/e and the tests.

### 11. Equal start and finish (P2)

Where: plan §5.2.

What happens: `Start == Finish` with both cells present is a one-day activity.

Why it matters: P6 milestones commonly export equal start and finish dates. If those rows stay
activities, the chart draws a one-day bar instead of a diamond. The rule follows the letter of
the request ("single date rows are milestones"), but it needs an explicit product decision
because the data source is P6.

Fix: add a decision: keep equal dates as activities, or classify equal dates as milestones when
neither date carries an `A` marker (and as-built when either does). Do not decide silently in
code.

### 12. Undo is row-by-row through the user path (P2)

Where: plan §8.

What happens: undo "deletes through the existing row-delete path" and "does not re-prompt".

Why it matters: the existing path is [`RemoveCommand`](../src/GanttCreator.AddIn/RemoveCommand.cs:6),
which confirms and re-homes children per row. Calling it N times rebuilds the outline and chart N
times, and its confirmation is exactly what the plan wants to avoid. The plan also does not say
the session is cleared after a successful undo.

Fix: call the Office parent/child mutator directly, delete the recorded N-row range in one
operation where the host allows it, hoist the outline/refresh pass, clear the session on success,
and test a second undo invocation as a no-op.

### 13. State scope and preview re-parse (P2)

Where: plan §6.2, §7.2.

What happens: the batch runs inside the chart protection window, but the plan does not mention
the five-setting application state scope. The preview's date-grouping choice is described, but
not the re-parse it triggers.

Why it matters: ADR-0020 requires `ScreenUpdating`, `EnableEvents`, `DisplayAlerts`, status bar
and selection to be saved and restored around a command's writes. A multi-row paste is a long
write; it must run inside the existing `IApplicationStateScope`. Changing the date grouping
changes every parsed date, the validation result and the counts; a preview that does not
re-parse will show stale rows and paste the wrong interpretation.

Fix: name `IApplicationStateScope` and the protection window in §6.2/§7.3. In §7.2, state that a
date-grouping change re-runs normalise, classify, validate and summary, and that `Paste` is
disabled when zero rows are valid. Show the placement in the preview ("below row 7" or "append").

### 14-17. Documentation consistency (P3)

- The status line still says "revision 2"; change it to revision 3.
- §6.4 says `Type` round-trips "the chosen type"; revision 3 writes a per-row classified type.
- §12 says `DateOnly.TryParseExact` with invariant culture; it must name the cloned invariant
  culture with `TwoDigitYearMax = 2029`.
- §6.2's `Rows[anchorRow].Resize(N)` should note the PIA's optional-argument form
  (`Resize(N, Type.Missing)`) as the existing adapter does for `Insert`.
- §10 says "one multi-row worksheet insert"; if the probe picks the `ListRows.Add` loop, the table
  growth is N calls. Say "one worksheet-row insert; table growth is one `Resize` or the probed
  loop".
- §4.5/§11 say "Confirm pastes" and "append-only"; both predate the silent lane.

## Platform claims

| Claim | Evidence | Status |
| --- | --- | --- |
| `ListObject.Resize` inserts and moves no cells; header stays; range must overlap and hold one data row | Microsoft Learn, `ListObject.Resize` | fact |
| CF_HTML is UTF-8, byte offsets, `StartHTML`/`EndHTML` may be `-1`, header lines CRLF/LF/CR | Microsoft Learn, HTML Clipboard Format | fact |
| `Range.Resize(RowSize, ColumnSize)`, `Range.RowHeight`, `Range.Value2` | Microsoft Learn, `Range.Resize`; PIA reflection | fact |
| `ListRows.Add` is one row per call; `Application.OnUndo(string,string)` exists | PIA reflection, `Microsoft.Office.Interop.Excel.dll` 16.0.0.0 | fact |
| `ExcelCommandAttribute` exists; no `[ExcelCommand]` in `src/` | Excel-DNA 1.9.0 XML/assembly; search | fact |
| The current clipboard reader lacks `GetClipboardData`/`GlobalLock`/`GlobalSize`/`GlobalUnlock` | [`WindowsClipboardFormatReader`](../src/GanttCreator.Office/WindowsClipboardFormatReader.cs:284) | fact |
| The single insert calls `ITypeOptionsMaterialiser.EnsureCurrent` and rolls back on failure | [`ExcelGanttRowInserter`](../src/GanttCreator.Office/ExcelGanttRowInserter.cs:350) | fact |
| The single insert reuses an initial blank row when the body is empty | [`GetReusableInitialBlankRow`](../src/GanttCreator.Office/ExcelGanttRowInserter.cs:602) | fact |
| `OnUndo` accepts an XLL macro name | Not provable from metadata | unknown — spike only |

## What revision 3 gets right

- The identity-based undo, the single-anchor placement and the multi-row insert shape are the
  correct response to the measured single-row behaviour.
- The CF_HTML rules now match Microsoft's documented UTF-8 byte-offset format.
- The P6 marker and the activity/milestone table are deterministic and match the requested
  mapping, with the start-only marker correctly downgraded to a warning.
- `ListObject.Resize` is described with its real constraint: it adopts rows, it does not create
  them.
- The plan keeps the preview for low confidence and keeps the silent path free of human mapping.

## Questions

- Should `Start == Finish` be a milestone for P6 exports (finding 11)?
- Should a header selection insert at the top of the body, or open the preview (finding 6)?
- Should the preview map `Activity ID`, or stay strictly name/start/finish (finding 10)?
- Is a one-column paste an error, or a preview with all rows invalid? The plan currently implies
  the latter; the preview cannot add a missing date.

## Revision 4 status

All findings in this review are applied to
[`plans/paste-activity-list-plan.md`](paste-activity-list-plan.md): one delimiter rule, one HTML
precedence rule, the forced-preview menu, the Type-options and empty-body obligations, the header
anchor, P6 aliases and `Activity ID`, batch undo, the state scope, the probe naming and cases, and
the documentation consistency fixes. The four questions are resolved in §17 of the plan.

## Revision 5 delta

Applied the owner's direction on the proposals:

- `Activity ID` is a 3- or 4-column option when the header maps it; duplicates are allowed and
  produce no warning.
- Paste profiling (P6/Generic) and P6 header/preamble parsing are first-class; conflicting
  signals open the preview.
- Blank rows default to `Spacer`; footer rows default to `Ignore`; P6 WBS rows default to
  `Spacer`. The preview exposes `Spacer`/`Ignore` and, for a dated WBS row, `Activity`.
- BOM is stripped; localised month names open the preview.

NEXT: the plan is implementation-ready; the remaining work is the Step 0 probe and the R2.11
work-item file.
