# Plan — paste activity lists into `tblGanttData`

Status: revision 6 — proposal for owner review. No production code changed.

Revision 2 folds in the findings from
[`plans/paste-activity-list-plan-review.md`](paste-activity-list-plan-review.md): identity-based
undo, quoted-field parsing for every delimiter, the CF_HTML header, trailing-column trimming,
a ribbon-first undo design, a restricted type list, draft-only validation, a pinned year pivot,
wider date coverage, single-authority clipboard code, the named bulk-resize API, live-range
matrix width, the extracted post-insert pass, and selection after paste.

Revision 3 adds the silent quick-paste lane (§1.3, §4.7, §7.4), the P6 `A` marker (§5.1), the
automatic activity/milestone classification (§5.2), placement below the selected row through
the Add Entity anchor (§6.1), the multi-row insert shape (§6.2), the P6 and performance probes
(§13, §15), and the platform-claim corrections from the installed assemblies and current
adapters (§2, §12).

Revision 4 applies review 3: one delimiter rule, one HTML precedence rule, a forced-preview
escape beside the silent primary, the Type-options and empty-body obligations, the header
anchor, P6 header aliases and `Activity ID` mapping, batch undo, the application state scope,
and the probe naming and cases.

Revision 5 adds paste profiles, the 4-column `Activity ID` option, P6 preamble/header parsing,
and the blank/footer/WBS row-kind options. Duplicate `Activity ID` values are explicitly
allowed.

Revision 6 applies review 5: the `get_Resize` PIA accessor, WBS and footer detection rules,
Spacer row heights, column-wide trailing trimming, the TypeOptions delete/add sequence with
`Formula1`, the refresh-orchestrator handoff, the ribbon wiring, the verified PIA signatures,
and explicit Step 0 / `OnUndo` acceptance and regression checks.

## 1. Verdict

The feature is technically feasible with the existing architecture and **no new dependency**.
The work is not a single change: it is a new Core parsing/validation capability, a clipboard
payload reader over the existing Win32 seam, a bulk row-append adapter that survives its own
probe, a WinForms preview/confirmation dialog, and a custom undo path because COM writes do
not enter Excel's undo stack.

Two premises in the request need correcting before any implementation.

### 1.1 Corrected premise — there is no three-column activity schema

`tblGanttData` is one 18-column table shared by every entity type
([`GanttTableSchema.Default`](../src/GanttCreator.Core/GanttTableColumns.cs:316)). Five columns
are user-authoring
([`GanttColumnAccess.Authoring`](../src/GanttCreator.Core/GanttTableColumns.cs:31)); `Duration`
is visible but engine-owned; the remaining twelve are hidden engine columns.

| Column | Paste value |
| --- | --- |
| `Type` | classified from the parsed row in the quick path (§5.2), or chosen in the preview — never pasted |
| `Activity ID` | written when the header maps `activity id` and the column is included (3- or 4-column option); otherwise blank. Duplicates are allowed. |
| `Description` | pasted |
| `Start` | pasted |
| `Finish` | pasted |
| `Duration` | engine-owned; never pasted; written on Refresh |
| `Id`, `LaneId`, `StackIndex`, `ParentId`, `SiblingOrder`, `StyleKey`, `LabelPosition`, `DateLabelPosition`, `FillColour`, `StrokeColour`, `Visible`, `SortOrder` | engine columns; `Id` and `StyleKey` from [`GanttRowDefaults.Build`](../src/GanttCreator.Core/GanttRowDefaults.cs:37), the rest blank |

There is no WBS, percent-complete, calendar, progress, cost, resource or activity-code column.
P6 fields of those kinds are **not imported** by this feature; importing one would need a schema
ADR. `Spacer` is a row type, not a column.

So the paste is a **two-to-four-column projection onto five authoring columns**, not a schema
change. No column is added, so `GanttSchemaVersion` does not move.

Consequence: **a pasted row cannot be valid without a `Type`.** `UnknownType` is a blocking
validation error ([`GanttValidationCodes.UnknownType`](../src/GanttCreator.Core/GanttValidationCodes.cs:16)).
The command must therefore supply or classify the type. The quick path classifies
`As-Planned`/`As-Built` activity or milestone from the parsed dates (§5.2); the preview lane
offers the same classification per row with an override, restricted to types whose default
scaffold is valid with no `ParentId` (§7.2). Accepting a `Type` column from the clipboard is
excluded from this plan; it would need its own validation evidence (the R2.9 note already
records that paste can bypass data validation).

### 1.2 Corrected premise — Excel's undo stack does not cover this

`docs/03-ROADMAP.md:131` states the ruling: *COM-driven edits do not enter Excel's undo stack.*
Ctrl+Z will not remove rows this add-in writes. Undo must be designed, not inherited (§8).

Undo must also key on row identity, not row position. `GanttRowId` exists precisely because
inserting and moving rows never rewrites a surviving row's identifier; an index-based undo would
delete the wrong rows after a later insert. See §8.

### 1.3 Requirement — a silent quick paste path

The command has two lanes:

- **Quick paste (default).** When the clipboard is a high-confidence 2-, 3- or 4-column
  activity list — name plus start and finish, name plus one date, or `Activity ID` plus name
  and dates — the command inserts directly below the selected table body row **without showing
  a preview** and without asking the analyst to map columns. It uses the detected paste
  profile's row-kind defaults (P6 or Generic). The status bar reports the count when it is
  visible (best-effort, §7.4) and the identity-based undo command is armed.
- **Guided paste (fallback).** Low confidence, an ambiguous column count or profile, an
  unparseable or ambiguous date, both planned and actual date sets, a row that fails
  validation, or no usable table selection opens the existing preview dialog with the parsed
  best guess and the profile/row-kind options; nothing is written until the analyst confirms.

"High confidence" is a closed rule set, not a heuristic score (§4.7). The quick path is silent
only when every rule passes; one failed rule routes to the preview.

## 2. Evidence used

| Fact | Source |
| --- | --- |
| 18-column schema, 5 authoring columns, date columns `Start`/`Finish` | [`GanttTableColumns.cs`](../src/GanttCreator.Core/GanttTableColumns.cs:316) |
| `Type` and `Id`/`StyleKey` defaults are built by name, not position | [`GanttRowDefaults.cs`](../src/GanttCreator.Core/GanttRowDefaults.cs:37) |
| Validation is pure and authoritative; it already models start-after-finish, unknown type, duplicates | [`GanttRowValidator.Validate`](../src/GanttCreator.Core/GanttRowValidator.cs:40) |
| The clipboard port only **enumerates formats**; no payload is read today | [`IClipboardFormatReader`](../src/GanttCreator.Office/IClipboardFormatReader.cs:69), [`WindowsClipboardFormatReader`](../src/GanttCreator.Office/WindowsClipboardFormatReader.cs:39) |
| Clipboard open is already polled against a deadline with a typed failure, no sleeps | [`WindowsClipboardFormatReader`](../src/GanttCreator.Office/WindowsClipboardFormatReader.cs:76) |
| Row insertion is one row at a time, with protection-first, padding-row, reserved-row and outline obligations | [`IGanttRowInserter`](../src/GanttCreator.Office/IGanttRowInserter.cs:6), [`ExcelGanttRowInserter.Insert`](../src/GanttCreator.Office/ExcelGanttRowInserter.cs:79) |
| Insert refusals are typed and distinguish "nothing happened" from "row exists but incomplete" | [`GanttRowInsertOutcome`](../src/GanttCreator.Office/GanttRowInsertOutcome.cs:80) |
| Tables are bulk-read by `Value2` matrix and converted in Core types | [`ExcelGanttTableReader`](../src/GanttCreator.Office/ExcelGanttTableReader.cs:408) |
| Dates from cells are `double`/`DateTime` only; text dates are not parsed by the reader | [`ExcelDateSystemConverter.TryConvertDate`](../src/GanttCreator.Core/ExcelDateSystemConverter.cs:15) |
| The invariant date formats are `dd/MM/yyyy` and `dd-MMM-yy` | [`GanttDateFormatting`](../src/GanttCreator.Core/GanttDateDisplayFormat.cs:40) |
| Auto-refresh already coalesces multi-cell pastes into one render | [`GanttRefreshScheduler`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:45) |
| Commands are thin translations over typed outcomes | [`AddRowCommand`](../src/GanttCreator.AddIn/AddRowCommand.cs:11) |
| The Data group is where the new command belongs | [`Ribbon.xml`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:20) |
| WinForms is already the dialog stack; no new dependency | [`GanttCreator.AddIn.csproj`](../src/GanttCreator.AddIn/GanttCreator.AddIn.csproj:31) |
| No existing work item owns pasting activity lists | `docs/work-items/` search |
| Row delete has a confirmation opt-out pattern to reuse carefully, not blindly | [`ConfirmationSession`](../src/GanttCreator.AddIn/ConfirmationSession.cs:27) |
| `Application.OnUndo(string, string)` and `OnRepeat` exist | Reflection over `Microsoft.Office.Interop.Excel.dll` 16.0.0.0 from `exceldna.interop` 16.0.0 |
| `Range.EntireRow` and `Range.Insert(object, object)` exist | Reflection over the same PIA |
| Excel-DNA 1.9.0 names `ExcelCommandAttribute`; no `[ExcelCommand]` exists in `src/` | `ExcelDna.Integration.xml` 1.9.0 plus a `search_files` for `ExcelCommand` |
| The clipboard native surface is private to `WindowsClipboardFormatReader` | [`WindowsClipboardFormatReader`](../src/GanttCreator.Office/WindowsClipboardFormatReader.cs:284) |
| The current clipboard reader declares open/close/enumerate/name/register only; it has no `GetClipboardData`, `GlobalLock`, `GlobalUnlock` or `GlobalSize` | [`WindowsClipboardFormatReader`](../src/GanttCreator.Office/WindowsClipboardFormatReader.cs:284) |
| `GetInsertionPosition` returns below the active body row, `1` for the header, and append for the last row or outside the body | [`ExcelGanttRowInserter.GetInsertionPosition`](../src/GanttCreator.Office/ExcelGanttRowInserter.cs:441) |
| Non-critical types keep the position but may assign a `ParentId` when the selection sits inside a group | [`ExcelGanttRowInserter.DecideParent`](../src/GanttCreator.Office/ExcelGanttRowInserter.cs:718) |
| The four classified enum members exist | [`GanttEntityType`](../src/GanttCreator.Core/GanttEntityType.cs:22) |
| `Spacer` is a structural type with `EntityDateMode.None`, and its catalogue preset exists | [`EntityTypeCatalog.cs`](../src/GanttCreator.Core/EntityTypeCatalog.cs:94), [`GanttCatalogues.cs`](../src/GanttCreator.Core/GanttCatalogues.cs:512) |
| `Activity ID` is copied as authoring text; no uniqueness rule exists | [`GanttRowValidator.cs`](../src/GanttCreator.Core/GanttRowValidator.cs:446) |
| `GanttRowDefaults.Build` supplies Id, Type and StyleKey for any catalogue type, including `Spacer` | [`GanttRowDefaults.cs`](../src/GanttCreator.Core/GanttRowDefaults.cs:37) |
| CF_HTML is UTF-8 with byte offsets; `StartHTML`/`EndHTML` may be `-1`; the registered name is `HTML Format` | Microsoft Learn, HTML Clipboard Format |
| `ListObject.Resize` inserts and moves no cells; the header stays in the same row, the range must overlap the original and hold at least one data row; `ListRows.Add(object)` adds one row per call | Microsoft Learn, `ListObject.Resize`; PIA reflection |
| `Range` exposes `get_Resize(object, object)`, not `Resize`; `Insert`, `EntireRow`, `Value2`, `RowHeight`, `Interior`, `Borders`, `ClearContents` and `Validation` exist | PIA reflection over `Microsoft.Office.Interop.Excel.dll` 16.0.0.0; Microsoft Learn uses the VBA name `Range.Resize` |
| `Validation.Add`, `Validation.Delete` and `Validation.get_Formula1` exist; no `set_Formula1` on the class | PIA reflection; [`ExcelTypeOptionsMaterialiser.ApplyColumnValidation`](../src/GanttCreator.Office/ExcelTypeOptionsMaterialiser.cs:162) |
| `_Worksheet.get_Rows` and `get_ListObjects` exist; the `Worksheet` class implements `_Worksheet` | PIA reflection |
| The live Type-options pass deletes and re-adds a list validation with `Formula1 = "=TypeOptions"` | [`ExcelTypeOptionsMaterialiser.ApplyColumnValidation`](../src/GanttCreator.Office/ExcelTypeOptionsMaterialiser.cs:162) |
| Refresh runs the fixed orchestrator sequence; validation precedes shape mutation | [`GanttRefreshOrchestrator.RunRefresh`](../src/GanttCreator.Office/GanttRefreshOrchestrator.cs:321) |
| Status writes delegate to the application adapter and are best-effort | [`RibbonStateService.WriteStatusBar`](../src/GanttCreator.AddIn/RibbonStateService.cs:923), [`RibbonStatusBar.Warn`](../src/GanttCreator.AddIn/RibbonStatusBar.cs:25) |
| Ribbon commands are thin callbacks over `CommandBoundary`; Add uses a split button | [`GanttRibbon.OnAddActivityClick`](../src/GanttCreator.AddIn/GanttRibbon.cs:572), [`Ribbon.xml`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:31) |

## 3. Proposed flow

```mermaid
flowchart LR
    A[Ribbon Paste activities] --> B[Read clipboard text]
    B --> C{Delimiter}
    C -->|tabs| D[Parse TSV]
    C -->|commas| E[Parse CSV]
    C -->|semicolons| F[Parse semicolon CSV]
    C -->|HTML only| G[Parse HTML table]
    D --> H[Detect header and blanks]
    E --> H
    F --> H
    G --> H
    H --> H2[Detect P6 or Generic profile and row kinds]
    H2 --> I[Normalise dates and classify row types]
    I --> J[Build draft rows with new Id and classified Type]
    J --> K[Validate draft rows only]
    K --> Q{High confidence, profile defaults and selection valid}
    Q -->|yes| M[Insert N rows below selected row]
    Q -->|no| L[Preview dialog with counts and reason]
    L -->|Cancel| Z[No mutation]
    L -->|Confirm| M
    M --> N[Read back and compare]
    N --> O[Schedule one coalesced refresh]
    O --> P[Record undo session by Id]
```

## 4. Clipboard interception

### 4.1 Formats to read, in precedence order

1. `CF_UNICODETEXT` (id 13) — what Excel and Google Sheets put on the clipboard for a copied
   range. Tabs separate cells, CRLF/LF separate rows.
2. Registered `Csv` — some Excel copy paths expose it; same parser as CSV.
3. Registered `HTML Format` — Google Sheets and Excel also publish an HTML table. Use it only
   when the text payload does **not** yield a consistent table under §4.3 (absent, or present
   but not tabular). A non-tabular text payload is not a reason to skip a valid HTML table.
   Read it as **bytes**, not as a string. Microsoft's HTML Clipboard Format defines the payload
   as **UTF-8 always** (`Version` 0.9, and 1.0 from Windows 10 20H2), with the ASCII header
   `Version`, `StartHTML`, `EndHTML`, `StartFragment`, `EndFragment` and optional
   `StartSelection`/`EndSelection`. Every offset is a **byte** offset from the start of the
   clipboard; `StartHTML`/`EndHTML` may be `-1` when the context is omitted, while the fragment
   offsets are present. Header lines may be CRLF, LF or lone CR. Honour
   `StartFragment`/`EndFragment`; if the header or the bytes cannot be validated, refuse rather
   than parse the header as data. Verify with one Excel fixture and one Google Sheets fixture.
4. No `CF_TEXT` fallback beyond `CF_UNICODETEXT`: ANSI would introduce a code page dependency.

Explicitly rejected: driving Excel's own `PasteSpecial` into the table and reading the result.
It mutates the workbook before preview, inherits the destination formatting, needs a temporary
area (forbidden as a second sheet), and cannot report per-row parse failures.

### 4.2 Where it lives

- `src/GanttCreator.Core/Paste/` — pure parser, header detector, date normaliser, draft-row
  mapper, counts. No `System.Windows.Forms`, no Office, no clipboard.
- `src/GanttCreator.Office/` — one clipboard authority, not two. The P/Invoke surface and the
  measured open/retry loop are **private** inside
  [`WindowsClipboardFormatReader`](../src/GanttCreator.Office/WindowsClipboardFormatReader.cs:284).
  Either add a `ReadText()` capability to that class, or extract the native methods and the
  open-with-deadline helper into one internal type used by both the format reader and the text
  reader. The new `IClipboardTextReader` interface stays narrow; the implementation stays single.
  Do not copy the P/Invoke declarations or the 2-second retry.
- `src/GanttCreator.AddIn/` — the command, preview form and undo session.

**Win32 boundary.** The reader opens the clipboard once, reads or enumerates, copies the
bytes/string, and closes in `finally`. `GetClipboardData` returns an `HGLOBAL` owned by the
clipboard; `GlobalLock`/`GlobalSize` read it and `GlobalUnlock` releases the lock; the handle is
never freed. `ERROR_ACCESS_DENIED` is the only retried open; every other error is a typed
failure. No clipboard write, no `Clipboard.GetText`, no Windows Forms data object; the Office
project keeps no WinForms reference.

### 4.3 Parsing rules

Delimiter detection, deterministic and single-pass:

- Candidates are tab, comma and semicolon, in that order.
- For each candidate, scan the whole payload outside quotes and count fields per row.
- Choose the first candidate that yields 2-4 non-empty fields on **every** data row after
  trailing-empty trimming. A quoted delimiter does not count.
- If no candidate yields a consistent table, the payload is low confidence: the quick path does
  not run and the preview opens (`UnsupportedFormat` when the preview also finds no mapping).
- A tab anywhere outside quotes in the first line is not by itself TSV: the whole payload must
  agree. A comma inside a TSV description must not make the payload ambiguous.

Quoted-field handling applies to **every** delimiter, not only CSV:

- one character scanner parameterised by `\t`, `,` or `;`;
- quoted fields, doubled quotes (`""`), embedded delimiters and embedded newlines inside quotes;
  Excel quotes a TSV field that contains a tab, a quote or a newline, so a naive
  `Split('\t')` shifts every later column;
- CRLF, LF and CR line endings;
- surrounding whitespace trimmed outside quotes only;
- a single trailing newline does not create a phantom row;
- no regex backtracking; the scanner is tested against adversarial input.

Normalisation per cell:

- trim; convert NBSP (U+00A0) and narrow NBSP to a normal space;
- description internal CR/LF/tab collapse to one space; outer whitespace trimmed;
- the description cap is 1,024 characters for the quick path (a product rule, not a platform
  limit; Excel allows 32,767). An over-length row routes to the preview and is flagged; text is
  never silently truncated.

### 4.4 Header detection

A row is a header when **both** are true:

1. at least two cells match a header alias (case-insensitive, trimmed); and
2. no cell in the row parses as a date.

Aliases: description — `description`, `desc`, `activity`, `activity name`, `task`,
`task name`, `name`; start — `start`, `start date`, `planned start`, `actual start`, `from`,
`begin`; finish — `finish`, `finish date`, `planned finish`, `actual finish`, `end`,
`end date`, `to`; activity reference — `activity id`, `activityid`; P6 profile — `wbs`,
`wbs code`, `activity type`, `milestone`. A bare `id` is **preview-only**: it may map to
`Activity ID` in the preview but never qualifies a quick-path paste.

The `activity id` alias maps to the `Activity ID` authoring column. The quick path includes it
when the header maps it and the column is kept; otherwise it leaves `Activity ID` blank.
`Activity ID` values may repeat; there is no uniqueness rule.

The `wbs` and `activity type` aliases do not map to a table column: they select the P6 profile
and the WBS / Activity-Type row handling.

Header-based mapping applies when a header was detected (any column order, unknown extra
columns ignored and counted). Otherwise mapping is positional: `Description`, `Start`,
`Finish`.

**Preamble.** Scan the first 20 non-empty rows for a header. Rows before it are preamble. The
P6 profile may skip a preamble that matches its metadata tokens (`project`, `report`, `date`,
`page`, `filter`, `generated`, `printed`, `user`). A recognized metadata row may contain a
report date and is still skipped; an unrecognized preamble opens the preview so the skipped
lines are visible.

**Header candidate.** The header is the last alias-matching, date-free row before the first
data-shaped row that yields a valid date. A preamble row that happens to match two aliases is
therefore not chosen when a later row is the real header.

**Amendment 2026-12-05 (owner ruling) — header/content agreement.** A mapped column is dropped
when the data beneath it contradicts the label, or when the column is empty throughout; the header
is kept, the remaining columns quick-paste, and only when no date column survives does the preview
open, with `"The header's date columns do not match the rows beneath them."`. A single non-blank
value is never a contradiction, so a one-row typo stays a malformed row carrying its own reason.
Implemented as the Core pass `RefineAgainstData`, directly after `ResolveRoles`.

### 4.5 Counting policy

The parser returns one row of facts per input line plus a summary:

- `TotalLines`, `PreambleLines`, `HeaderLines`
- `DataRows`, `BlankRows`, `FooterRows`, `WbsRows`
- `MalformedRows` (a data row with a missing required cell, an unparseable date, or more than
  one status)
- `InvalidRows` (parseable but fails semantic validation, e.g. `Start > Finish`)
- `RowsToWrite` (valid data rows plus the Spacer rows the current row-handling options produce)

Row kinds and defaults (the preview can change every default):

| Row kind | Default | Options |
| --- | --- | --- |
| Data | Activity or milestone | Type override |
| Blank | `Spacer` | `Spacer` / `Ignore` |
| Footer | `Ignore` | `Ignore` / `Spacer` |
| P6 WBS | `Spacer` | `Spacer` / `Ignore` / `Activity` when the row has dates |

Nothing is silently dropped: every ignored, rejected or converted line stays in the preview
with its status and reason. The paste writes `RowsToWrite` only; in the silent lane that is the
whole set.

A blank line is a structural separator in a pasted schedule, so its default is one `Spacer`
row. A run of consecutive blank lines produces one `Spacer` per blank line; the preview shows
the count and the analyst can choose `Ignore` to remove them.

Footer and P6 WBS detection rules are stated once, in §4.9. This section counts them; it does
not redefine them.

### 4.6 Limits

- Row cap (constant, approved 2,000) applies to `RowsToWrite`: valid data rows plus Spacer
  rows. Above it: `TooManyRows`, refuse before any write. A blank/WBS-heavy paste therefore
  cannot exceed the cap unnoticed.
- Determine the used column span from the header and **all data rows**: trim all-empty leading
  and trailing **columns** across the block, then require every row to have the same used width
  and pad blank cells inside the span. Do not trim each row independently; a blank `Activity ID`
  in one row must not change the table shape.
- Column width accepted by the quick path: 2, 3 or 4 **non-empty** columns.
  - 2: `Description`, `Start` (milestone).
  - 3 without a header: `Description`, `Start`, `Finish`.
  - 3 with a header: `Activity ID` + `Description` + one date, or `Description` + `Start` +
    `Finish`.
  - 4 with a header: `Activity ID`, `Description`, `Start`, `Finish`. The header must be
    `activity id`/`activityid`; a bare `id` is preview-only.
- One column is unsupported; `UnsupportedFormat`.
- Five or more columns, or four columns without an `activity id`/`activityid` header, are a
  **preview** case. The preview may map `Activity ID`, `Description`, `Start`, `Finish`, ignore
  other columns, and handle WBS/Activity-Type hints.
- `Activity ID` values may be blank and may repeat; there is no uniqueness rule.

### 4.7 High-confidence detection rules

Quick paste runs only when every rule below holds. One failure routes to the preview (§7.4).

| Signal | High confidence | Otherwise |
| --- | --- | --- |
| Profile | P6 when the header maps `activity id` and (`activity name` or `description`) plus a start/finish pair, or `wbs`/`wbs code`, or `activity type`/`milestone`, or `actual start`/`actual finish`/`planned start`/`planned finish`, or a date carries `A`; Generic otherwise. The preview shows and can override the profile. | Conflicting signals, such as a P6 `A` marker with Generic headers, or `wbs` without a date pair |
| Delimiter | The first candidate in tab, comma, semicolon order that yields a consistent 2-4 non-empty field table on every data row after trailing-empty trimming. Quoted delimiters are ignored; a lower-priority delimiter is irrelevant once a higher-priority one is consistent. | No candidate yields a consistent table, or two candidates are equally consistent with different column counts |
| Quoted fields | The scanner terminates every quote, no row has an unterminated field, and every row's field count is unchanged after unquoting. | Unterminated quote, a bare quote inside an unquoted field, or a row whose count changes after unquoting |
| CF_HTML | The text payload does not yield a consistent table under the delimiter rule; the header parses with `StartFragment < EndFragment` and both within the payload length; UTF-8 decodes; the fragment contains one table with a consistent cell count. | Header missing or inconsistent, decode fails, multiple tables, or ragged rows |
| Preamble | None, or only P6 metadata rows (`project`, `report`, `date`, `page`, `filter`, `generated`, `printed`, `user`) that the P6 profile recognizes and skips. A recognized metadata row may contain a date. | An unrecognized preamble |
| Trailing columns | After column-wide trimming, the used span is 2, 3 or 4 non-empty columns; 4 only with a header-mapped `activity id`/`activityid`. | 1 field, 5+ fields, or 4 fields without an `activity id`/`activityid` header |
| Header row | The last alias-matching, date-free row before the first data-shaped row that yields a valid date. | One alias plus dates, no data after it, or two candidate header rows |
| Activity ID | The header maps `activity id`/`activityid` exactly once; values may be blank and may repeat; the column is included by default when present. A bare `id` is preview-only. | `activity id`/`activityid` resolves twice, or a value appears without a header |
| Date columns | Exactly one start role and one finish role, or one date for a milestone. A planned set and an actual set are not both mapped. | `start`/`actual start` or `finish`/`actual finish` both map, or early/late columns are present |
| Date parsing | Every date cell parses under one pattern family, and either the family is unambiguous (ISO or month-name) or at least one cell disambiguates day-first from month-first (day > 12). P6 `A` markers are stripped first. | Any unparseable date, any ambiguity with no disambiguating cell, or two families in one column |
| Column roles | With a header, `Activity ID` (optional), `Description`, and the date roles resolve by alias, and the payload has 2-4 non-empty columns. Without a header, the order is `Description`, `Start`, `Finish`. | A header with no description, or a role resolving twice |
| Row shape | Every data row has a non-empty description and at least one date; blank/footer/WBS rows are classified separately. | A data row has no description or no date, or two dates in the single-date position |
| Row kinds | Blank, footer and P6 WBS rows are classified by §4.9; their defaults do not fail the data-row rules. | A row cannot be classified as data, blank, footer or WBS |
| Validation | Every draft data row passes `GanttRowValidator` with its classified type; Spacer drafts validate as `Spacer`. | Any blocking validation issue |

### 4.8 Paste profiles

| Profile | Detection | Behaviour |
| --- | --- | --- |
| P6 | Header maps `activity id` and (`activity name` or `description`) plus a start/finish pair, or `wbs`/`wbs code`, or `activity type`/`milestone`, or `actual`/`planned` date aliases, or a date carries `A` | Recognized preamble/footer/WBS handling; planned/actual date roles; `Activity Type` hint; `A` marker |
| Generic | Any other tabular 2-4 column list, including `ID, Description, Start, Finish` and a bare `id` | No preamble/WBS handling; a bare `id` maps to `Activity ID` only in the preview; `A` marker still parsed if present |

The quick path uses the detected profile. The preview shows it and lets the analyst override it.
A conflicting signal opens the preview instead of guessing.

P6 header handling:

- scan the first 20 non-empty rows for the header;
- rows before it are preamble; only the metadata tokens above are skipped silently;
- a `wbs` header selects the P6 profile and the WBS row handling;
- an `activity type`/`milestone` header is a preview-only classification hint, never a `Type`
  write;
- `early start`, `late start`, `early finish` and `late finish` are extra date columns, not the
  planned/actual pair; their presence opens the preview.

The parser still produces the full diagnostic counts and row statuses for the preview; the rules
above decide only whether the preview is shown.

### 4.9 Row-kind detection

**Footer rows** are trailing rows after the last data row. A row is a footer when:

- its first cell matches a footer token (`total`, `report`, `page`, `generated`, `printed`,
  `date`, `filter`); or
- it cannot form a data row and every row after it is also non-data.

A data-shaped row is never a footer. Once a footer is found, later rows are excluded from data
parsing.

**P6 WBS rows** are recognized only in the P6 profile:

- a `wbs`/`wbs code` header cell is non-empty; or
- the `Activity ID` matches a hierarchical WBS code (for example `A.1`, `1.2.3`) and the row has
  no dates; or
- `Activity Type` names a summary/WBS row.

A row that merely lacks dates is malformed, not a WBS row. A WBS row with dates is still a WBS
row; its default is `Spacer`, and the preview offers `Activity` when dated.

## 5. Date validation and normalisation

All parsing is invariant-culture and explicit; `CultureInfo.CurrentCulture` is never used
(the ADR-0016 culture-invariance contract).

Accepted, in this order:

1. ISO `yyyy-MM-dd`, `yyyy/MM/dd` and compact `yyyyMMdd` — unambiguous.
2. Month-name forms: `d-MMM-yyyy`, `d-MMM-yy`, `d MMM yyyy`, `d MMM yy`, with English
   three-letter month names; tolerant of case. This is the preferred human format because it
   is unambiguous and matches the approved display format.
3. Numeric day-first: `d/M/yyyy`, `dd/MM/yyyy`, `d-M-yyyy`, `dd-MM-yyyy`, `d.M.yyyy`,
   `dd.MM.yyyy`, `d/M/yy`, `dd/MM/yy`.
4. Numeric month-first (`M/d/yyyy`, `M/d/yy`) **only** when the analyst selects
   *Month first (US)* in the preview. It is never guessed.
5. A value with a trailing time (`dd/MM/yyyy HH:mm`, ISO `yyyy-MM-ddTHH:mm:ss`) is accepted and
   the time is dropped with a reported warning: Excel copies the displayed text, and a date
   cell formatted with time arrives with a time.
6. Excel serial number accepted only as a last resort and flagged in the preview; text copied
   from a General-formatted date cell can arrive this way. Use
   [`ExcelDateSystemConverter.TryConvertDate`](../src/GanttCreator.Core/ExcelDateSystemConverter.cs:15)
   with the 1900 system, not a second range check.

For the numeric day-first and month-first families, parse **both** and compare. If both produce a
date and the dates differ, the cell is `Ambiguous`; if only one parses, use it. Month-name and
ISO forms are unambiguous and are never compared.

Rules:

- two-digit years use an explicit pivot: `00–29 → 2000–2029`, `30–99 → 1930–1999`. The pivot
  is pinned by cloning `CultureInfo.InvariantCulture` and setting
  `DateTimeFormatInfo.Calendar.TwoDigitYearMax = 2029`; `TryParseExact` otherwise reads the
  pivot from the culture calendar and the rule becomes a hidden dependency. Test the 29/30
  boundary;
- parsed dates outside Excel's 1900-system serial range are refused with `DateOutOfRange`,
  using [`ExcelCellConverter.MinSerial`](../src/GanttCreator.Core/ExcelCellConverter.cs:35) and
  `MaxSerial`, so the failure is a preview finding rather than a mid-write COM refusal;
- `DateOnly` is the only date type in Core; the write converts to `DateTime` for `Value2`
  (the workbook date system is already restricted to 1900 by R2.4a);
- a date that parses under both day-first and month-first interpretations is `Ambiguous`,
  not an error: the preview shows the chosen interpretation and the count;
- unparseable text is `Malformed` with the original text preserved in the preview;
- blank `Finish` on a span type is `FinishRequired` (invalid); blank `Start` is
  `StartRequired`; `Start > Finish` is `StartAfterFinish` (invalid);
- every new validator (`DateParseRefusal`, `DateOutOfRange`, `AmbiguousDateGrouping`,
  `UnsupportedColumnCount`, `TooManyRows`, `DescriptionTooLong`, `PartialWrite`) ships a
  positive test in the same commit, per `AGENTS.md`.

### 5.1 Primavera P6 actual-date marker

P6 appends a terminal `A` (actual) to a date, with optional whitespace and case variation:
`01-Jan-24 A`, `01-Jan-24A`, `01-Jan-24 a`, `01/01/2024\tA`. Apply the marker only to a cell
already identified as a date column:

1. trim the cell;
2. if the last character is `A` or `a` and the preceding character is a digit, a month letter,
   or whitespace, remove that character and the whitespace before it;
3. trim again and parse the remaining date;
4. set `IsActual = true` only when a marker was removed **and** the remaining text parses.

Run the marker strip after unquoting and NBSP normalisation, and before date parsing. A marker
on a date that still fails to parse is `Malformed`, never a silent planned date. A description
ending in `A` is untouched. The marker does not disambiguate day-first from month-first:
`01/02/24 A` remains ambiguous.

The marker is a parsing fact, not part of the stored value. `Start`/`Finish` are written as
dates; the actual/planned distinction is carried by the row's `Type`.

### 5.2 Automatic activity and milestone classification

The parsed row shape and the finish marker decide the type. The quick path has no type combo.

| Parsed shape | Marker | Type |
| --- | --- | --- |
| Start and Finish | none | `As-Planned Activity` |
| Start and Finish | `A` on Finish | `As-Built Activity` |
| Start and Finish | `A` on Start only | `As-Planned Activity`, plus an `ActualMarkerOnStartOnly` warning |
| Start only, or Finish only | none | `As-Planned Milestone` |
| Start only, or Finish only | `A` on the single date | `As-Built Milestone` |

Rules:

- A lone `Finish` is normalized into `Start` and `Finish` is blanked. A lone `Start` stays in
  `Start`.
- A milestone always writes `Finish` blank, because the entity contract reads `Start` only.
- `Start == Finish` with both cells present is a one-day activity, not a milestone. This is the
  literal "single date row" rule: a P6 export that represents a milestone with equal dates is
  a one-day bar unless the analyst overrides the type in the preview. The limitation is recorded
  in §17 and is not guessed around in code.
- `As-Planned`/`As-Built` for activities is decided by the **finish** marker, exactly as the P6
  export encodes it. A start-only marker on a two-date row is a warning, not a type change.
- The classified display name is written to `Type`; `StyleKey` comes from the type's default
  through `GanttRowDefaults.Build`.
- The preview lane shows the classified type per row and lets the analyst override it.

Rows that are not data rows:

| Row kind | Type | Dates | Description |
| --- | --- | --- | --- |
| Blank | `Spacer` | blank | blank |
| Footer | `Ignore` by default; `Spacer` when chosen | blank | blank |
| P6 WBS | `Spacer` by default; `Ignore`, or `Activity` when the row has dates and the analyst chooses it | blank for `Spacer`; parsed for `Activity` | blank for `Spacer` |

`Spacer` is `EntityDateMode.None`; any date supplied to it is ignored with a warning. A WBS row
kept as `Activity` is classified by the same finish-marker rules as a data row.

`Activity ID` is copied as text. Duplicate values are allowed and are not a validation issue:
the column is the analyst's cross-reference, not the engine `Id`.

## 6. Row extension — insert exactly N rows

### 6.1 Placement

The quick path inserts **directly below the selected table body row**, in input order, reusing
the Add Entity placement rule. `GetInsertionPosition` returns the body row below the active
cell, `1` when the header is selected (the top of the body), and the append branch when the last
body row is selected or the active cell is outside the body
([`GetInsertionPosition`](../src/GanttCreator.Office/ExcelGanttRowInserter.cs:441)). A header
selection is a valid silent anchor; it inserts at the top of the body.

One anchor is resolved **once** before any mutation; the whole batch is inserted at that anchor.
Do not call `Insert` N times: each call re-reads the active cell, which would reverse the order
and multiply the table walks.

The preview fallback appends at the end when no body row is selected, so the two lanes agree: a
selected body row means "below it", no usable selection means "at the end".

Append at the end remains the fallback placement. It never splits an existing outline group, and
it makes undo exact through the recorded `Id`s (§8).

**Parent inference is deliberately not reused.** `DecideParent` can assign the selected row's
parent to a single insert, which would group only the first pasted row because the paste carries
no hierarchy. Pasted rows are top-level (`ParentId` blank); the outline rebuild leaves them
ungrouped. This is recorded as a product decision in §17.

### 6.2 Adapter shape

Do **not** add a parallel inserter. Extend
[`ExcelGanttRowInserter`](../src/GanttCreator.Office/ExcelGanttRowInserter.cs:13) with
`InsertMany` and expose it through a new narrow interface
`IGanttRowBatchAppender`, implemented by the same class, so the protection-first rule,
padding-row reservation, reserved-row normalisation, diagnostic-fill clearing and outline
rebuild stay in one place.

`InsertMany` obligations, in order:

`N` is `RowsToWrite`: the valid data rows plus the Spacer rows the row-handling options
produce. A Spacer row is built with
`GanttRowDefaults.Build(GanttEntityType.Spacer, nextId)` and writes blank `Description`,
`Start` and `Finish`.

1. protection guard first (ADR-0008 D4), before any table access;
2. resolve workbook, chart, table and column map **once**, and resolve the insertion anchor
   **once** through the Add Entity rule (`GetInsertionPosition`);
3. if the body is empty, reuse the initial blank row that
   [`GetReusableInitialBlankRow`](../src/GanttCreator.Office/ExcelGanttRowInserter.cs:602)
   resolves as the first destination; the worksheet insert count is then N-1. Otherwise the
   insert count is N;
4. when the insert count is greater than zero, insert the rows at the anchor in one multi-row
   `EntireRow.Insert` operation
   (`worksheet.Rows[anchorRow].get_Resize(insertCount, Type.Missing).Insert(_excelShiftDown, _excelFormatFromRightOrBelow)`),
   with the same `xlShiftDown` and `xlFormatFromRightOrBelow` constants the single insert uses.
   `get_Resize` is the installed PIA accessor for the VBA `Range.Resize` property; `Range` has
   no `Resize` method. Inside the table the
   `ListObject` is expected to absorb the rows, as the single-row probe Q2 measured; the
   Step 0 probe confirms the N-row form. At the end of the body use the append branch, insert
   the rows first, then grow the table once. `ListObject.Resize(Range)` inserts and moves **no
   cells** (Microsoft: "No cells are inserted or moved"), so it can only adopt rows that
   already exist: the header must stay in the same row, the new range must overlap the original
   and contain at least one data row. `ListRows.Add` adds exactly one row per call, so the
   N-call loop is the comparison arm, not the default. The Step 0 probe decides;
5. clear inherited diagnostic fills and re-assert the table's grid borders **once** on the
   N-row body range (the two owner-confirmed rules in `docs/07-GANTT-ENTITY-GUIDE.md`);
6. write one `Value2` matrix in a single assignment; dates as `DateTime`, the classified `Type`
   per row, and `Activity ID` when the column is included. Size the matrix from the **live
   target range**
   (`rowRange.Columns.Count`) or the table's `ListColumns.Count`, never from the schema
   length: an optional column such as `DateLabelPosition` may be absent, and the existing
   writer's `columnMap.Length` width is a latent mismatch in that case;
7. call
   [`ITypeOptionsMaterialiser.EnsureCurrent()`](../src/GanttCreator.Office/ITypeOptionsMaterialiser.cs:67)
   once, exactly as the single insert does. On a refusal, restore the table's original range
   and padding row, delete the inserted rows (or clear the reused blank row), and return
   `TypeOptionsUnavailable` carrying the `TypeOptionsRefusalReason`; never leave a partial
   batch;
8. pass the batch's row type texts to `IRowHeightNormalisationPort.Normalise` and restore the
   reserved rows below the body **once**. The normaliser receives `GanttRowHeightPt`,
   `SplitterHeightPt` and `SpacerHeightPt`; data rows land on `GanttRowHeightPt`, Spacer rows on
   `SpacerHeightPt`. A single height for the whole batch would make the worksheet and the chart
   disagree about a Spacer;
9. rebuild the native outline **once** through `IOutlineGroupPort`;
10. release every proxy through the existing ownership helpers; no chained COM expressions;
11. report `GanttRowBatchOutcome` with the inserted body range, the count including Spacer rows,
    `PaddingRowReserved`, `ReservedRowsNormalised`, the Type-options outcome, and the same
    "nothing happened vs row exists but incomplete" distinction as
    [`GanttRowInsertOutcome`](../src/GanttCreator.Office/GanttRowInsertOutcome.cs:80).

Extract the shared post-insert pass (fill clear, border re-assert, reserved-row normalisation,
outline regroup) into one private routine called by both `Insert` and `InsertMany`. The class is
already 1,222 lines; a second entry point must not be a second copy of those four obligations.

The adapter does not own application state. The command wraps `InsertMany` in the chart
protection window and `IApplicationStateScope`; the adapter keeps only the protection-first
query it already performs.

### 6.3 Step 0 probe before the adapter lands

`scripts/probe-paste-multirow-insert.ps1`, following the existing probe style, measures on the
reference host:

- multi-row `EntireRow.Insert` shift at a selected body anchor, at the header anchor, and at
  the append anchor;
- `ListObject.Resize(Range)` growth versus an N-call `ListRows.Add` loop, on row count, padding
  row, header position, overlap, borders, fills and timing;
- one-shot `Value2` matrix write into the new body range, including a table missing the
  optional `DateLabelPosition` column;
- `ITypeOptionsMaterialiser.EnsureCurrent()` success and refusal, and the rollback of the N-row
  range on refusal, including the padding row;
- the empty-body reusable blank row (`GetReusableInitialBlankRow`);
- border and diagnostic-fill inheritance across all N rows;
- shape anchoring after a multi-row insert;
- padding-row survival and reserved-row heights after one normalisation;
- table style, Type dropdown validation and grid borders after growth;
- timing for 1, 10, 100 and 1,000 rows;
- whether any part of the operation enters Excel's undo stack (expected: none).

If the probe refutes the bulk route, the fallback loops the **row-insert primitive** at
`anchor + i` and writes each row; it must not call `Insert` N times, because each call re-reads
the active cell and reverses the order. The fill, border, height, reserved-row and outline
passes stay hoisted outside the loop. That fallback is recorded as a divergence, not silently
adopted.

**Acceptance (Step 0).** The probe must show, for N = 1, 10, 100 and 1,000: preserved input
order; one worksheet-row insert (or the documented `ListRows.Add` loop) at each anchor; the
padding row survives; reserved heights restore; data rows are `GanttRowHeightPt` and Spacer rows
`SpacerHeightPt`; borders and fills are correct; shapes stay anchored; Type dropdown validation
is current; no operation enters Excel's undo stack; and the §10 time budget holds. A failure in
any cell is a blocking result, not a note.

**Regression (Step 0).** Re-run the probe on every supported Excel build and after any change to
the inserter, the normaliser, the fill/border pass, or `ITypeOptionsMaterialiser`. If the bulk
route is refuted, land the hoisted row-insert fallback and record the divergence in the work
item.

### 6.4 Read-back verification

After writing, re-read exactly the inserted body rows through
[`IGanttTableReader.Read`](../src/GanttCreator.Office/IGanttTableReader.cs:40) and compare:

- row count equals N;
- every `Id` is unique and well-formed;
- `Description`, `Start`, `Finish` round-trip after normalisation;
- `Type` equals the classified type, or `Spacer` for a spacer row;
- `Activity ID` equals the included header value, otherwise blank; duplicates are allowed;
- Spacer rows have blank `Description`, `Start`, `Finish` and `Activity ID`.

A mismatch is `PartialWrite` or `WriteRefused` with the rows that did land named. Success is
never reported from a non-throwing COM call.

### 6.5 Type-options validation sequence

The batch reuses the live Type-options pass; it does not write validation itself.

1. `InsertMany` has written the matrix by this point. It calls
   [`ITypeOptionsMaterialiser.EnsureCurrent()`](../src/GanttCreator.Office/ITypeOptionsMaterialiser.cs:57).
2. `EnsureCurrent` resolves the configuration sheet, the `TypeOptions` defined name and the
   visible table's `Type` data body. It returns
   [`TypeOptionsMaterialiseOutcome`](../src/GanttCreator.Office/ITypeOptionsMaterialiser.cs:27)
   without writing when `Validation.Type == xlValidateList` and
   `Validation.Formula1 == "=TypeOptions"` already hold.
3. When the validation is stale, the live adapter runs
   [`ApplyColumnValidation`](../src/GanttCreator.Office/ExcelTypeOptionsMaterialiser.cs:162):
   `validation.Delete()`, then
   `validation.Add(xlValidateList, xlValidAlertStop, Type.Missing, "=TypeOptions", Type.Missing)`,
   then `InCellDropdown = true`, `IgnoreBlank = false`, `ShowError = true`.
   `Formula1` is the fourth argument of `Add`; there is no `set_Formula1` on the installed
   `Validation` class.
4. A refusal carries `TypeOptionsRefusalReason` and returns `TypeOptionsUnavailable`. The batch
   restores the table range and padding row, deletes the inserted rows or clears the reused
   blank, and reports failure; no partial batch is left.

Do not add a direct `Validation` write in the paste adapter and do not duplicate the
`TypeOptions` name. The single insert already owns this pass
([`ExcelGanttRowInserter`](../src/GanttCreator.Office/ExcelGanttRowInserter.cs:350)); the batch
calls the same authority once.

### 6.6 Refresh handoff

The paste command writes rows only. It never builds a scene, measures a panel, or touches a
shape. After the batch and the Type-options pass, it schedules one refresh through the existing
command path
([`RibbonStateService.ScheduleAutomaticRefresh`](../src/GanttCreator.AddIn/RibbonStateService.cs:489)).

That refresh is the fixed
[`GanttRefreshOrchestrator.RunRefresh`](../src/GanttCreator.Office/GanttRefreshOrchestrator.cs:321)
sequence: read the full table and configuration (steps 1-2), arm and check protection (2b-3),
restore column classification (4), repair identity (5), normalise type-dependent columns (5b),
validate every row (6), reconcile cell notes (6b), write Duration (7), write StyleKey (7b),
normalise row heights with the Type column (8), measure the panel (9-10), build the complete
scene (11), translate it (12), and reconcile shapes (13). No shape write happens before step 13.

The paste command must not call the scene builder, the shape writer, or the panel measurement
directly. A failure in the refresh is reported as a refresh failure; the pasted rows remain and
the undo session still records them.

### 6.7 Ribbon wiring

The command follows the existing split-button and boundary pattern:

- add control ids to [`RibbonControlIds`](../src/GanttCreator.AddIn/RibbonControlIds.cs:62);
- add a `splitButton` to the Data group beside the Add split buttons
  ([`Ribbon.xml`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:31)), with the primary
  **Paste activities** and the menu **Paste with preview...**;
- wire both to thin callbacks on `GanttRibbon`, each running through
  `CommandBoundary.Instance` and `NotifyRibbonStateChanged`, exactly like
  [`OnAddActivityClick`](../src/GanttCreator.AddIn/GanttRibbon.cs:572);
- resolve the chart with `RefreshSheetCommand.TryResolveCommandChart` and open the chart's
  protection window before the write;
- gate `getEnabled` on the same workbook/initialised state as Add;
- after success, republish the ribbon so **Undo paste** enables, write the status line through
  `RibbonStateService.WriteStatusBar`, and select the first pasted row through
  `IInsertedRowSelector`.

## 7. Mapping, preview and confirmation

### 7.1 Draft rows

Built in Core, one `GanttRowDto` per valid parsed row:

- `Id` = `GanttRowId.New()`;
- `Type` = the classified display name from §5.2, or `Spacer` for a blank/footer/WBS spacer
  (the preview lane may override it);
- `Description`, `Start`, `Finish` = parsed values; blank for a `Spacer`;
- `StyleKey` and the other type defaults = [`GanttRowDefaults.Build`](../src/GanttCreator.Core/GanttRowDefaults.cs:37),
  so there is no second authority for a type's default style;
- every other engine column blank;
- `Activity ID` = the included header value for a data row, blank for a `Spacer`; duplicates
  are allowed.

The draft batch is validated **on its own** through
[`GanttRowValidator.Validate`](../src/GanttCreator.Core/GanttRowValidator.cs:40), passing the
workbook's `GanttStyleRegistry` where it is available. Drafts carry new GUID `Id`s and no
`ParentId`, so no cross-row rule needs the existing rows, and validating them alone keeps
existing-row errors out of the preview. Invalid drafts are excluded and counted.

The parser result carries an `InputLineNumber` for every draft. `GanttRowDto.RowNumber` is the
one-based **body-row** index used by the validator and is not the clipboard line; the preview
shows `InputLineNumber` and the validator keeps `RowNumber`.

### 7.2 Preview dialog

A new `PastePreviewForm` in `src/GanttCreator.AddIn/`, matching the existing WinForms forms:

- `DataGridView` with read-only data columns and editable Include checkbox and Type cell:
  Include, Input line, Row kind, Description, Start, Finish, `Activity ID` (when mapped), Type,
  Status, Reason;
- the Type cell defaults to the classified type and is editable as a per-row dropdown. The
  list is filtered by the row's parsed shape (span types for two dates, milestone types for one)
  and by parent-free defaults: `CriticalInterval` and other parent-requiring types are excluded;
- **Row handling** controls:
  - Profile: auto / P6 / Generic;
  - `Activity ID`: Include when the header maps it (default) / Ignore;
  - Blank rows: `Spacer` (default) / `Ignore`;
  - Footer rows: `Ignore` (default) / `Spacer`;
  - P6 WBS rows: `Spacer` (default) / `Ignore` / `Activity` when dated;
  - Preamble: read-only count and the skipped lines;
  - Date columns: planned/actual role picker when both sets map;
- date-grouping choice, shown only when ambiguity was detected (default *Day first*). Changing
  it re-runs normalise, classify, validate and the summary; the grid is never left stale;
- summary line: `12 data · 3 spacers · 1 footer ignored · 1 preamble skipped · 1 malformed`;
- a placement line: `Insert below row 7` or `Append at the end`;
- `Paste` is the default button (Enter) and is disabled while zero rows are valid or zero rows
  are included; `Cancel` is `CancelButton` (Esc);
- no workbook mutation before `Paste`.

Accessibility requirements, tested rather than asserted:

- every control has `AccessibleName` and, where useful, `AccessibleDescription`;
- the grid exposes a table role and a per-row text status; status is never colour-only;
- logical `TabIndex`; keyboard-only completion of the whole flow;
- the summary is a focusable label so a screen reader announces it;
- messages are user-safe sentences, never raw HRESULTs or exception text.

### 7.3 Command and ribbon

- `PasteActivitiesCommand` in `src/GanttCreator.AddIn/`, a thin translation over typed
  outcomes, mirroring [`AddRowCommand`](../src/GanttCreator.AddIn/AddRowCommand.cs:11).
- One split button in the Data group, next to the Add split buttons
  ([`Ribbon.xml`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:20)):
  - primary **Paste activities** runs the silent lane when confidence is high;
  - menu **Paste with preview...** forces the preview even when confidence is high.
  The screentip states that the primary may add rows without a dialog and that **Undo paste**
  reverses it; the supertip names the accepted sources, that headers are skipped, and that blank
  rows become Spacers by default.
- Enabled by the same workbook/initialised gates as Add.
- It runs inside the chart's protection window and inside the existing
  [`IApplicationStateScope`](../src/GanttCreator.Office/IApplicationStateScope.cs:39): suppress
  screen updating, events and alerts, and restore those three on dispose. It does **not** call
  `CaptureSelection`, because the command intentionally moves the selection to the first pasted
  row. It does not create a second state-scope or refresh mechanism.
- Success feedback calls
  [`RibbonStateService.WriteStatusBar`](../src/GanttCreator.AddIn/RibbonStateService.cs:923)
  directly and is best-effort; the
  [`RibbonStatusBar.Warn`](../src/GanttCreator.AddIn/RibbonStatusBar.cs:25) facade stays for
  advisory text. The command checks
  [`IsStatusBarVisible()`](../src/GanttCreator.AddIn/RibbonStateService.cs:956). If the bar is
  hidden it still does not open a modal: the enabled **Undo paste** button and the republished
  ribbon state are the confirmation channel.
- After a successful paste it republishes the ribbon state so **Undo paste** enables, schedules
  exactly one refresh through the existing command path, and selects the first pasted body row
  through `IInsertedRowSelector`. A host refusal degrades to no selection change and never
  fails the paste. No sheet is activated.

### 7.4 Silent path and fallback

| Condition | Route |
| --- | --- |
| Every §4.7 rule passes, the profile is unambiguous, the active cell is a body row or the header, the sheet is unprotected, the table is present, and every draft validates with the profile's row-kind defaults | Insert silently at the anchor (below the row, or the top for the header); select the first pasted row; republish the ribbon; schedule one refresh; arm undo; write the status-bar summary |
| A 3- or 4-column payload has an `activity id` header | Include `Activity ID` by default in the silent lane; the preview can ignore it |
| The split-button menu's **Paste with preview...** is chosen | Open the preview with the parsed best guess, even when confidence is high |
| Low confidence, ambiguous column count or profile, unparseable or ambiguous date, both planned and actual date sets, unrecognized preamble, validation failure, or no usable body selection | Open the preview with the parsed best guess, the profile and the row-kind options |
| Non-default row handling is wanted (for example footer as `Spacer`, WBS as `Activity`) | Open the preview and change the option |
| One column | `UnsupportedFormat` error: a date cannot be invented in a read-only preview |
| Five or more columns | Preview: map the extra columns or refuse |
| Clipboard empty, no tabular content, clipboard unavailable | Error dialog with the typed reason |
| Table missing, protected sheet, no active workbook | Existing refusal message; the preview cannot fix it |

"Silent" means no modal window. A status-bar line is allowed and expected: `Pasted 12 rows
below row 7. Undo paste is available.` It is written through
`RibbonStateService.WriteStatusBar` and is best-effort; a hidden or refused status bar loses the
message but does not open a dialog. The quick path never opens the preview, even for a single
row.

## 8. Undo

Excel's native undo cannot be relied on (`docs/03-ROADMAP.md:131`). Design:

- `PasteUndoSession`, session-scoped, holding the chart identity and the **`GanttRowId` of every
  row the paste wrote**, in paste order. No body-row indexes are stored. The silent path and
  the preview path use the same session; the silent path arms it without a dialog.
- Primary path: an enabled-only-while-available *Undo paste* ribbon button. It reads the table,
  resolves each recorded `Id`, and verifies the rows are still present and still form one
  contiguous block. If any `Id` is missing, moved, or the table/chart no longer matches, it
  refuses with `UndoUnavailable` and changes nothing.
- Delete only after the identity check passes. Do not call
  [`RemoveCommand`](../src/GanttCreator.AddIn/RemoveCommand.cs:6): it is selection-based, confirms
  per row, and re-homes children one row at a time. Add a narrow
  `IRowBatchDeleter.RemoveRows(IReadOnlyList<GanttRowId>, GanttChartRef?)` to the Office layer,
  implemented by `ExcelParentChildMutator` or a sibling adapter, that deletes the recorded
  contiguous range in one operation, re-homes any children (the paste creates none), rebuilds
  the outline once, and schedules one refresh. The port runs the protection guard first and
  returns a typed refusal that mutates nothing.
- The undo command runs inside the same chart protection window and application state scope as
  the paste; it restores screen updating, events and alerts on dispose. It does **not** restore
  the old selection, which may point at a deleted row; after the delete it selects the row above
  the removed block, or the last remaining body row.
- The undo command does not re-prompt with the destructive-command confirmation: the deletion is
  the reversal of an action the user already confirmed.
- On success it clears the session and republishes the ribbon so **Undo paste** disables; a
  second invocation is a no-op returning `UndoUnavailable`, never a second delete.
- A paste that partially wrote records the `Id`s of the rows that actually landed, so undo
  never orphans them.
- Optional enhancement, after a spike: register `Application.OnUndo("Undo Gantt paste", ...)`
so Ctrl+Z reaches the same command. The PIA exposes `OnUndo(string, string)`, and Excel-DNA
1.9.0 names `ExcelCommandAttribute`, but the add-in registers no macro command today and an
XLL procedure name for `OnUndo` is unproven. `OnUndo` is also application-global and is
replaced by the next undoable action, so it is never the only route.

  **Amendment 2026-12-04.** The precondition is met and the spike is written, not yet run. An
  `OnUndo` registration can only name a macro, so [`CtrlZUndoPasteMacro`](../src/GanttCreator.AddIn/CtrlZUndoPasteMacro.cs)
  now carries an `[ExcelCommand]` attribute (`ExcelCommandAttribute` confirmed present in the
  installed Excel-DNA 1.9.0 metadata), records `gantt.undo.ctrlz invoked=true` and delegates to
  `UndoPasteCommand.RunForExcel`. [`probe-ctrl-z-undo.ps1`](../scripts/probe-ctrl-z-undo.ps1)
  measures the three acceptance facts — `OnUndo` accepted the name, `Application.Run` resolved the
  XLL macro, `Application.Undo` invoked it. Production still registers nothing; a failed spike keeps
  the ribbon button as the only route, exactly as the acceptance below requires.

  **Spike result 2026-12-05: FAIL, route not enabled.** Evidence in
  [`docs/evidence/ctrl-z-undo.md`](../docs/evidence/ctrl-z-undo.md). The add-in loads in the probe
  instance and `OnUndo` accepts the name, but `OnUndo` validates nothing: `Application.Run` cannot
  resolve `GanttCreatorUndoPaste` either bare or as `'<xll>'!GanttCreatorUndoPaste`, so
  `Application.Undo` never reaches it and the macro's record never appears. The first two runs named
  a macro that did not exist (the method was `UndoPaste`); it was renamed, pinned by a fact, and the
  failure survived. No `OnUndo` is registered; the ribbon button is the only route.

**Acceptance (OnUndo spike).** On the reference host, after a paste, `Application.OnUndo`
must resolve the Excel-DNA command and Ctrl+Z must invoke the same identity-based undo; the
undo must delete exactly the recorded `Id`s and a second undo must be a no-op. If the procedure
name does not resolve, the spike fails and production registers no `OnUndo`; the ribbon button
is the route and the status text says so.

**Regression.** The spike runs on every supported Excel build before the optional route is
enabled. A failed registration must degrade to the ribbon button, never to a broken Ctrl+Z. No
production code registers `OnUndo` until the spike passes; the test asserts the degradation.

## 9. Error handling and refusal taxonomy

Typed results, never exceptions across the command boundary:

| Refusal | Meaning |
| --- | --- |
| `ClipboardUnavailable` | existing token family; another window holds the clipboard past the deadline |
| `ClipboardEmpty` | no text, CSV or HTML payload |
| `HtmlPayloadUnreadable` | the CF_HTML header, fragment offsets or encoding cannot be validated |
| `UnsupportedFormat` | no tabular content, and no 2–4-column mapping can be found even in the preview |
| `TooManyRows` | row cap exceeded before any mutation |
| `DateOutOfRange` | a parsed date falls outside Excel's 1900-system serial range |
| `TypeRequiresParent` | the selected type needs a `ParentId` the paste cannot supply |
| `TypeNotSpanCapable` | the selected type cannot use `Finish` but a finish date was supplied |
| `TypeOptionsUnavailable` | `ITypeOptionsMaterialiser.EnsureCurrent()` refused; the batch was rolled back and the `TypeOptionsRefusalReason` is carried |
| `TableMissing` / `TargetProtected` / `ChartNotFound` | existing insert taxonomy |
| `WriteRefused` | nothing landed (insert refused) |
| `PartialWrite` | fewer rows landed than confirmed; names the rows that did |
| `ReadBackMismatch` | write succeeded but re-read disagrees |
| `UndoUnavailable` | undo cannot be proven safe now |

Warnings that do not block: duplicate description+dates that already exist; Excel serial date
interpretation; `ActualMarkerOnStartOnly` on a two-date row; extra ignored columns; a header row
skipped; a blank row converted to `Spacer`; a footer row ignored; a P6 WBS row converted to
`Spacer`; a footer/WBS row kept as `Spacer` with dates ignored. Duplicate `Activity ID` values
are not a warning.

## 10. Performance

Budgets, not calendar estimates:

- parse + map + classify + validate 1,000 rows in Core: under 250 ms on the reference host,
  pinned by a Core benchmark test;
- the silent path never opens a window, so the dominant cost is the multi-row insert; probe
  N = 1, 10, 100 and 1,000 below a selected row and record total and per-row time;
- write 1,000 rows: zero or one worksheet-row insert (the empty-body reusable blank row is
  zero); one table growth (`Resize` or the probed `ListRows.Add` loop); one `Value2` assignment;
  one Type-options pass; one height pass; one outline rebuild; one reserved-row pass; one
  refresh;
- preview grid uses `VirtualMode` if the probe shows handle cost above the budget;
- no per-cell COM, no `Thread.Sleep` (the clipboard reader's bounded poll is the only wait),
  no `Task.Run` around COM;
- a 2,000-row cap bounds the worst case and is reported as a typed refusal.

## 11. Data integrity

- Insert-only: no existing row is overwritten, reordered, or re-parented. The new rows go below
  the selection or at the end.
- Every pasted row receives a new `Id`; clipboard text can never supply `Id`, `ParentId`, or
  `StyleKey`. Pasted rows are top-level (`ParentId` blank).
- `Activity ID` is written when the header maps it and the column is included; otherwise blank.
  Duplicate values are allowed because the column is an analyst cross-reference, not identity.
- Blank rows become `Spacer` rows by default; footer rows default to `Ignore`; P6 WBS rows
  default to `Spacer`. The preview can change each option before anything is written.
- Dates are stored as dates, never as text, and through the existing worksheet date format.
- Validation remains authoritative: `Type` comes from the catalogue (including `Spacer`), and
  preview-excluded rows never reach the sheet.
- A Type-options refusal rolls the whole batch back before any success is reported.
- No writes to `_GanttCreatorConfig`; no new worksheet; no schedule data outside the visible
  table.
- A partial write is reported honestly and remains undoable.

## 12. Microsoft APIs and libraries

| Need | Capability | Notes |
| --- | --- | --- |
| Clipboard text | Win32 `OpenClipboard`, `GetClipboardData(CF_UNICODETEXT)`, `GlobalLock`, `GlobalSize`, `GlobalUnlock`, `CloseClipboard` | the current reader has only open/enumerate/close; add the data-handle calls to the same class or extracted type; no new package |
| Clipboard HTML | `RegisterClipboardFormat("HTML Format")`, then the CF_HTML header and byte offsets | always UTF-8; `StartHTML`/`EndHTML` may be `-1`; only a fallback; verify with fixtures |
| Row insertion and cell writes | Excel PIA via existing typed adapters | no `dynamic`, no new interop package |
| Table expansion | `ListObject.Resize(Range)`; `ListRows.Add` is one row per call | insert rows first; `Resize` moves no cells; route fixed by the probe |
| Undo | ribbon *Undo paste* over recorded `Id`s; `Application.OnUndo` only after a spike | identity check before any delete; batch delete through a narrow port |
| Type dropdown | `ITypeOptionsMaterialiser.EnsureCurrent()` returning `TypeOptionsMaterialiseOutcome` | a refusal rolls the batch back and carries the `TypeOptionsRefusalReason` |
| Application state | `IApplicationStateScope` (screen updating, events, alerts) | restored on dispose, per ADR-0020; the paste deliberately does not capture the selection |
| Status message | success via `RibbonStateService.WriteStatusBar`; advisories via `RibbonStatusBar.Warn` | best-effort; no modal fallback |
| Paste profile | Core `PasteProfile` (P6/Generic) with header, preamble and row-kind rules | no new dependency; the preview can override it |
| Spacer rows | `GanttEntityType.Spacer` through `GanttRowDefaults.Build` | structural type, `EntityDateMode.None`; blank description and dates |
| Activity ID | authoring text column | no uniqueness rule; duplicates are allowed |
| Preview UI | WinForms (`DataGridView`, `Form`) | already enabled in the AddIn project |
| Date parsing | `DateOnly.TryParseExact` with a cloned invariant culture and `TwoDigitYearMax = 2029` | no third-party parser |
| CSV/TSV parsing | hand-written scanner in Core | no dependency; quoting and newlines are the whole grammar |
| Tests | xUnit + existing Office contract/integration harnesses | no new framework |

### Verified PIA and clipboard members

| Type/member | Installed signature | Use |
| --- | --- | --- |
| `Range.get_Resize` | `Range get_Resize(object, object)` | the multi-row range for `EntireRow.Insert`; the VBA name is `Range.Resize`; `Range` has no `Resize` method |
| `Range.Insert` | `object Insert(object, object)` | insert rows |
| `Range.get_EntireRow` | `Range get_EntireRow()` | row insert |
| `Range.get_Value2` / `set_Value2` | `object` / `void set(object)` | matrix read/write |
| `Range.get_RowHeight` / `set_RowHeight` | `object` / `void set(object)` | row heights |
| `Range.get_Interior` | `Interior` | diagnostic-fill clear |
| `Range.get_Borders` | `Borders` | border re-assert |
| `Range.ClearContents` | `object ClearContents()` | rollback / reused blank |
| `Range.get_Validation` | `Validation` | Type column |
| `Validation.Add` | `void Add(XlDVType, object, object, object, object)` | list validation; `Formula1` is the fourth argument |
| `Validation.Delete` | `void Delete()` | stale rule replacement |
| `Validation.get_Formula1` | `string` | current-rule check; no `set_Formula1` on the class |
| `ListObject.Resize` | `void Resize(Range)` | table growth; no cells inserted or moved |
| `ListObject.get_DataBodyRange` | `Range` | body range |
| `ListObject.get_ListRows` / `get_ListColumns` / `get_Range` | `ListRows` / `ListColumns` / `Range` | table access |
| `ListRows.Add` | `ListRow Add(object)` | one row per call |
| `ListColumns.get_Count` | `int` | live table width |
| `_Worksheet.get_Rows` / `get_ListObjects` | `Range` / `ListObjects` | sheet access |
| `_Application.OnUndo` | `void OnUndo(string, string)` | optional spike only |
| `ExcelCommandAttribute` | Excel-DNA 1.9.0 | no `[ExcelCommand]` in `src/` today |
| CF_HTML | UTF-8, byte offsets, `StartHTML`/`EndHTML` may be `-1` | HTML fallback |
| Win32 clipboard | `GetClipboardData`, `GlobalLock`, `GlobalSize`, `GlobalUnlock`, `CloseClipboard` | add beside the existing open/retry surface |

No new production dependency, no external service, no network access.

## 13. Work breakdown

Proposed new roadmap row `R2.11` with letter-suffixed sub-items, following the repository's
insertion convention. Sizes are relative effort and risk, not calendar time.

| Item | Outcome | Size | Risk | Primary gates |
| --- | --- | --- | --- | --- |
| R2.11a | Core paste parser: one quoted-field scanner for tab/comma/semicolon, 2-4 column shapes, column-wide trailing trimming, `PasteProfile` (P6/Generic), P6 header/preamble aliases (including `wbs`, `activity type`, `planned`/`actual start`/`finish`, `activity id`), WBS/footer detection, blank/footer/WBS row kinds, bare `id` preview-only, `InputLineNumber`, row cap, description normalisation | M | Medium | Core unit tests; no Office |
| R2.11b | Core date normaliser (pinned 2029 pivot, wider patterns, time drop, Excel-range guard), P6 `A` marker, activity/milestone/Spacer classification, 4-column Activity ID drafts, draft-row mapper and draft-only validation; every new validator positively tested | M | Medium | Core tests; `GanttRowValidatorTests` additions |
| R2.11c | Clipboard text capability with one native authority; CF_HTML header handling; bounded open retry reused | S | Medium | Office contract tests with forced busy, empty and malformed HTML |
| R2.11d | Step 0 bulk-insert probe, ADR, then `InsertMany` (`get_Resize` accessor, header/append anchors, empty-body reusable blank row, live-range matrix width, Spacer/data heights through `Normalise`, Type-options Delete/Add/`Formula1` sequence and rollback, extracted post-insert pass) + read-back verification | L | High | probe script; Office contract + integration; architecture tests |
| R2.11e | Silent quick-paste command and `PastePreviewForm` fallback, split-button primary plus forced-preview menu, profile and row-handling options (Activity ID, blank/footer/WBS), per-row classified type, status-bar result with hidden-bar fallback, state scope, selection after paste, one refresh through `GanttRefreshOrchestrator`, ribbon wiring through `CommandBoundary`/`NotifyRibbonStateChanged`, accessibility checklist | M | Medium | AddIn tests; Office host gate; Narrator pass |
| R2.11f | Identity-based undo session and command with a batch-delete port, typed refusal when unsafe, session clear and idempotence; optional `OnUndo` spike | M | High | AddIn tests; live undo gate |
| R2.11g | Evidence, `docs/STATUS.md`, `docs/REPO-MAP.md`, entity-guide note if any table behaviour changed | S | Low | `verify-quick`, `verify`, link checks |
| R2.11h | P6 export-variant fixtures (planned, actual, mixed, 2/3/4-column, equal start/finish, whitespace/case `A`, P6 header aliases, `Activity ID`, WBS rows, blank rows, footer rows, preamble, header/no header, tab/comma, quoted names, trailing empty column, localised months, BOM) and the multi-row performance probe at 1/10/100/1,000 (insert, Type options, empty body, header anchor, resize, Spacer/data heights, column-wide trimming, table validation) | S | Medium | Core fixture tests; `scripts/probe-paste-multirow-insert.ps1`; recorded evidence |
| R2.11i | Architecture-contract checks: scene-first, chart sheet scoping, build-pipeline traceability, ribbon boundary wiring | S | Low | Architecture tests; `verify-quick`, `verify` |

Each item is one concern and normally one commit. R2.11d cannot start before its probe and ADR
are approved; R2.11f cannot start before R2.11d proves the appended `Id`s are exactly
reversible.

## 14. Risks and mitigations

| Risk | Severity | Mitigation |
| --- | --- | --- |
| Bulk table expansion differs from the measured single-row route | High | Step 0 probe; fallback to hoisted loop; divergence recorded |
| No native undo for COM writes | High | identity-based session; ribbon command primary; `OnUndo` only after a spike |
| Undo deletes the wrong rows after a later insert | High | store `Id`s, resolve and verify one contiguous block before deleting |
| Quoted TSV fields shift later columns | High | one quoted-field scanner for every delimiter; test a description containing a tab, comma and newline |
| Ambiguous `dd/MM` vs `MM/dd` corrupts dates | High | never guess; explicit choice; month-name formats promoted |
| Header detection false positive eats a real row | Medium | two-condition rule; ignored rows remain visible in preview |
| CF_HTML header or encoding parsed as data | Medium | byte read, header offsets, strict refusal, fixtures per source |
| Google Sheets HTML differs from Excel HTML | Medium | text payload wins; HTML is fallback; fixtures per source |
| Large paste freezes the UI | Medium | row cap, single matrix write, benchmark, virtual grid |
| Wrong type silently applied | Medium | classification is deterministic and named in the status line; the preview is one menu click away; undo is armed |
| A non-schedule three-column table pastes silently | High | forced **Paste with preview...** menu, status summary, undo; no modal |
| A hidden status bar loses the only confirmation | Medium | the enabled undo button and republished ribbon state are the fallback; the forced-preview menu is the accessible path; no modal |
| Silent success is not announced to a screen reader when the status bar is hidden | Medium | documented limitation; the forced-preview menu and the enabled undo button are the accessible alternatives |
| Type-options refusal after the batch is written | Medium | `EnsureCurrent` runs once; refusal rolls the whole batch back and returns the typed reason |
| Empty body leaves a trailing blank row | Medium | reuse `GetReusableInitialBlankRow` before inserting |
| A P6 equal-date milestone becomes a one-day bar | Medium | documented limitation; per-row Type override in the preview |
| A blank row becomes a Spacer where the analyst wanted no gap | Medium | default is visible in the preview; `Ignore` option |
| A footer or WBS row is misclassified as data | Medium | profile/keyword rules; preview shows the row kind and allows `Ignore`/`Spacer` |
| A WBS summary with dates is reduced to a Spacer and its dates are lost | Medium | default is `Spacer` per the owner ruling; preview offers `Activity` when dated |
| A 4-column payload maps `Activity ID` to the wrong column | Medium | the header must map `activity id` exactly once; otherwise preview |
| Both planned and actual date sets are mapped as one | Medium | date-column rule opens the preview; never guessed |
| A P6 preamble is skipped incorrectly | Medium | only recognized metadata tokens are skipped; any other preamble opens the preview |
| Localised month names are misread | Medium | English/ISO/numeric only; localised months open the preview |
| Duplicate Activity IDs are rejected by a future check | Low | duplicates are legal by decision; no uniqueness validator is added |
| Accessibility regression in a custom grid | Medium | keyboard-only gate; Narrator pass; text statuses |
| Clipboard held by another process | Low | existing bounded retry; typed failure, no sleep |
| Diagnostic fill or border inheritance on new rows | Medium | reuse ADR-0062 clearing and the guide's border rule; probe asserts both |
| P6 `A` marker stripped from a planned date | Medium | marker only on a date cell that parses after stripping; malformed otherwise; fixture matrix |
| Silent path classifies a planned row as actual | Medium | finish-marker-only rule; start-only marker is a warning; preview fallback on any doubt |
| Silent path inserts at the wrong anchor after a selection change | Medium | resolve the anchor once before mutation; never call `Insert` per row |
| `ListObject.Resize` is used as if it inserts rows | Medium | insert the rows first, then `Resize`; it moves no cells |
| Quick path and preview disagree on placement | Low | one placement authority: selected body row means below it, no selection means append |
| `Range.Resize` is used instead of the PIA `get_Resize` accessor | High | `get_Resize(object, object)` is the installed member; the contract test compiles the adapter call |
| WBS/footer rows are not detectable | High | §4.9 defines both; fixtures cover a WBS row with and without dates and a footer with and without a date |
| Spacer row is written at `GanttRowHeightPt` | High | pass the batch type texts to `Normalise`; probe asserts data 18pt and Spacer 9pt |
| Per-row trimming makes a rectangular 4-column table ragged | High | trim all-empty columns across the block; pad blank cells inside the used span |
| Type-options validation is deleted without re-adding | High | `EnsureCurrent` re-adds with `Formula1 = "=TypeOptions"`; contract test asserts Delete/Add/Formula1 |
| Refresh is bypassed by a direct shape write | High | paste writes table only; `GanttRefreshOrchestrator` steps 1-13 own the scene and shapes |
| Ribbon callback carries command logic | Medium | use `CommandBoundary` and the existing split-button/`NotifyRibbonStateChanged` pattern |

## 15. Testing approach

- **Core unit tests** — parser matrix (TSV, CSV, semicolon, quoted commas, doubled quotes,
  a quoted field containing a tab, embedded newlines, CRLF/LF/CR, trailing newline, trailing
  empty columns, adversarial input, 2,000+1 rows), P6 header aliases and `Activity ID`,
  blank/header/malformed/invalid counters, `InputLineNumber`, description normalisation, date
  matrix (every accepted pattern, ambiguity grouping, the 29/30 pivot boundary, leap day,
  invalid day/month, time-bearing values, Excel-range edges, serial, NBSP), mapping widths,
  draft-row construction, draft-only validation, 1-column refusal, 4-column Activity ID and
  4-column-without-ID preview, blank/footer/WBS row kinds, profile detection, preamble,
  duplicate Activity IDs allowed, localised months and BOM, and `Start == Finish` as an activity.
- **Positive validator tests** — one `[Fact]` per new refusal path, same commit.
- **Office contract tests** — clipboard reader forced busy, empty, success and a malformed
  CF_HTML header; batch appender over faked COM seams for every refusal, partial write,
  read-back mismatch, protection-first ordering, one call each for matrix write, Type options,
  outline rebuild and reserved-row normalisation, the empty-body reusable blank row, the header
  anchor, rollback on `TypeOptionsUnavailable`, a live-range matrix width when an optional
  column is absent, Spacer rows, Activity ID columns, and the profile/row-kind options; undo
  batch delete and idempotence.
- **Office integration tests** — live Excel: three rows from TSV; header plus blank plus
  malformed; 100-row paste; unique IDs; `Duration` after Refresh; borders and fills correct;
  padding row preserved; one coalesced render; the silent path inserts below the selected row,
  at the header anchor and at the append anchor and never opens a window; the forced-preview
  menu opens it; the preview opens on low
  confidence and re-parses when the date grouping changes; `Paste` is disabled with zero valid
  rows; the status-bar message is best-effort and a hidden bar does not open a modal; undo
  removes exactly the pasted `Id`s in one batch; undo refuses after a row is inserted above the
  pasted block; a second undo is a no-op. Add a 4-column Activity ID paste, a blank-row Spacer,
  a footer ignored, a WBS row as Spacer, and a P6 preamble skip.
- **P6 variant tests** — planned and actual activities, a start-only marker warning, 2/3/4-column
  rows, whitespace and case variants of the `A` marker, P6 header aliases, WBS/footer/preamble
  rows, duplicate Activity IDs, and a P6 row whose description ends in `A`.
- **CF_HTML tests** — UTF-8 bytes, `StartHTML`/`EndHTML` `-1`, CRLF/LF/CR header lines, a
  fragment with one table, a ragged table, and a truncated offset.
- **Probes** — `scripts/probe-paste-multirow-insert.ps1` measures N = 1, 10, 100 and 1,000
  below a selected row, at the header anchor and at the append anchor: insert, table
  absorption or `Resize`, matrix write, Type options, heights, borders, fills, padding, shapes,
  table validation, refresh and per-row cost. The P6 fixture matrix is a Core test and one live
  Office paste, not a separate host script.
- **Validation and refresh contract tests** — `EnsureCurrent` skips when current; stale rule
  runs `Delete` then `Add(xlValidateList, xlValidAlertStop, Type.Missing, "=TypeOptions",
  Type.Missing)` and sets the three flags; a refusal rolls the batch back; the paste command
  schedules one refresh and makes zero scene/shape/measurement calls.
- **Ribbon and architecture tests** — split-button callbacks route through `CommandBoundary`;
  `getEnabled` uses the Add gate; status uses `RibbonStateService.WriteStatusBar`; Core has no
  Office/WinForms/clipboard reference; no `Task.Run` around COM; no `Thread.Sleep`; no second
  table or helper sheet; no `dynamic`; scene-first and chart-scoping assertions.
- **Step 0 / OnUndo gates** — the probe acceptance matrix in §6.3 is the R2.11d gate. The
  `OnUndo` spike in §8 is optional; its acceptance and regression checks are the R2.11f gate.
- **Manual Office gate** — clipboard from Excel, Google Sheets, a CSV file and a plain-text
  editor; keyboard-only run; Narrator spot-check, including the hidden-status-bar case through
  the forced-preview menu; visual confirmation of borders, fills, chart refresh and undo.
- **Golden images** — none expected; if the scene changes, that is a defect, not a golden
  update.

Commands: targeted `dotnet test`, then `pwsh -NoProfile -File scripts/verify-quick.ps1`,
`pwsh -NoProfile -File scripts/verify.ps1`, and `pwsh -NoProfile -File scripts/verify-office.ps1`
for the live gate.

## 16. Dependencies

- R2.8 add-row commands (landed) and their insertion invariants.
- R2.9 type catalogue materialisation (code present; its Excel dropdown/paste evidence is still
  open). The parser must not bypass type validation.
- R5.11 / ADR-0050 coalesced automatic refresh.
- ADR-0035, ADR-0036, ADR-0038 insertion, anchoring and reserved-row rules.
- ADR-0062 diagnostic-fill clearing on insert.
- ADR-0008 D4 protection-first; ADR-0042 destructive-command confirmation.
- ADR-0020 application state save/restore; ADR-0055 protection window.
- ADR-0016 date display and culture invariance.
- `ITypeOptionsMaterialiser` / `TypeOptionsMaterialiseOutcome` and the empty-body
  `GetReusableInitialBlankRow` obligation from the single-insert path.
- `IParentChildMutator` for the batch-delete port (its current `Remove` is selection-based).
- `Spacer` (`EntityDateMode.None`) and `GanttRowDefaults.Build` for the structural rows; no
  schema column is added.
- Excel-DNA 1.9 `ExcelCommandAttribute` and registration for the optional `OnUndo` spike
  (unproven; the ribbon command is the primary route).
- WinForms, already enabled in the AddIn project.
- `GanttRefreshOrchestrator` steps 1-13 for the scene-first refresh handoff.
- `ExcelTypeOptionsMaterialiser.ApplyColumnValidation` for the `Delete`/`Add`/`Formula1`
  sequence; `ITypeOptionsMaterialiser.EnsureCurrent` for the current-rule check.
- `RibbonControlIds`, `GanttRibbon`, `CommandBoundary`, `RefreshSheetCommand` and
  `RibbonStateService` for the split-button and status wiring.

## 17. Resolved decisions

1. The paste is a two-to-four-column projection onto five authoring columns; `Type` is
   classified per row and never pasted.
2. Placement is directly below the selected body row; a header selection inserts at the top of
   the body; the last row or no usable selection appends at the end.
3. Ambiguous numeric dates are never guessed; they route to the preview, where the analyst
   chooses Day first or Month first.
4. The row cap is 2,000. The description cap is 1,024 characters for the quick path; over-length
   rows route to the preview and are flagged, not truncated.
5. Undo is identity-based and ribbon-first; Ctrl+Z integration is optional and unproven.
6. The type list excludes `CriticalInterval` and every other parent-requiring type.
7. CF_HTML is validated against Microsoft's documented UTF-8 header plus one Excel and one
   Google Sheets fixture.
8. The roadmap row is R2.11a-i, with one ADR for bulk insert and one for undo.
9. A clipboard `Type` column is excluded from this increment.
10. The silent quick path is the default; the split-button menu forces the preview.
11. The §5.2 classification table is binding; a start-only marker on a two-date row is a
    warning, not a type change.
12. The P6 `A` marker accepts optional whitespace and case variation and never disambiguates
    day-first from month-first.
13. Pasted rows are top-level; no `ParentId` inference.
14. The probes cover 1/10/100/1,000 rows and the P6 export variants.
15. `Start == Finish` with both cells present is a one-day activity. A P6 equal-date milestone is
    a documented limitation; the preview's per-row Type override is the remedy.
16. A header selection is a valid silent anchor and inserts at the top of the body.
17. The preview maps an `activity id` header to the `Activity ID` column; the quick path
    includes it when the header maps it, and the preview can ignore it.
18. A hidden status bar loses the status line; the undo button and the republished ribbon state
    are the fallback, and no modal is opened.
19. A 4-column payload is a quick-path case only when the header maps `activity id`. Duplicate
    `Activity ID` values are legal and produce no warning.
20. Blank rows default to `Spacer`; footer rows default to `Ignore`; P6 WBS rows default to
    `Spacer`. The preview exposes `Spacer`/`Ignore` and, for a dated WBS row, `Activity`.
21. Paste profiles are auto-detected (P6/Generic) and overridable in the preview. A recognized
    P6 metadata preamble is skipped silently; any other preamble opens the preview.
22. Both planned and actual date sets, early/late columns, or an ambiguous profile open the
    preview; they are never guessed.
23. `Activity Type`/`Milestone` headers are preview-only classification hints, never a raw
    `Type` write.
24. BOM is stripped; English month names, ISO and numeric dates are accepted; localised month
    names open the preview.
25. `Range.get_Resize(object, object)` is the installed PIA accessor; `Range.Resize` is the VBA
    name and is not used in C#.
26. WBS and footer rows are detected by §4.9, not by "no dates" alone.
27. Empty columns are trimmed across the block; a blank `Activity ID` in one row does not change
    the table shape. Blank cells inside the used span are padded.
28. Spacer rows use `SpacerHeightPt`; data rows use `GanttRowHeightPt`. The batch passes its
    type texts to `IRowHeightNormalisationPort.Normalise`.
29. The 2,000 cap counts `RowsToWrite`, including Spacer rows.
30. Bare `id` is preview-only; the 4-column quick path requires `activity id`/`activityid`.
31. The P6 profile accepts `description` as the name alternative when another P6 signal exists;
    a recognized metadata preamble may contain a date and is still skipped.
32. Step 0 and the `OnUndo` spike keep the acceptance and regression checks in §6.3 and §8.

## 18. Architecture contracts

- **Scene-first.** The paste adapter writes table values only. `GanttRefreshOrchestrator` reads
  the full table and configuration, validates, builds the complete scene, translates it, and
  only then reconciles shapes (steps 1-13). The paste command never calls `SceneBuilder`,
  `SceneShapeRenderer`, `IShapeWritePort`, or `IPanelGridMeasurementPort`.
- **Chart sheet scoping.** The command resolves the active chart through
  `RefreshSheetCommand.TryResolveCommandChart` and passes the `GanttChartRef` to `InsertMany`.
  The table is that chart's `tblGanttData`/`tblGanttData_N`; there is no second helper sheet,
  no write to `_GanttCreatorConfig`, and no schedule row on the VeryHidden sheet.
- **Build-pipeline traceability.** No new build artifact. The probe writes its evidence to the
  existing probe artifact location; tests do not read `bin/`, `publish/`, or `coverage/`
  without naming the producing step. `verify-quick.ps1` is the every-commit gate, `verify.ps1`
  is branch-final, and `verify-office.ps1` is the live host gate.
- **COM and state.** All Excel calls run on the main STA; no `Task.Run` around COM; no
  `Thread.Sleep`; proxies are held locally and released by the existing ownership helpers.
  `IApplicationStateScope` suppresses screen updating, events and alerts and restores them on
  dispose; the chart protection window wraps the mutation.
- **Determinism.** Every pasted row gets a new `GanttRowId`; input order is preserved; dates use
  a cloned invariant culture with `TwoDigitYearMax = 2029`; no host culture or current time.
- **Boundaries.** Core has no Office, WinForms, clipboard, filesystem-dialog or UI reference. No
  new production dependency, external service, or network access.

## 19. Gate status

All gates are `Not run`. This document is a plan only; no source, schema, or test file was
changed. Revision 6 applies review 5 and the verified PIA signatures; the plan has not been
re-reviewed since.
