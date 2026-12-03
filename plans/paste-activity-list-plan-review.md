# Review — paste activity list plan

VERDICT: Do not ship.
SCOPE: [`plans/paste-activity-list-plan.md`](paste-activity-list-plan.md), checked against the schema, row-insertion
adapter, clipboard reader, validator, refresh scheduler, ribbon, Excel-DNA 1.9.0 metadata and the
Excel 16.0 PIA. No production code was changed. Not reviewed: the proposed preview form's visual
design, and live Excel behaviour of the bulk append (no host run).
COUNTS: 1 blocker, 5 high, 7 medium, 2 low.

TOP RISK: the undo design keys on body-row indexes, so a row added after the paste can make undo
delete the analyst's row instead of the pasted one.

## Findings

| # | Severity | Where | Issue |
| --- | --- | --- | --- |
| 1 | P0 | plan §8 | Undo stores first/last body-row indexes; inserted rows shift them. Data loss. |
| 2 | P1 | plan §4.3 | TSV parsing ignores quoted fields, so a tab or quote inside a description shifts every later column. |
| 3 | P1 | plan §4.1 | `HTML Format` is read without the CF_HTML byte-offset header; the header or a wrong encoding can be parsed as data. |
| 4 | P1 | plan §4.6 | Trailing empty columns are not trimmed; a legitimate three-column copy with an empty fourth column is refused. |
| 5 | P1 | plan §8 | `Application.OnUndo` is made the primary undo route; it is global, transient, and XLL macro resolution is unproven. |
| 6 | P1 | plan §7.2 | The type combo can default to `Critical Interval`, which requires a `ParentId` the paste cannot supply, so every row is invalid. |
| 7 | P2 | plan §7.1 | Validating drafts together with existing rows attributes unrelated existing errors to the preview. |
| 8 | P2 | plan §5 | The two-digit-year pivot is described but not pinned; `TryParseExact` takes it from the culture calendar. |
| 9 | P2 | plan §5 | Accepted date patterns omit common forms and time-bearing values; dates outside Excel's serial range are not rejected before write. |
| 10 | P2 | plan §4.2 | A second clipboard reader cannot reuse the private native surface; it would duplicate the open/retry/close logic. |
| 11 | P2 | plan §6.2 | The plan says "expand the ListObject once" without naming the API; `ListRows.Add` adds exactly one row. |
| 12 | P2 | plan §6.2 | The N × 18 matrix repeats a latent width assumption in `WriteRow` that fails when an optional column is absent. |
| 13 | P2 | plan §6.2 | `InsertMany` lands in an already 1,222-line class with no extraction of the shared post-insert pass. |
| 14 | P2 | plan §7.2 | No selection-after-paste behaviour is stated. |
| 15 | P3 | plan §4.3 | The 1,024-character description cap is an unapproved product rule; Excel's cell limit is 32,767. |

## Detail

### 1. Undo by row index can delete the wrong rows (P0)

Where: plan §8.

What happens: the undo session stores the first and last appended body-row index and the
pre-paste body count. Undo then deletes that row range.

Why it matters: body-row indexes are not identities. The existing Add Row command inserts
*below the active cell* when the active cell is inside the table
([`ExcelGanttRowInserter.Insert`](../src/GanttCreator.Office/ExcelGanttRowInserter.cs:200)), and any
row inserted above the pasted block shifts it down. Undo would then delete rows the analyst
added, or a mix of pasted and original rows. That is silent data loss, which is the one failure
this plan must not have.

Proof: [`GanttRowId`](../src/GanttCreator.Core/GanttRowId.cs:5) states the rule: identity is
never derived from row number, because inserting and moving rows never rewrites a surviving
row's identifier. The plan's undo contradicts the repository's own identity rule.

Fix: store the pasted rows' `Id` values, not their positions. At undo time, read the table,
resolve each `Id`, refuse if any is missing or has moved outside the recorded block, then delete
by identity. Keep the index only as a fast path after the identity check passes.

Improved shape:

```csharp
public sealed record PasteUndoSession(
    GanttChartRef Chart,
    IReadOnlyList<GanttRowId> PastedIds);

// Undo: read the table, map Id -> body row, verify every id is present and contiguous,
// delete that block by row number only after the identity check, then refresh.
```

Behaviour change: none. The session carries identity instead of position.

### 2. TSV parsing ignores quoted fields (P1)

Where: plan §4.3.

What happens: the plan describes TSV as "tabs separate cells" and reserves quoting for CSV.

Why it matters: Excel and Google Sheets quote a text field that contains the delimiter, a
quote, or a newline. A description such as `Pump "A"` or a description containing a tab arrives
quoted. A naive `Split('\t')` then shifts `Start` and `Finish` by one column, so the wrong date
lands in the wrong cell or the row becomes malformed.

Proof: the plan's own CSV section lists quoted fields and doubled quotes; the TSV section does
not. The input is the same clipboard payload from the same hosts.

Fix: one quoted-field scanner in Core, parameterised by the delimiter (`\t`, `,`, `;`). It
handles doubled quotes, embedded delimiters and embedded newlines for all three. Add a test
with a quoted description containing a tab, a comma and a newline.

### 3. `HTML Format` is read without the CF_HTML header (P1)

Where: plan §4.1.

What happens: the plan treats the HTML clipboard payload as HTML and parses a table from it.

Why it matters: the `HTML Format` payload is a header
(`Version:0.9`, `StartHTML`, `EndHTML`, `StartFragment`, `EndFragment`) followed by the HTML
bytes. The offsets are byte offsets, and the payload is not UTF-16 text. Reading it with a
string API or ignoring the offsets can feed the header, or a truncated fragment, to the parser.
Google Sheets and Excel both publish this format.

Proof: the plan does not mention the header or byte offsets; the existing clipboard reader
returns only format names
([`IClipboardFormatReader`](../src/GanttCreator.Office/IClipboardFormatReader.cs:69)), so nothing
in the repository handles it today. **Unknown, to verify:** the exact CF_HTML header field
layout against Microsoft's HTML Clipboard Format documentation and one fixture from Excel and
one from Google Sheets.

Fix: read the format as bytes, decode with the declared encoding, honour `StartFragment` and
`EndFragment`, and fall back to text/plain whenever the text payload is tabular. If the header
cannot be validated, refuse rather than guess.

### 4. Trailing empty columns are refused (P1)

Where: plan §4.6.

What happens: the plan accepts 2 or 3 columns and refuses 4 or more.

Why it matters: a copied range that includes an empty fourth column produces four fields per
row. That is a normal user action, not malformed input. Refusing it makes a legitimate paste
fail with `UnsupportedColumnCount`.

Fix: trim leading and trailing all-empty fields from every parsed row before the width check.
Then map 2 or 3 non-empty columns. A genuinely 4-column payload with data in the fourth column
still refuses.

### 5. `Application.OnUndo` is the wrong primary undo route (P1)

Where: plan §8.

What happens: the plan makes `Application.OnUndo` the primary path and a ribbon button the
fallback.

Why it matters: `OnUndo` is application-global and holds one entry. Any later undoable user
action replaces it, so the hook is transient. The plan also cannot show that Excel accepts an
XLL macro name for the procedure. The ribbon button uses capabilities the add-in already
proves: a command, a table read, and a row delete.

Proof: the PIA exposes `_Application.OnUndo(string, string)` and `OnRepeat` (reflection on
`Microsoft.Office.Interop.Excel.dll` 16.0.0.0 from `exceldna.interop` 16.0.0). The Excel-DNA
1.9.0 integration assembly names `ExcelCommandAttribute` and the registration strings
`GetExcelCommands`/`RegisterCommands`, but no `[ExcelCommand]` exists anywhere in `src/`, and
whether the default host registers one without an explicit registration call is **unknown**.

Fix: make the ribbon *Undo paste* command the primary design, gated on the session and the
identity check from finding 1. Treat `OnUndo` as an enhancement only after a spike proves both
registration and XLL procedure resolution.

### 6. The type combo can select a type that cannot be pasted (P1)

Where: plan §7.2.

What happens: the preview type combo offers "activity types", defaulting to the current
Add-primary type.

Why it matters: the Add Activity split button can be set to `Critical Interval`
([`Ribbon.xml`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:41)). A Critical Interval
requires a `ParentId`; the paste cannot supply one, and
[`GanttValidationCodes.ParentMissingOrMalformed`](../src/GanttCreator.Core/GanttValidationCodes.cs:50)
blocks every such row. The preview would show zero ready rows with a parent error the analyst
cannot fix from the dialog.

Proof: `EntityTypeCatalog` marks `CriticalInterval` as a span but the validator requires a parent;
the plan's projection leaves `ParentId` blank.

Fix: restrict the combo to types whose default scaffold is valid with no `ParentId`, and show the
chosen type in the summary. If the Add primary is `Critical Interval`, default to
`As-Planned Activity` and say so in the dialog.

### 7. Combined validation pollutes the preview (P2)

Where: plan §7.1.

What happens: drafts are validated together with the existing rows.

Why it matters: [`GanttValidationIssue.RowNumber`](../src/GanttCreator.Core/GanttValidationIssue.cs:9)
identifies the body row. Existing invalid rows produce issues that have nothing to do with the
paste, and the preview cannot tell them apart from draft failures.

Fix: validate the draft batch alone. Draft `Id`s are new GUIDs and drafts carry no `ParentId`,
so no cross-row rule needs the existing rows. If a cross-check is wanted, filter issues to the
draft row-number range and label existing-row issues separately.

### 8. The two-digit-year pivot is not pinned in code terms (P2)

Where: plan §5.

What happens: the plan states a `00–29 → 2000–2029` pivot.

Why it matters: `DateOnly.TryParseExact` uses
`DateTimeFormatInfo.Calendar.TwoDigitYearMax` from the supplied culture. The pivot is therefore
a hidden dependency on the culture object, exactly the class of drift ADR-0016 forbids.

Fix: clone `CultureInfo.InvariantCulture`, set `DateTimeFormatInfo.Calendar.TwoDigitYearMax = 2029`
explicitly, and pass that culture to every `TryParseExact`. Test the boundary years 29 and 30.

### 9. Date coverage and Excel range gaps (P2)

Where: plan §5.

What happens: the accepted set omits `dd-MM-yyyy`, `yyyyMMdd`, and values with a time component.
It also accepts any `DateOnly` the parser produces.

Why it matters: CSV exports commonly use `20260105` and `05-01-2026`. Excel copies the displayed
text, so a date formatted with time arrives as `05/01/2026 00:00`. A parsed date outside Excel's
1900-system range (serial 1 to 2,958,465,
[`ExcelCellConverter`](../src/GanttCreator.Core/ExcelCellConverter.cs:35)) fails at write time.

Fix: add the patterns; drop a time component with a reported warning; reject out-of-range dates
with a typed `DateOutOfRange` using `ExcelCellConverter.MinSerial`/`MaxSerial`. Reuse
`ExcelDateSystemConverter` for serial input rather than a second range check.

### 10. The clipboard reader cannot reuse the private native surface (P2)

Where: plan §4.2.

What happens: the plan adds a new `IClipboardTextReader` beside the existing reader.

Why it matters: the P/Invoke surface (`OpenClipboard`, `CloseClipboard`,
`GetClipboardData` is not even declared yet) is a **private static partial class** inside
[`WindowsClipboardFormatReader`](../src/GanttCreator.Office/WindowsClipboardFormatReader.cs:284).
A new class duplicates the declarations and the 2-second open retry, which is the behaviour
that was measured and fixed on 2026-12-02.

Fix: add a `ReadText()` capability to the existing class (or extract one internal
`ClipboardNativeMethods` type and one open-retry helper), so there is one clipboard authority.
The new interface can still be narrow; the implementation stays single.

### 11. `ListRows.Add` adds one row (P2)

Where: plan §6.2.

What happens: the plan says "expand the `ListObject` once" but does not name the route.

Why it matters: the PIA signature is `ListRow Add(object)` — one row per call. An implementer
reading the plan may loop it N times, which is N COM calls and N table mutations, and the
existing append branch already shows `ListRows.Add` does not shift the sheet.

Fix: name `ListObject.Resize(Range)` as the candidate bulk expansion (verified signature), and
make the Step 0 probe compare `Resize` against the N-call loop on row count, padding row,
borders, fills and timing.

### 12. The N × 18 matrix repeats a latent width assumption (P2, pre-existing)

Where: plan §6.2; [`ExcelGanttRowInserter.WriteRow`](../src/GanttCreator.Office/ExcelGanttRowInserter.cs:1071).

What happens: the plan specifies a matrix of N × 18. The existing writer builds
`object[1, columnMap.Length]` and assigns it to `row.Range`.

Why it matters: `columnMap.Length` is the schema length (18). A pre-R5.14 workbook may lack the
optional `DateLabelPosition` column; `TryBuildColumnMap` then maps it to `-1` and returns true,
so the target row has 17 columns while the matrix has 18. The bulk write would inherit this
mismatch and fail or misalign. This is pre-existing and only touches the plan where it repeats
the assumption.

Fix: size the matrix from the live target range (`rowRange.Columns.Count`) or from the table's
`ListColumns.Count`, and index it through the column map. Add a contract test with an optional
column absent.

### 13. `InsertMany` grows a large class (P2)

Where: plan §6.2.

What happens: `InsertMany` is added to `ExcelGanttRowInserter`, which is 1,222 lines and already
owns protection, table discovery, parent decision, insertion, fill clearing, border repair,
outline rebuild and reserved-row normalisation.

Why it matters: a second entry point adds a second path that can skip one of those obligations.
The finding is a defect factory, not a style preference.

Fix: extract the shared post-insert pass (fill clear, border re-assert, reserved-row
normalisation, outline regroup) into one private routine with one call site per entry point.
Keep the single-row behaviour unchanged.

### 14. No selection-after-paste behaviour (P2)

Where: plan §7.3.

What happens: the plan does not say where the selection goes after a successful paste.

Why it matters: Add Row selects the inserted row through `IInsertedRowSelector`; users expect the
same. Selecting must not activate a sheet or change Excel state beyond the selection, which the
architecture tests already enforce.

Fix: select the first pasted body row through the existing selector, degrade to no selection on
a host refusal, and add it to the Office gate.

### 15. The description cap is an unapproved product rule (P3)

Where: plan §4.3.

What happens: descriptions over 1,024 characters are reported.

Why it matters: Excel's cell limit is 32,767 characters. 1,024 is a product choice, not a
platform limit, and the plan does not say why. It is listed as a decision, which is the right
place, but it should not be presented as a parsing constant.

## Microsoft tools and APIs checked

| Claim | Evidence | Status |
| --- | --- | --- |
| `Application.OnUndo(Text, Procedure)` and `OnRepeat` exist | Reflection over `Microsoft.Office.Interop.Excel.dll` 16.0.0.0, `_Application` and `ApplicationClass` both expose `Void OnUndo(System.String, System.String)` | fact |
| `ListRows.Add` adds one row | Reflection: `Microsoft.Office.Interop.Excel.ListRow Add(System.Object)` | fact |
| A bulk table-expansion API exists | Reflection: `Void Resize(Microsoft.Office.Interop.Excel.Range)` on `ListObject` | fact |
| A multi-row worksheet insert is possible | Reflection: `System.Object Insert(System.Object, System.Object)` on `Range`, and `get_EntireRow()` | fact (signature only; semantics need the probe) |
| Excel-DNA 1.9 has a command attribute | `ExcelDna.Integration.xml` documents `T:ExcelDna.Integration.ExcelCommandAttribute` as "For macro commands"; the name is present in the net6 assembly | fact |
| The add-in registers a macro command today | `search_files` over `src/` for `ExcelCommand` returns 0 | fact |
| `OnUndo` accepts an XLL macro procedure name | Not provable from metadata | unknown — needs a live spike |
| WinForms is available without a new dependency | [`GanttCreator.AddIn.csproj`](../src/GanttCreator.AddIn/GanttCreator.AddIn.csproj:31) sets `UseWindowsForms` | fact |
| CF_HTML header offsets | Not read in this session | unknown — verify against Microsoft's HTML Clipboard Format doc |
| `CF_UNICODETEXT` is format 13 | [`WindowsClipboardFormatReader`](../src/GanttCreator.Office/WindowsClipboardFormatReader.cs:252) | fact |

## What the plan gets right

- The 18-column schema, the five authoring columns and the need for a command-supplied `Type`
  are correct ([`GanttTableSchema.Default`](../src/GanttCreator.Core/GanttTableColumns.cs:316)).
- The COM-writes-are-not-undoable premise is correct and is already recorded in
  `docs/03-ROADMAP.md:131`.
- The clipboard port really is observe-only today, and the open retry really is the measured
  pattern to reuse.
- The row insertion obligations (protection first, padding row, reserved rows, fill clear,
  border re-assert, outline rebuild) are real and already implemented in one adapter.
- `Value2` matrix reads and writes, `GanttRowValidator`, the coalesced refresh scheduler and the
  thin command pattern are the right components to build on.
- Append-only placement, read-back verification, the row cap and "no new dependency" are sound.

## Decisions still open

- Identity-based undo versus the ribbon-only undo is the one decision that must be settled
  before R2.11d starts.
- Does the add-in want to register any Excel macro commands at all? Today it registers none.
- Is `Getter`-time type restriction (`Critical Interval` excluded) acceptable, or should the
  command read a parent from the selection?

NEXT: correct findings 1 to 6 in the plan, then re-review the writing increment (R2.11d) with
the Step 0 probe evidence. Code mode owns the plan edits; the probe is a live-host action.

## Revision 2/3 delta

Revision 2 resolved findings 1-15 in the plan: identity-based undo, quoted-field TSV, CF_HTML
offsets, trailing-column trimming, ribbon-first undo, restricted types, draft-only validation,
pinned year pivot, wider date coverage, single clipboard authority, named `ListObject.Resize`,
live-range matrix width, extracted post-insert pass, and selection after paste.

Revision 3 adds the silent quick-paste lane and the P6 classification, and corrects three
platform statements that were still implicit or stale.

### Platform claims re-validated

| Claim | Evidence | Status |
| --- | --- | --- |
| `Application.OnUndo(string, string)` exists | PIA reflection, `_Application` and `ApplicationClass` | fact |
| `ListRows.Add` adds exactly one row | PIA reflection: `ListRow Add(object)` | fact |
| `ListObject.Resize(Range)` exists but inserts and moves no cells | Microsoft Learn `ListObject.Resize`; PIA reflection | fact |
| `Range.Resize(RowSize, ColumnSize)`, `Range.RowHeight` and `Range.Value2` exist | Microsoft Learn `Range.Resize`; PIA reflection | fact |
| `ExcelCommandAttribute` exists in Excel-DNA 1.9.0 | `ExcelDna.Integration.xml` and assembly strings | fact |
| The add-in registers no macro command today | `search_files` for `ExcelCommand` in `src/` returns 0 | fact |
| The current clipboard reader has no data-handle P/Invokes | [`WindowsClipboardFormatReader`](../src/GanttCreator.Office/WindowsClipboardFormatReader.cs:284) declares open/close/enumerate/name/register only | fact |
| CF_HTML is UTF-8 with byte offsets; `StartHTML`/`EndHTML` may be `-1`; registered name `HTML Format` | Microsoft Learn, HTML Clipboard Format | fact |
| `GetInsertionPosition` returns body+1, `1` for the header, and append for the last row or outside the body | [`GetInsertionPosition`](../src/GanttCreator.Office/ExcelGanttRowInserter.cs:441) | fact |
| Non-critical types keep the position but may assign a `ParentId` | [`DecideParent`](../src/GanttCreator.Office/ExcelGanttRowInserter.cs:718) | fact |
| The four classified enum members exist | [`GanttEntityType`](../src/GanttCreator.Core/GanttEntityType.cs:22) | fact |
| `OnUndo` accepts an XLL macro procedure name | Not provable from metadata | unknown — spike only |

### Implementation findings added to the plan

1. Calling `Insert` once per row would reverse the pasted order, because every call re-reads
   the active cell. The plan now resolves one anchor and performs one multi-row insert.
2. `DecideParent` can assign a parent to the selected row's group, which would group only the
   first pasted row. The plan now makes pasted rows top-level and records the decision.
3. `ListObject.Resize` cannot create rows; the plan now inserts the rows first and resizes over
   the extended range.
4. The clipboard text path needs `GetClipboardData`, `GlobalLock`, `GlobalSize` and
   `GlobalUnlock` added beside the existing open/close/retry surface.
5. The quick path requires the table to be active and the active cell to be a body row; any
   other state falls back to the preview, which appends at the end.

No new blocker or high finding remains in the plan. The residual risk is the Step 0 bulk-insert
probe and the optional `OnUndo` spike; neither is on the silent path's critical path.

## Revision 5 review

VERDICT: Not implementation-ready until the five blocking corrections below land.
SCOPE: [`plans/paste-activity-list-plan.md`](paste-activity-list-plan.md) revision 5 (991
lines), checked against `GanttTableSchema`, `GanttRowDefaults`, `GanttRowValidator`,
`ExcelGanttRowInserter`, `ExcelRowHeightNormaliser`, `WindowsClipboardFormatReader`,
`RibbonStateService`/`RibbonStatusBar`, `ITypeOptionsMaterialiser`, `IApplicationStateScope`,
`IParentChildMutator`, Excel-DNA 1.9.0 and the Excel 16.0 PIA.
COUNTS: 0 data-loss blockers, 5 blocking corrections, 8 minor risks, 4 confirmations.

TOP RISK: the plan's C# range-resize snippet does not match the installed PIA accessor, so the
batch insert as written will not compile.

### Overall readiness

The feature set is coherent and fits the existing architecture. The schema is unchanged; the
18-column table and five authoring columns are correct; `Spacer` is a real type; `Activity ID`
has no uniqueness rule; the insertion path, Type-options rollback, fill/border pass, refresh
scheduler, identity-based undo and preview/quick split are all grounded in current code. The
remaining work is precision, not a redesign.

The five blocking corrections are:

1. the PIA `Range` accessor is `get_Resize`, not `Resize`;
2. WBS-row detection is not defined;
3. footer-row detection is not defined;
4. Spacer rows must receive `SpacerHeightPt`, not `GanttRowHeightPt`;
5. trailing-empty trimming is per row, which breaks a rectangular 3/4-column Activity ID table.

After those, the plan is implementation-ready for R2.11a/b/c. R2.11d stays gated by the Step 0
probe; R2.11f is independent of the probe.

### Blocking corrections

#### 1. `Range.Resize` is `get_Resize` in the installed PIA (P1)

Where: plan §6.2 step 4, line 503; §12 "Range.Resize" row.

What happens: the plan writes
`worksheet.Rows[anchorRow].Resize(insertCount, Type.Missing).Insert(...)`.

Why it matters: the installed `Microsoft.Office.Interop.Excel.Range` exposes a parameterised
property as `get_Resize(System.Object, System.Object)`. There is no `Resize` method on the
class. Microsoft Learn documents the VBA name `Range.Resize`; the C# PIA projection is
`get_Resize`. The snippet as written will not compile against `exceldna.interop` 16.0.0.

Proof: PIA reflection over `Microsoft.Office.Interop.Excel.dll` 16.0.0.0 returns
`Microsoft.Office.Interop.Excel.Range get_Resize(System.Object, System.Object)` on `Range`,
and no `Resize`. `Range.Insert(System.Object, System.Object)` and `get_EntireRow()` exist.

Fix: use `get_Resize(insertCount, Type.Missing)` in the plan, or wrap it in one tested helper
so the VBA name does not leak into C# guidance. Add a note that the PIA class exposes the
parameterised property through `get_Resize`. This corrects the earlier review's claim that
`Range.Resize` is the member name.

#### 2. WBS-row detection is undefined (P1)

Where: plan §4.5 row-kind table, §5.2 row-kind table, §4.8 P6 header handling.

What happens: the plan says P6 WBS rows default to `Spacer`, but no rule says how a row is
identified as a WBS row.

Why it matters: without a rule, a P6 summary row is either a data row (if it carries dates) or
malformed (if it does not). The default `Spacer` behaviour never fires, and the user's
requirement is not implementable.

Fix: define detection, in order:

- a `wbs`/`wbs code` header exists and the row's WBS cell is non-empty; or
- the P6 profile is active and the `Activity ID` matches the export's hierarchical WBS code
  pattern (for example `A.1`, `1.2.3`) and the row has no dates; or
- the P6 profile is active and the row's `Activity Type` says summary/WBS.

A row that merely lacks dates is not automatically a WBS row; it remains malformed unless one
of these signals fires. Add the rule to §4.5 and §4.8, and a fixture for each arm.

#### 3. Footer-row detection is undefined (P1)

Where: plan §4.5 row-kind table, §5.2 row-kind table, §4.8.

What happens: the plan says footer rows default to `Ignore`, but no rule says how a footer row
is identified.

Why it matters: P6 exports commonly end with `Total`, `Report date`, `Page`, `Generated` or
`Printed` rows. Without detection, a footer with a date can be read as a milestone and a footer
without a date becomes malformed. The default `Ignore` never fires.

Fix: define a footer as a **trailing** row after the last data row that meets either condition:

- the first cell is a known footer token (`total`, `report`, `page`, `generated`, `printed`,
  `date`, `filter`); or
- the row cannot form a data row (no description plus date shape) and every row after it is
  also non-data.

A data-shaped row is never a footer. Once a footer is found, all later rows are excluded from
data parsing. Add the rule and fixtures for a footer with a date and without one.

#### 4. Spacer height is `SpacerHeightPt`, not `GanttRowHeightPt` (P1)

Where: plan §6.2 step 8, line 527.

What happens: the plan says "set the N-row height once".

Why it matters: `GanttRowHeightPt` defaults to 18 and `SpacerHeightPt` to 9
([`GanttCatalogues.cs`](../src/GanttCreator.Core/GanttCatalogues.cs:281)). The scene draws a
Spacer lane at `SpacerHeightPt`
([`LaneMetricsResolver`](../src/GanttCreator.Core/Scene/LaneMetricsResolver.cs:70)), and the
normaliser accepts both the spacer height and the row type texts
([`ExcelRowHeightNormaliser.Normalise`](../src/GanttCreator.Office/ExcelRowHeightNormaliser.cs:173)).
Writing one height for the whole batch makes the worksheet Spacer 18pt while the chart lane is
9pt, or vice versa after the next Refresh.

Fix: call `Normalise` with the batch's type texts so data rows receive `GanttRowHeightPt` and
Spacer rows receive `SpacerHeightPt`; the single insert's `SetRowHeight` is a first pass only.
Add a probe assertion for a mixed batch: data rows 18pt, Spacer rows 9pt, chart lane and
worksheet row agree. This is the same authority the Refresh already uses
([`GanttRefreshOrchestrator`](../src/GanttCreator.Office/GanttRefreshOrchestrator.cs:693)).

#### 5. Trailing-empty trimming is per row and breaks rectangular tables (P1)

Where: plan §4.6, line 285; §4.7 "Trailing columns".

What happens: the plan trims leading/trailing all-empty fields **from every parsed row** before
the width check.

Why it matters: a 4-column table with a blank `Activity ID` in some rows trims those rows to 3
fields and leaves others at 4. The width check then sees inconsistent counts and opens the
preview, even though the table is rectangular and the user chose to include Activity ID. The
same happens whenever a trailing field is blank in one row but present in another.

Fix: trim all-empty **columns** across the block, using the header and every data row, then
require every row to have the same used width and pad blank cells inside that span. Do not
trim each row independently. Add tests for:

- 4 columns with a blank Activity ID in every row;
- 4 columns with Activity ID present in one row and blank in another;
- a genuinely empty fourth column that should collapse to 3.

### Minor risks

- **`id` alias is too broad (P2).** §4.4 and §4.6 map a bare `id` header to `Activity ID`, which
  makes a generic `ID, Description, Start, Finish` table a 4-column quick-path case. If the
  intent is the analyst's activity reference, require `activity id`/`activityid` for the
  4-column quick path; keep bare `id` preview-only.
- **P6 profile misses `Description` (P2).** §4.7/§4.8 require `activity id` + `activity name`.
  A P6 export using `Activity ID` + `Description` + dates is Generic, so preamble/WBS handling
  is skipped. Accept `description` as the name alternative when another P6 signal is present
  (`wbs`, `activity type`, actual/planned aliases, `A`).
- **Preamble date contradiction (P2).** §4.4 says any preamble row containing a date opens the
  preview; §4.8 skips recognized P6 metadata. A P6 title block usually contains a report date,
  so the first rule would always open the preview. Allow a recognized metadata row with a date
  to be skipped; only an unrecognized preamble opens the preview.
- **Header candidate in a preamble (P2).** A preamble row with two aliases and no date could be
  chosen as the header. State that the header candidate is the last alias-matching row before
  the first data-shaped row that yields a date.
- **Row cap vs `RowsToWrite` (P2).** §4.6/§17 do not say whether the 2,000 cap counts data rows
  or Spacer rows. A 2,000-data paste with 1,000 blanks produces 3,000 rows. Define the cap on
  `RowsToWrite` or on data rows with a separate Spacer allowance.
- **WBS as Spacer loses the WBS name (P3).** The owner's direction is `Spacer`; the preview
  should show the loss and offer `Activity` when the WBS row has dates. The plan says this, but
  the summary should name the count.
- **`Validation.set_Formula1` is not on the installed class (P3).** Reflection shows
  `Validation.Add(XlDVType, object, object, object, object)`, `Delete`, `get_Formula1` and
  `get_Formula2`; no `set_Formula1` on `Validation`. The plan does not claim it, and
  `ITypeOptionsMaterialiser` is the authority. No plan change; do not add a direct Formula1
  write.
- **`Spacer` dates warning (P3).** [`GanttRowValidator`](../src/GanttCreator.Core/GanttRowValidator.cs:278)
  marks dates on `Splitter`/`Spacer` as not used by the type. Spacer drafts write blank dates,
  so the warning is not reachable on the paste path; keep the draft blank.
- **`Activity ID` duplicates (P3).** Confirmed: [`GanttRowValidator`](../src/GanttCreator.Core/GanttRowValidator.cs:446)
  copies `ActivityId` and has no uniqueness rule. The plan's "duplicates allowed" is correct;
  the engine `DuplicateId` code applies only to the engine `Id`.

### Confirmed areas

- Schema: 18 columns, five authoring columns, `Activity ID` optional value, no uniqueness
  ([`GanttTableColumns.cs`](../src/GanttCreator.Core/GanttTableColumns.cs:316),
  [`GanttRowValidator.cs`](../src/GanttCreator.Core/GanttRowValidator.cs:446)).
- `Spacer`: real catalogue type, `EntityDateMode.None`, `Spacer` style preset
  ([`EntityTypeCatalog.cs`](../src/GanttCreator.Core/EntityTypeCatalog.cs:94),
  [`GanttCatalogues.cs`](../src/GanttCreator.Core/GanttCatalogues.cs:512)).
- `GanttRowDefaults.Build` supplies Id, Type and StyleKey by name for every type, including
  `Spacer` ([`GanttRowDefaults.cs`](../src/GanttCreator.Core/GanttRowDefaults.cs:37)).
- Placement: `GetInsertionPosition` returns body+1, `1` for the header, append for the last row
  or outside the body ([`ExcelGanttRowInserter.cs`](../src/GanttCreator.Office/ExcelGanttRowInserter.cs:441)).
- Empty-body reusable blank row:
  [`GetReusableInitialBlankRow`](../src/GanttCreator.Office/ExcelGanttRowInserter.cs:602).
- Type-options rollback:
  [`ITypeOptionsMaterialiser.EnsureCurrent`](../src/GanttCreator.Office/ITypeOptionsMaterialiser.cs:67),
  called after the matrix write in the single insert
  ([`ExcelGanttRowInserter.cs`](../src/GanttCreator.Office/ExcelGanttRowInserter.cs:350)).
- Post-insert pass: fill clear, border re-assert, reserved-row normalisation and outline regroup
  ([`ExcelGanttRowInserter.cs`](../src/GanttCreator.Office/ExcelGanttRowInserter.cs:293),
  [`ExcelRowHeightNormaliser.cs`](../src/GanttCreator.Office/ExcelRowHeightNormaliser.cs:173)).
- Clipboard: the current reader enumerates formats only and has no data-handle P/Invokes
  ([`WindowsClipboardFormatReader.cs`](../src/GanttCreator.Office/WindowsClipboardFormatReader.cs:284)).
- Refresh: the coalesced scheduler and `ScheduleAutomaticRefresh` are the existing path
  ([`GanttRefreshScheduler.cs`](../src/GanttCreator.AddIn/GanttRefreshScheduler.cs:45),
  [`RibbonStateService.cs`](../src/GanttCreator.AddIn/RibbonStateService.cs:489)).
- Status: `RibbonStatusBar.Warn` delegates to `RibbonStateService.WriteStatusBar`, and
  `IsStatusBarVisible()` exists
  ([`RibbonStatusBar.cs`](../src/GanttCreator.AddIn/RibbonStatusBar.cs:25),
  [`RibbonStateService.cs`](../src/GanttCreator.AddIn/RibbonStateService.cs:923)).
- State: `IApplicationStateScope` exposes suppress-screen/events/alerts and selection capture
  ([`IApplicationStateScope.cs`](../src/GanttCreator.Office/IApplicationStateScope.cs:39)); the
  plan correctly does not capture the selection on paste.
- Undo: `IParentChildMutator.Remove` is selection-based and per row
  ([`IParentChildMutator.cs`](../src/GanttCreator.Office/IParentChildMutator.cs:176)); the
  proposed batch-delete port is necessary.

### Microsoft metadata evidence

| Type/member | Installed signature | Status |
| --- | --- | --- |
| `Range.get_Resize` | `Range get_Resize(object, object)` | fact; the plan's `Resize(...)` is the VBA name |
| `Range.Insert` | `object Insert(object, object)` | fact |
| `Range.get_EntireRow` | `Range get_EntireRow()` | fact |
| `Range.get_Value2` / `set_Value2` | `object get`; `void set(object)` | fact |
| `Range.get_RowHeight` / `set_RowHeight` | `object get`; `void set(object)` | fact |
| `Range.get_Interior` / `get_Borders` | `Interior` / `Borders` | fact |
| `Range.ClearContents` | `object ClearContents()` | fact |
| `Range.get_Validation` | `Validation` | fact |
| `ListObject.Resize` | `void Resize(Range)` | fact; Microsoft Learn: no cells inserted or moved |
| `ListObject.get_DataBodyRange` | `Range` | fact |
| `ListObject.get_ListRows` / `get_ListColumns` / `get_Range` | `ListRows` / `ListColumns` / `Range` | fact |
| `ListRows.Add` | `ListRow Add(object)` | fact; one row per call |
| `ListColumns.get_Count` | `int` | fact |
| `_Worksheet.get_Rows` / `get_ListObjects` | `Range` / `ListObjects` | fact |
| `_Application.OnUndo` | `void OnUndo(string, string)` | fact |
| `Validation.Add` | `void Add(XlDVType, object, object, object, object)` | fact |
| `Validation.get_Formula1` | `string` | fact; no `set_Formula1` on the class |
| `ExcelCommandAttribute` | documented in `ExcelDna.Integration.xml` 1.9.0; assembly string present | fact; no usage in `src/` |
| CF_HTML | UTF-8, byte offsets, `StartHTML`/`EndHTML` may be `-1`, registered name `HTML Format` | fact, Microsoft Learn |
| `GetClipboardData`/`GlobalLock`/`GlobalSize`/`GlobalUnlock` | Win32, not in the Excel PIA; absent from the current reader | fact; the plan says add them |
| `OnUndo` accepting an XLL macro name | not provable from metadata | unknown — spike only |

### Required plan corrections

1. §6.2 step 4 and §12: replace `Resize(...)` with `get_Resize(...)` and note the PIA projection.
2. §4.5, §4.8, §5.2: add the WBS-row detection rule.
3. §4.5, §4.8, §5.2: add the footer-row detection rule.
4. §6.2 step 8: pass the batch type texts to `Normalise`; data rows `GanttRowHeightPt`,
   Spacer rows `SpacerHeightPt`; probe a mixed batch.
5. §4.6, §4.7: trim empty columns across the block, not per row; pad blank cells inside the
   used span.
6. §4.4/§4.6: require `activity id`/`activityid` for the 4-column quick path; keep `id`
   preview-only.
7. §4.7/§4.8: allow `description` as the P6 name alternative when another P6 signal exists.
8. §4.4/§4.8: allow recognized P6 metadata rows with a date to be skipped; only an
   unrecognized preamble opens the preview.
9. §4.7: state the header candidate is the last alias-matching row before the first
   data-shaped row.
10. §4.6/§17: define the 2,000 cap against data rows or `RowsToWrite`.

After corrections 1-5, the plan is implementation-ready for R2.11a/b/c. R2.11d remains gated by
the Step 0 probe; R2.11f can follow independently. No source, test, build or `docs/` file was
changed by this review.
