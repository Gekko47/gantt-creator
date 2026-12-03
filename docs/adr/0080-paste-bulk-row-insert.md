# ADR-0080 — Bulk row insert for a pasted activity list

- **Status**: **Accepted 2026-12-02** on the Step 0 probe evidence
  ([`docs/evidence/paste-multirow-insert.md`](../evidence/paste-multirow-insert.md)), with two
  recorded caveats: the PowerShell `Value2` matrix cell is a COM-binder limitation covered by
  the C# contract test and one owed live integration check, and the reusable-blank-row trigger
  remains a follow-up. `InsertMany` may now land.
- **Work item**: [`docs/work-items/R2.11-paste-activity-lists.md`](../work-items/R2.11-paste-activity-lists.md)
- **Plan**: [`plans/paste-activity-list-plan.md`](../../plans/paste-activity-list-plan.md)
  revision 6, §6.2-§6.3 and §13 R2.11d.
- **Amends**: nothing. **Related**: ADR-0008 D4 (protection first), ADR-0020 (application state
  scope), ADR-0035/0036/0038 (insert, anchoring, reserved rows), ADR-0050 (coalesced refresh),
  ADR-0062 (diagnostic fill cleared on insert), ADR-0078 (chart-scoped table).

## Context

The single-row `ExcelGanttRowInserter.Insert` path is measured and shipped. A paste writes
between one and 2,000 rows at one anchor, and calling `Insert` N times is explicitly rejected by
the plan: each call re-reads the active cell, reverses the order, and multiplies the table walks.

Two PIA facts shape the decision, both verified by reflection over
`Microsoft.Office.Interop.Excel.dll` 16.0.0.0 from `exceldna.interop` 16.0.0:

- `Range` exposes `get_Resize(object, object)` (the VBA `Range.Resize` property), not a `Resize`
  method.
- `ListRows.Add(object)` adds exactly one row per call; `ListObject.Resize(Range)` inserts and
  moves no cells (Microsoft Learn: "No cells are inserted or moved").

The single-row probe Q2 measured that a genuine worksheet `Rows.Insert(xlShiftDown)` inside a
table's range is absorbed by the `ListObject`; a row inserted below the table is not, which is
why the append branch pairs the insert with a table-growth call.

## Proposed decision

1. **One anchor, one worksheet insert.** Resolve the anchor once through the Add Entity rule
   (`GetInsertionPosition`). Insert N rows in one
   `worksheet.Rows[anchor].get_Resize(N, Type.Missing).Insert(xlShiftDown, xlFormatFromRightOrBelow)`.
2. **Empty body reuses the initial blank row.** `GetReusableInitialBlankRow` is the first
   destination and the worksheet insert count is N-1.
3. **Inside the table the `ListObject` absorbs the rows.** No `ListRows` call on that branch.
4. **Append inserts first, then grows the table once.** `ListObject.Resize` adopts rows that
   already exist; the header stays in place, the range overlaps the original and holds at least
   one data row. `ListRows.Add` is the measured fallback, one row per call, never the default.
5. **One `Value2` matrix** sized from the live target range (`rowRange.Columns.Count` or
   `ListColumns.Count`), never from the 18-column schema length, because an optional column such
   as `DateLabelPosition` may be absent.
6. **One Type-options pass.** `ITypeOptionsMaterialiser.EnsureCurrent()` runs once; a refusal
   restores the table range and padding row, deletes the inserted rows or clears the reused blank,
   and returns `TypeOptionsUnavailable`.
7. **Spacer heights are per row.** `IRowHeightNormalisationPort.Normalise` receives the batch's
   `Type` texts so `Spacer` rows land on `SpacerHeightPt` (9pt) and data rows on
   `GanttRowHeightPt` (18pt).
8. **One fill clear, one border re-assert, one outline rebuild, one refresh.** The post-insert
   pass is extracted and shared with the single insert; the refresh is the fixed
   `GanttRefreshOrchestrator` sequence.
9. **Read-back verification.** The inserted body rows are re-read and compared before success is
   reported; a mismatch is `PartialWrite`/`ReadBackMismatch`, never success from a non-throwing
   COM call.

## Consequences

- The bulk route keeps the existing protection-first rule and one application-state scope.
- A refused bulk route falls back to a hoisted row-insert loop (insert at `anchor + i`), not N
  calls to `Insert`; the fallback is a recorded divergence.
- No new worksheet, schema column, dependency, or write to `_GanttCreatorConfig`.
- The route is unproven until the probe measures N = 1, 10, 100 and 1,000 at the body, header and
  append anchors, including `Resize` versus `ListRows.Add`, matrix width, heights, borders,
  fills, shape anchoring, table validation, timing and the undo-stack expectation.

## Alternatives

- **N calls to `Insert`** — rejected: re-reads the active cell, reverses order, multiplies walks.
- **`ListRows.Add` loop as the default** — rejected unless the probe refutes the bulk route: one
  call per row is the comparison arm, not the primary.
- **`ListObject.Resize` alone** — rejected: it moves no cells, so it cannot create the rows.
- **A second helper sheet or staging table** — rejected by the one-table contract.

## Probe result

Run 2026-12-02 on Excel 16.0 (Windows 11 x64). One multi-row insert created exactly N rows at
the body and header anchors for N = 1, 10, 100 and 1,000; the `ListObject` absorbed them and the
6.00 pt padding row survived; 1,000 rows cost 4.4 ms. Append plus one `ListObject.Resize` grew
the table by 10 rows and kept the 6.00 pt padding row. The `ListRows.Add` loop reached the same
row count but left the padding row at 15.00 pt and took 28.7 ms, so it stays the fallback. A
9 pt spacer and an 18 pt data row kept their own heights after one normalisation.

Two cells are not closed by the probe: the PowerShell `Value2` matrix assignment is refused by
the COM binder (the C# PIA route is the production path and is contract-tested; one live C#
batch write is owed), and a table whose only body row is blank reports `ListRows = 1`, so the
`ListRows.Count == 0` reusable-row trigger needs a follow-up.

**Amendment 2026-12-03 — the reusable-row trigger is closed in code.** The probe's own Q7 shape
reports one ListRow, so the gate now accepts zero **or one** body row
(`ExcelGanttRowInserter.MayReuseInitialBlankRow`), while `GetReusableInitialBlankRow` still
refuses any row that holds a value; a one-row table with real data is untouched.
`Only_an_empty_or_single_row_table_offers_its_blank_row_for_reuse` pins the gate. The live
confirmation of the reused row's landed height on that shape is still owed.

## Acceptance

Accepted on the evidence above. The paste command may use the bulk route; the owed live C#
batch write and the reusable-row live confirmation are tracked in the work item, not treated as
passed.
