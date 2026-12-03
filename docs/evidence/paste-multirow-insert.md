# Evidence — paste multi-row insert (Step 0)

- Date: 2026-12-02
- Host: Excel 16.0, Windows 11 (x64)
- Script: [`scripts/probe-paste-multirow-insert.ps1`](../../scripts/probe-paste-multirow-insert.ps1)
- Raw result: [`docs/evidence/paste-multirow-insert.json`](paste-multirow-insert.json)
- Gate: plan §6.3 / [ADR-0080](../adr/0080-paste-bulk-row-insert.md)

## Command

```text
pwsh -NoProfile -File scripts/probe-paste-multirow-insert.ps1 -OutputPath docs/evidence/paste-multirow-insert.json
```

## Results

| Question | Count | ListRows before | ListRows after | Padding row | Time (ms) |
| --- | ---: | ---: | ---: | ---: | ---: |
| Q1 body anchor | 1 | 3 | 4 | 6.00 pt | 12.1 |
| Q2 header anchor | 1 | 3 | 4 | 6.00 pt | 0 |
| Q1 body anchor | 10 | 3 | 13 | 6.00 pt | 4.0 |
| Q2 header anchor | 10 | 3 | 13 | 6.00 pt | 0 |
| Q1 body anchor | 100 | 3 | 103 | 6.00 pt | 4.2 |
| Q2 header anchor | 100 | 3 | 103 | 6.00 pt | 0 |
| Q1 body anchor | 1,000 | 3 | 1,003 | 6.00 pt | 4.4 |
| Q2 header anchor | 1,000 | 3 | 1,003 | 6.00 pt | 0 |
| Q3 append + `Resize` | 10 | 3 | 13 | 6.00 pt | 19.0 |
| Q4 `ListRows.Add` loop | 10 | 3 | 13 | **15.00 pt** | 28.7 |
| Q5 one-shot `Value2` matrix | 10 | — | — | — | refused (see finding 4) |
| Q7 empty body | 0 | **1** | blank A2 | 15.00 pt | 0 |
| Q8 heights | 2 | 9.00 pt spacer | 9.00 pt | 18.00 pt data | 0 |

## Findings

1. **The bulk route works at both anchors.** One
   `Rows(anchor).Resize(N).Insert(xlShiftDown, xlFormatFromRightOrBelow)` created exactly N
   rows; the `ListObject` absorbed them and the padding row stayed at 6.00 pt. N = 1, 10, 100
   and 1,000 all passed, and 1,000 rows cost 4.4 ms.
2. **Append inserts first, then grows.** Inserting below the table and calling
   `ListObject.Resize` once grew the table by exactly N rows and kept the padding row at
   6.00 pt (19.0 ms for 10 rows).
3. **`ListRows.Add` is the fallback, not the default.** The 10-call loop reached the same row
   count but left the padding row at 15.00 pt and took 28.7 ms; it consumed the 6 pt reserved
   row, the defect the single-row path already fixes by inserting the worksheet row first.
4. **The PowerShell `Value2` matrix assignment was refused by the COM binder** with
   `Unable to cast object of type 'System.Object[,]' to type 'System.String'`. This is a
   PowerShell COM-binding limitation, not an Excel refusal: the C# PIA route the adapter uses
   (`Range.Value2 = object[,]`) is the production path, is already used by the single-row
   `WriteRow`, and is covered by the adapter contract test. A live C# batch write remains an
   R2.11d integration item; the probe records the limitation rather than treating it as pass.
5. **The "empty body" fixture was not empty.** A table created from `A1:F2` reports
   `ListRows = 1` even when its only body row is blank, so
   `GetReusableInitialBlankRow`'s `ListRows.Count == 0` trigger is not reached by this shape.
   The follow-up is either a header-only table probe or a blank-ListRow trigger; the paste
   adapter must not assume the reusable row exists.
6. **Per-row heights survive one normalisation.** A 9 pt `Spacer` row and an 18 pt data row
   kept their own heights, which is why `Normalise` must receive the batch's `Type` texts.

## Verdict

Q1-Q4 and Q8 pass. Q5 is a harness limitation covered by the C# contract test and one owed
live integration check. Q7 is a follow-up on the reusable-blank-row trigger. ADR-0080 is
accepted on this evidence with those two caveats recorded.
