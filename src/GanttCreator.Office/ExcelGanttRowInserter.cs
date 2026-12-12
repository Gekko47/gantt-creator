using GanttCreator.Core;
using Microsoft.CSharp.RuntimeBinder;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

/// <summary>
/// Live guarded row inserter for the visible <c>tblGanttData</c> table.
/// Inserts one scaffold row relative to the active table cell, with deterministic
/// append fallback, and never renders or changes any other workbook state.
/// </summary>
public partial class ExcelGanttRowInserter(
    object? application,
    IWorksheetProtectionGuard? protectionGuard = null,
    ITypeOptionsMaterialiser? typeOptionsMaterialiser = null,
    IRowHeightNormalisationPort? rowHeightNormaliser = null,
    IOutlineGroupPort? outlineGroups = null,
    Action<string>? trace = null) : IGanttRowInserter, IGanttRowBatchAppender, ITableWalkSeams
{
    private readonly Excel.Application? _application = application as Excel.Application;

    /// <summary>
    /// Optional diagnostic sink for the group-aware parent decision and the regroup that follows
    /// it, or <see langword="null"/> for no trace.
    /// </summary>
    /// <remarks>
    /// Both lines exist because the decision and its consequence are one row apart in time but
    /// several components apart in code: the inserter chooses a <c>ParentId</c>, writes it, then
    /// the outline adapter rebuilds groups from a fresh read. A user report that "the new activity
    /// is not in the group" cannot distinguish "the parent was never assigned" from "the parent was
    /// assigned and the planner still dropped it", and the second is invisible in the sheet.
    /// </remarks>
    private readonly Action<string>? _trace = trace;
    private readonly IWorksheetProtectionGuard _protectionGuard =
        protectionGuard ?? new ExcelWorksheetProtectionGuard(application);
    /// <summary>
    /// The Type-column validation port, or <see langword="null"/> to build one over the chart
    /// being inserted into (ADR-0078 D4): Add Row on a duplicated chart must validate that
    /// chart's Type column, not the first chart's.
    /// </summary>
    private readonly ITypeOptionsMaterialiser? _typeOptionsMaterialiser = typeOptionsMaterialiser;

    /// <summary>
    /// The outline adapter, consulted after a successful positional
    /// insert so the native <c>-</c>/<c>+</c> controls reflect the
    /// new row's parent without waiting for the next Refresh (R5.13).
    /// Null in tests and when the host supplied no outline writer.
    /// </summary>
    private readonly IOutlineGroupPort? _outlineGroups = outlineGroups;

    /// <summary>
    /// The verified row-height normaliser, which owns the reserved rows below the body.
    /// </summary>
    /// <remarks>
    /// <para>
    /// <b>Why the inserter normalises at all (ADR-0038 D1).</b> The reserved rows below
    /// the body were only ever touched through Refresh, so on the Add-Activity path they
    /// kept Excel's default height. Measured live 2026-10-03: after Initialise plus
    /// three appends every row below the table read <b>15pt</b> -- so the anchor row was
    /// a 15pt strip instead of 0.25pt and the chart's bottom margin was ~30pt instead
    /// of 6pt. The anchor still worked as a cell anchor, so the bands stretched, which
    /// is exactly why the defect survived a green suite: it was invisible to every
    /// geometry assertion and obvious on screen.
    /// </para>
    /// <para>
    /// <b>Why this port rather than writing heights here.</b> The inserter performs the
    /// worksheet-row insert, so it is the component that knows which rows moved -- but it
    /// does not own row heights, and re-deriving "the row below the body" here would be
    /// the second authority ADR-0035 D2 was raised to remove. The normaliser resolves
    /// both rows from the body's MEASURED span and REFUSES rather than writing a row it
    /// cannot verify, which is the discipline this needs.
    /// </para>
    /// </remarks>
    private readonly IRowHeightNormalisationPort _rowHeightNormaliser =
        rowHeightNormaliser ?? new ExcelRowHeightNormaliser(application);

    /// <inheritdoc />
    public GanttRowInsertOutcome Insert(
        GanttEntityType type,
        Func<GanttRowId> nextId,
        GanttChartRef? chart = null)
    {
        // ADR-0008 D4: this is intentionally the first operation in the
        // mutating entry point, before any application/workbook/table access.
        ProtectionGuardOutcome protection = _protectionGuard.Query();
        if (protection != ProtectionGuardOutcome.NotProtected)
        {
            return GanttRowInsertOutcome.Refused(
                protection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? GanttRowInsertRefusalReason.NoActiveWorkbook
                    : GanttRowInsertRefusalReason.TargetProtected);
        }

        Excel.Application? application = _application;
        Excel.Workbook? workbook = application?.ActiveWorkbook;
        if (workbook is null)
        {
            return GanttRowInsertOutcome.Refused(GanttRowInsertRefusalReason.NoActiveWorkbook);
        }

        Excel.Sheets sheets = workbook.Sheets;
        if (!TryFindTable(sheets, chart, out Excel.Worksheet? worksheet, out Excel.ListObject? table) || worksheet is null || table is null
            || !TryBuildColumnMap(table, out int[]? columnMap) || columnMap is null)
        {
            return GanttRowInsertOutcome.Refused(GanttRowInsertRefusalReason.TableMissing);
        }

        ProtectionGuardOutcome targetProtection = _protectionGuard.QueryTarget(worksheet);
        if (targetProtection != ProtectionGuardOutcome.NotProtected)
        {
            return GanttRowInsertOutcome.Refused(
                targetProtection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? GanttRowInsertRefusalReason.NoActiveWorkbook
                    : GanttRowInsertRefusalReason.TargetProtected);
        }

        IReadOnlyList<object?> values = GanttRowDefaults.Build(type, nextId);
        Excel.ListRows rows = GetListRows(table);
        Excel.Range? reusableRow = GetListRowCount(rows) == 0 ? GetReusableInitialBlankRow(table) : null;

        // ADR-0035 D3 (superseding the append-only form), as corrected by ADR-0036 D5:
        // the new row goes immediately BELOW the active cell when the active cell is
        // inside the table, and APPENDS before the padding row otherwise. BOTH branches
        // now insert a genuine worksheet row, because ListRows.Add(position) does not
        // shift the sheet (probe Q1: delta=0 on every shape).
        //
        // Shape tracking needs NO write from this adapter. Measured 2026-10-03
        // (scripts/probe-rowinsert-anchoring.ps1): all four creation families the
        // renderer uses -- AddShape, AddLine, AddTextbox, and the milestone diamond --
        // report Placement = xlMoveAndSize straight out of Excel, and inserting a
        // worksheet row moved every one of them down exactly one body row height with
        // TopLeftCell following. ADR-0035 reached the same conclusion from an
        // AddTextbox-only probe; this probe closes the AddShape/AddLine gap that
        // probe left open.
        Excel.ListRow? newRow = null;
        Excel.Range rowRange;

        // Hoisted out of the insert block so the regroup can report WHICH body row it inserted:
        // the plan's refusal list is a set of row numbers, and without this the log cannot say
        // whether the new row was refused or some unrelated row was.
        int? insertedBodyRow = null;

        // Only the APPEND branch can lose the padding row, because only it depends on
        // the insert below the table having succeeded. A positional insert shifts the
        // sheet by itself, so its padding row is displaced by definition.
        bool paddingRowReserved = true;

        // R5.16: resolve the new row's parent BEFORE any worksheet mutation, so a
        // Critical Interval with no eligible parent refuses without touching the
        // sheet. The decision reads the body only when there is something to
        // decide (see DecideParent), which keeps the append and no-outline paths
        // read-free.
        int? position = reusableRow is null
            ? GetInsertionPosition(application!, table, rows)
            : null;
        ParentDecision parentDecision = DecideParent(type, table, position, columnMap);
        if (parentDecision.Refused)
        {
            return GanttRowInsertOutcome.Refused(
                GanttRowInsertRefusalReason.CriticalIntervalRequiresParent);
        }

        position = parentDecision.Position;
        if (parentDecision.ParentId is not null)
        {
            values = WithParentId(values, parentDecision.ParentId);
        }

        if (reusableRow is not null)
        {
            // An initialised table whose body is empty can still own one blank row
            // that Excel does not count as a ListRow. Reusing it keeps the first
            // insert from leaving a trailing blank row inside the table, and is
            // independent of WHERE the row goes.
            rowRange = reusableRow;
        }
        else
        {
            insertedBodyRow = position;

            // BOTH branches insert a genuine WORKSHEET row, because
            // ListRows.Add(position) does NOT shift the sheet. Measured
            // 2026-10-03 (scripts/probe-positional-insert.ps1, Q1): adding at
            // position 2 moved all three probe shapes by delta=0 and pushed the row
            // below the table from 6pt to 15pt -- it rearranges rows INSIDE the
            // table and consumes the padding row, leaving every shape and cell
            // below untouched. That is the reported symptom exactly: the table's
            // row data moves, the cells and Gantt shapes do not.
            //
            // A real worksheet row insert does both. Q2 of the same probe:
            // Rows(3).Insert(xlShiftDown) inside the table's range moved all three
            // shapes by delta=18 with TopLeftCell following, AND auto-expanded the
            // ListObject into the new row (ListRows 3 -> 4) whose cell accepted a
            // written value (Q3). So the positional branch needs no ListRows call at
            // all -- the table absorbs the inserted row itself.
            //
            // This corrects ADR-0035 D3, which asserted the positional branch
            // "already inserts a real worksheet row". It does not.
            bool insideTable = position is not null;

            // Inside the table for a positional insert, so the ListObject absorbs the
            // row. One past the table's last row for an append, so the padding row is
            // displaced rather than consumed -- Q4 measured that a row inserted below
            // the table does NOT auto-expand it, which is why the append branch still
            // follows its insert with ListRows.Add().
            bool inserted = insideTable
                ? InsertWorksheetRow(
                    table,
                    GetRangeRow(GetTableRange(table)) + position!.Value)
                : InsertWorksheetRowBelowTable(table);

            // A REFUSED POSITIONAL insert is not a degraded insert, it is the wrong
            // row. `GetListRowAt(rows, position)` reads whatever row already occupies
            // that position, so continuing would hand the host a bulk write aimed at
            // the USER'S EXISTING ROW: the scaffold values would overwrite real
            // schedule data and report success. This is the only path where a refusal
            // can corrupt, so it refuses before the read.
            //
            // The append branch deliberately does NOT refuse here (ADR-0035 D3): its
            // `AddRow` creates a genuine new row even when the push-down below the
            // table failed, so the row exists and only the padding row was lost --
            // which `paddingRowReserved` reports instead.
            if (insideTable && !inserted)
            {
                return GanttRowInsertOutcome.Refused(GanttRowInsertRefusalReason.RowInsertRefused);
            }

            paddingRowReserved = insideTable || inserted;

            try
            {
                newRow = insideTable ? GetListRowAt(rows, position!.Value) : AddRow(rows);

                rowRange = GetRowRange(newRow);

                // The height is NOT right by Excel's format inheritance: the insert copies
                // from the row BELOW (xlFormatFromRightOrBelow), so an appended row inherits
                // the 6pt reserved row's height. Writing the token is therefore load-bearing
                // here, not merely this add-in taking ownership of a host behaviour.
                SetRowHeight(rowRange, GanttCatalogues.MetricDefault("GanttRowHeightPt"));
            }
            catch (System.Runtime.InteropServices.COMException ex)
            {
                // Creating or sizing the row is the same class of host refusal as
                // writing it, and it is guarded on the same terms (ADR-0008 D4). These
                // three calls were unguarded while `WriteRow` was not, so a refusal
                // here escaped into the Ribbon callback with the worksheet row already
                // inserted -- the sequence stopped partway and nothing said so.
                //
                // `RowWriteRefused` is the honest reason: the row IS in the worksheet,
                // because the insert that precedes these calls succeeded.
                _ = ex;
                return GanttRowInsertOutcome.Refused(GanttRowInsertRefusalReason.RowWriteRefused);
            }

            // R5.16: the parent (if any) was resolved BEFORE the insert by
            // DecideParent and is already written into `values`. Nothing here
            // reads the user's rows after the row-creation seams.
        }

        try
        {
            WriteRow(rowRange, values, columnMap);
        }
        catch (System.Runtime.InteropServices.COMException ex)
        {
            // The worksheet row is ALREADY inserted at this point. Reporting this as
            // "the row was not added" would be a claim the user can disprove by looking
            // at the sheet, so it is reported as added-but-not-completed instead.
            //
            // This is the guard the sibling helper has always had (ADR-0008 D4: a host
            // refusal is reported, never thrown into the Ribbon callback). GetListRowAt,
            // AddRow and SetRowHeight were left unguarded, and a live workbook produced
            // exactly that: the insert sequence aborted partway and the plot was left
            // at its old extent, which reads as "the bands did not stretch".
            _ = ex;
            return GanttRowInsertOutcome.Refused(GanttRowInsertRefusalReason.RowWriteRefused);
        }

        // A NEW ROW INHERITS THE PREVIOUS ROW'S DIAGNOSTIC FILL.
        //
        // Measured on Excel 16.0 (scripts/probe-insert-border-inheritance.ps1, phase B): the
        // row an Add creates comes out carrying the pastel Start/Finish fill of the row it
        // was formatted from, even with xlFormatFromRightOrBelow. Clearing the fill here is
        // what stops that inheritance at the source: the validation report then paints
        // exactly the findings it reads, and a row that a Type does not date (a milestone's
        // Finish) is never born pink. Without it the fill is invisible to the highlighter's
        // tracker - it never wrote it - so nothing could ever clear it.
        //
        // One COM call on the new row only, and only after the values are written. A host
        // refusal is cosmetic and is traced rather than thrown (ADR-0008 D4).
        try
        {
            ClearRowFill(rowRange);
        }
        catch (System.Runtime.InteropServices.COMException ex)
        {
            _trace?.Invoke(
                "gantt.add.fill-clear refused: the new row may keep the previous row's diagnostic fill. "
                + ex.Message);
        }


        // The table's EXTENSION is what loses the one rule the validation report paints
        // over. Measured on Excel 16.0 by scripts/probe-insert-border-inheritance.ps1
        // (phases B and G): with the report's pastel fill on BOTH cells of a body row, the
        // next Add leaves that row's shared Start|Finish rule reading xlNone through
        // Borders AND DisplayFormat, while every other boundary on the same row keeps its
        // rule - so the pair reads as one continuous fill and the report looks like "the
        // Start/Finish divider is missing on the rows that were added". Those two cells
        // are the only adjacent pair the report fills, which is why only that boundary was
        // ever reported, and why a LineStyle-only assertion on the unfilled table passes.
        //
        // The repair is the write Initialise already makes, re-asserted after the insert:
        // phase G3 reads every boundary back as continuous on every row, and G4 shows the
        // repair survives the next Add. COLOUR ONLY - the outside weights are untouched by
        // the defect, and Border.Weight is a closed set this pass must not second-guess.
        //
        // A host refusal here is cosmetic and must not fail an insert that already landed:
        // it is traced, not thrown (ADR-0008 D4).
        try
        {
            EnsureTableBorderColour(table);
        }
        catch (System.Runtime.InteropServices.COMException ex)
        {
            _trace?.Invoke(
                "gantt.add.border-colour refused: the table's cell-border colour was not re-asserted. "
                + ex.Message);
        }

        // R5.13: rebuild the native outline from the post-insert table so the
        // -/+ controls reflect the new row's parent immediately, mirroring the
        // parent/child mutator's Finish. A regroup refusal degrades to the
        // pre-D12 behaviour -- the insert stands and the next Refresh rebuilds
        // the outline -- rather than failing work that already landed.
        RegroupOutline(table, columnMap, insertedBodyRow, chart);

        // The materialiser is COM work too: it re-applies the Type column's list
        // validation when the name or the rule has gone stale, and the host refuses
        // `Validation.Add` on some workbooks with 0x800A03EC. This call was the last
        // unguarded COM entry in this method, and a live workbook proved what that
        // costs: the exception escaped into the Ribbon callback AFTER the row was
        // written, so the user got the generic "Excel could not complete the
        // operation" dialog, a scaffold row with no dates, and a refresh that
        // reported two validation errors against it. A host refusal here is now the
        // typed `TypeOptionsUnavailable`, and it takes the rollback below -- which is
        // what this block always intended to do.
        ITypeOptionsMaterialiser materialiser =
            _typeOptionsMaterialiser ?? new ExcelTypeOptionsMaterialiser(_application, chart: chart);
        bool typeOptionsSucceeded;
        try
        {
            typeOptionsSucceeded = materialiser.EnsureCurrent().Succeeded;
        }
        catch (System.Runtime.InteropServices.COMException ex)
        {
            _ = ex;
            typeOptionsSucceeded = false;
        }

        if (!typeOptionsSucceeded)
        {
            if (newRow is not null)
            {
                DeleteRow(newRow);
            }
            else
            {
                ClearRange(rowRange);
            }

            return GanttRowInsertOutcome.Refused(GanttRowInsertRefusalReason.TypeOptionsUnavailable);
        }

        // ADR-0038 D1: restore the reserved rows below the body NOW, not at the next
        // Refresh. Every insert displaces them, so this is the point at which their
        // heights are wrong; leaving it to Refresh meant the sheet sat wrong for as
        // long as the user did not refresh, which the live gate caught as 15pt rows.
        //
        // Deliberately AFTER WriteRow and the Type options: the body must already
        // include the new row, because the normaliser derives the anchor and padding
        // rows from the MEASURED body span. Doing it earlier would resolve them
        // against the pre-insert body and write to the wrong rows.
        //
        // A COMException here is a host refusal, not a fault: the row is written and
        // must not be reported as a failed insert. It is caught here and reported as an
        // un-normalised margin -- the same fact the normaliser's own typed refusal
        // produces -- so a refusal cannot escape `Insert` after the row is on the
        // sheet.
        bool reservedRowsNormalised;
        try
        {
            reservedRowsNormalised = _rowHeightNormaliser.Normalise(
                GanttCatalogues.MetricDefault("GanttRowHeightPt"),
                GanttCatalogues.MetricDefault("SplitterHeightPt"),
                GanttCatalogues.MetricDefault("SpacerHeightPt"),
                GanttCatalogues.MetricDefault("PeriodBandHeightPt"),
                GanttCatalogues.MetricDefault("YearBandHeightPt"),
                GanttCatalogues.MetricDefault("ChartPaddingRowHeightPt"),
                GanttCatalogues.MetricDefault("ChartAnchorRowHeightPt"),
                chart: chart).Succeeded;
        }
        catch (System.Runtime.InteropServices.COMException ex)
        {
            _ = ex;
            reservedRowsNormalised = false;
        }

        return GanttRowInsertOutcome.Ok(
            newRow is null ? 1 : GetRowIndex(newRow),
            paddingRowReserved,
            reservedRowsNormalised);
    }

    /// <summary>Reads one worksheet row's height. Test seam over <c>Range.RowHeight</c>.</summary>
    /// <param name="worksheet">The worksheet.</param>
    /// <param name="worksheetRow">The one-based worksheet row.</param>
    /// <returns>The row height in points.</returns>
    internal virtual double GetWorksheetRowHeight(Excel.Worksheet worksheet, int worksheetRow)
    {
        ArgumentNullException.ThrowIfNull(worksheet);
        Excel.Range rowRange = worksheet.Rows[worksheetRow];
        return rowRange.RowHeight;
    }

    /// <summary>Inserts <paramref name="count"/> worksheet rows at one anchor. Test seam.</summary>
    /// <param name="table">The Gantt table.</param>
    /// <param name="worksheetRow">The one-based worksheet row to insert at.</param>
    /// <param name="count">The number of rows to insert.</param>
    /// <returns><see langword="true"/> when the insert succeeded.</returns>
    internal virtual bool InsertWorksheetRows(Excel.ListObject table, int worksheetRow, int count)
    {
        ArgumentNullException.ThrowIfNull(table);
        ArgumentOutOfRangeException.ThrowIfLessThan(worksheetRow, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(count, 1);

#pragma warning disable CA1031
        try
        {
            if (table.Parent is not Excel.Worksheet worksheet || worksheet.Rows is not { } rows)
            {
                return false;
            }

            // Hold the indexed row in a statically typed local. `Worksheet.Rows` is
            // dynamic in the Excel-DNA interop, and a member call chained onto the
            // indexer binds through the runtime binder, which then looks for the PIA
            // accessor name (`get_Resize`) on the COM object and fails live with
            // RuntimeBinderException (operation GC-20261203-085920-309-01). The typed
            // local makes the accessor a static interface call.
            Excel.Range rowRange = rows[worksheetRow];
            Excel.Range target = ResizeRowRange(rowRange, count);
            target.Insert(_excelShiftDown, _excelFormatFromRightOrBelow);
            return true;
        }
        catch (Exception ex) when (ex is System.Runtime.InteropServices.COMException or InvalidCastException or ArgumentException or RuntimeBinderException)
        {
            _ = ex;
            return false;
        }
#pragma warning restore CA1031
    }

    /// <summary>Resizes a range. Test seam over <c>Range.get_Resize</c>.</summary>
    /// <param name="range">The source range.</param>
    /// <param name="rowCount">The new row count.</param>
    /// <param name="columnCount">The new column count.</param>
    /// <returns>The resized range.</returns>
    internal virtual Excel.Range ResizeRange(Excel.Range range, int rowCount, int columnCount) =>
        range.get_Resize(rowCount, columnCount);

    /// <summary>
    /// Resizes a one-row range to <paramref name="rowCount"/> rows while keeping its
    /// columns. Test seam over <c>Range.get_Resize</c>.
    /// </summary>
    /// <param name="range">The one-row source range.</param>
    /// <param name="rowCount">The new row count.</param>
    /// <returns>The resized range.</returns>
    internal virtual Excel.Range ResizeRowRange(Excel.Range range, int rowCount) =>
        range.get_Resize(rowCount, Type.Missing);

    /// <summary>Reads a range's live column count. Test seam.</summary>
    /// <param name="range">The range.</param>
    /// <returns>The column count.</returns>
    internal virtual int GetRangeColumnCount(Excel.Range range) => range.Columns.Count;

    /// <summary>Reads a range's first worksheet column number. Test seam.</summary>
    /// <param name="range">The range.</param>
    /// <returns>The one-based worksheet column.</returns>
    internal virtual int GetRangeColumn(Excel.Range range) => range.Column;

    /// <summary>Reads one cell's raw value from a range. Test seam over <c>Range.Cells</c>.</summary>
    /// <param name="range">The range to read.</param>
    /// <param name="row">The one-based row index within the range.</param>
    /// <param name="column">The one-based column index within the range.</param>
    /// <returns>The cell's <c>Value2</c>.</returns>
    internal virtual object? GetCellValue(Excel.Range range, int row, int column)
    {
        Excel.Range cell = range.Cells[row, column];
        return cell.Value2;
    }

    /// <summary>Writes one cell of a range. Test seam over <c>Range.Cells</c>.</summary>
    /// <param name="range">The range to write into.</param>
    /// <param name="row">The one-based row index within the range.</param>
    /// <param name="column">The one-based column index within the range.</param>
    /// <param name="value">The value to write.</param>
    internal virtual void WriteCell(Excel.Range range, int row, int column, object? value)
    {
        Excel.Range cell = range.Cells[row, column];
        cell.Value2 = value;
    }

#pragma warning disable CA1814 // The matrix is the Excel Range.Value2 SAFEARRAY shape.
    /// <summary>Grows the table to the supplied range. Test seam over <c>ListObject.Resize</c>.</summary>
    /// <param name="table">The table.</param>
    /// <param name="range">The new table range.</param>
    internal virtual void ResizeTable(Excel.ListObject table, Excel.Range range) => table.Resize(range);

    /// <summary>Writes one Value2 matrix. Test seam over <c>Range.Value2</c>.</summary>
    /// <param name="range">The target range.</param>
    /// <param name="matrix">The matrix.</param>
#pragma warning disable CA1814 // Excel Range.Value2 requires a rectangular SAFEARRAY.
    internal virtual void WriteMatrix(Excel.Range range, object[,] matrix) => range.Value2 = matrix;
#pragma warning restore CA1814

    /// <summary>Deletes whole rows. Test seam over <c>Range.Delete</c>.</summary>
    /// <param name="range">The rows to delete.</param>
    internal virtual void DeleteRows(Excel.Range range) => range.EntireRow.Delete(Type.Missing);

    /// <summary>
    /// Inserts one real worksheet row directly below the table, so the reserved
    /// bottom padding row moves down instead of being absorbed (ADR-0035 D3).
    /// </summary>
    /// <param name="table">The Gantt table.</param>
    /// <returns>
    /// <see langword="true"/> when a blank row now sits below the table; otherwise
    /// <see langword="false"/>, meaning the padding row was absorbed into the table.
    /// </returns>
    /// <remarks>
    /// <para>
    /// This used to swallow every failure and return, so a refused insert was
    /// indistinguishable from a successful one. That is the failure mode behind "the
    /// padding row still takes data": the append had already claimed the padding row,
    /// the push-down silently did not happen, and the command reported success
    /// regardless.
    /// </para>
    /// <para>
    /// The outcome is reported rather than thrown because the inserted row is already
    /// written and the user asked for it; throwing here would escape into the Ribbon
    /// callback with a half-applied insert. Returning <see langword="false"/> lets the
    /// caller tell the user the margin was lost, which ADR-0008 requires in place of a
    /// silent partial mutation.
    /// </para>
    /// <para>
    /// CA1031: an Excel host refusing a row insert is a host refusal, not a bug in
    /// this adapter, and must not surface as an exception into the Ribbon callback.
    /// </para>
    /// <para>
    /// The APPEND branch only. It must run BEFORE <c>ListRows.Add()</c>: called after,
    /// it cannot repair the damage, because <c>Add()</c> would already have claimed
    /// the padding row and turned it into a squashed 6pt body row.
    /// </para>
    /// </remarks>
    internal virtual bool InsertWorksheetRowBelowTable(Excel.ListObject table)
    {
        ArgumentNullException.ThrowIfNull(table);

        Excel.Range? tableRange = GetTableRange(table);
        if (tableRange is null)
        {
            return false;
        }

        // One past the table's last row. Reading it through the range rather than
        // assuming the layout keeps this correct if the table ever adopts at a
        // different row.
        int lastRow = GetRangeRow(tableRange) + (tableRange.Rows?.Count ?? 0) - 1;
        return InsertWorksheetRow(table, lastRow + 1);
    }

    /// <summary>
    /// Inserts one genuine worksheet row at <paramref name="worksheetRow"/>, shifting
    /// everything below it down (ADR-0036 D1/D5).
    /// </summary>
    /// <param name="table">The Gantt table, used to reach the owning worksheet.</param>
    /// <param name="worksheetRow">The one-based worksheet row to insert at.</param>
    /// <returns>
    /// <see langword="true"/> when the row was inserted; otherwise
    /// <see langword="false"/>, meaning the host refused.
    /// </returns>
    /// <remarks>
    /// <para>
    /// This is the ONLY insert on either branch that moves the sheet. A row inserted
    /// INSIDE the table's range is absorbed by the <c>ListObject</c>, which grows by
    /// one <c>ListRow</c>; a row inserted below it is not, so the caller pairs that
    /// case with <c>ListRows.Add()</c>.
    /// </para>
    /// <para>
    /// Deliberately NO height write. Inside the table the inserted row becomes a body
    /// row; below it, the row about to be created is the one <c>ListRows.Add()</c>
    /// claims. Either way the caller writes the body height, and writing the padding
    /// height here would reproduce the defect this method exists to prevent.
    /// </para>
    /// <para>
    /// CA1031: a host refusal is reported, not thrown, so it cannot escape into the
    /// Ribbon callback with a half-applied insert.
    /// </para>
    /// </remarks>
    internal virtual bool InsertWorksheetRow(Excel.ListObject table, int worksheetRow)
    {
        ArgumentNullException.ThrowIfNull(table);
        ArgumentOutOfRangeException.ThrowIfLessThan(worksheetRow, 1);

#pragma warning disable CA1031
        try
        {
            if (table.Parent is not Excel.Worksheet worksheet || worksheet.Rows is not { } rows)
            {
                return false;
            }

            // Typed local for the same dynamic-interop reason as InsertWorksheetRows.
            Excel.Range rowRange = rows[worksheetRow];
            rowRange.Insert(_excelShiftDown, _excelFormatFromRightOrBelow);
            return true;
        }
        catch (Exception ex) when (ex is System.Runtime.InteropServices.COMException or InvalidCastException or ArgumentException or RuntimeBinderException)
        {
            // Reported as "not reserved" rather than thrown; see the remarks.
            _ = ex;
            return false;
        }
#pragma warning restore CA1031
    }

    private Excel.Range? GetReusableInitialBlankRow(Excel.ListObject table)
    {
        Excel.Range tableRange = GetTableRange(table);
        Excel.Range tableRows = GetRangeRows(tableRange);
        int rowCount = GetRangeRowCount(tableRows);
        if (rowCount <= 1)
        {
            return null;
        }

        Excel.Range candidate = GetRangeAt(tableRows, rowCount);
        List<object?[]> values = ExcelValue2Matrix.ReadRows(GetRangeValue2(candidate));
        return values.Count == 1
            && values[0].Length > 0
            && values[0].All(IsBlankValue)
            ? candidate
            : null;
    }

    private bool TryFindTable(
        Excel.Sheets sheets,
        GanttChartRef? chart,
        out Excel.Worksheet? worksheet,
        out Excel.ListObject? table) =>
        GanttChartTableWalk.TryLocate(
            sheets,
            chart,
            this,
            GanttChartContract.IsDataTableName,
            out worksheet,
            out table);

    private bool TryBuildColumnMap(Excel.ListObject table, out int[]? columnMap)
    {
        columnMap = null;
        IReadOnlyList<GanttTableColumn> schema = GanttTableSchema.Default.Columns;
        int[] map = new int[schema.Count];
        Dictionary<string, int> byName = new Dictionary<string, int>(StringComparer.Ordinal);
        Excel.ListColumns columns = table.ListColumns;
        int columnCount = columns.Count;
        for (int index = 1; index <= columnCount; index++)
        {
            Excel.ListColumn column = GetColumnAt(columns, index);
            byName[column.Name] = index;
        }

        for (int schemaIndex = 0; schemaIndex < schema.Count; schemaIndex++)
        {
            GanttTableColumn expected = schema[schemaIndex];
            if (!byName.TryGetValue(expected.Name, out int tableIndex))
            {
                if (expected.IsRequired)
                {
                    return false;
                }

                map[schemaIndex] = -1;
            }
            else
            {
                map[schemaIndex] = tableIndex;
            }
        }

        columnMap = map;
        return true;
    }

    /// <summary>
    /// Returns the table's data body range. Test seam over the COM
    /// parameterised <c>ListObject.DataBodyRange</c> property.
    /// </summary>
    /// <param name="table">The Gantt data table.</param>
    /// <returns>
    /// The table's data body range, or <see langword="null"/> when the
    /// table has no data rows.
    /// </returns>
    internal virtual Excel.Range? GetDataBodyRange(Excel.ListObject table) => table.DataBodyRange;

    internal virtual int GetSheetCount(Excel.Sheets sheets) => sheets.Count;

    internal virtual Excel.Worksheet GetSheetAt(Excel.Sheets sheets, int index) => sheets[index];

    internal virtual int GetListObjectCount(Excel.ListObjects listObjects) => listObjects.Count;

    internal virtual Excel.ListObject GetTableAt(Excel.ListObjects listObjects, int index) =>
        listObjects[index];

    internal virtual Excel.ListColumn GetColumnAt(Excel.ListColumns columns, int index) =>
        columns[index];

    internal virtual Excel.ListRows GetListRows(Excel.ListObject table) => table.ListRows;

    internal virtual int GetListRowCount(Excel.ListRows rows) => rows.Count;

    internal virtual Excel.Range GetTableRange(Excel.ListObject table) => table.Range;

    internal virtual Excel.Range GetRangeRows(Excel.Range range)
    {
        Excel.Range rows = range.Rows;
        return rows;
    }

    internal virtual int GetRangeRowCount(Excel.Range rows)
    {
        int count = rows.Count;
        return count;
    }

    internal virtual Excel.Range GetRangeAt(Excel.Range rows, int index)
    {
        Excel.Range row = rows[index];
        return row;
    }

    internal virtual object? GetRangeValue2(Excel.Range range) => range.Value2;

    internal virtual void ClearRange(Excel.Range range) => range.ClearContents();

    /// <summary>Writes a row height in points. Test seam over <c>Range.RowHeight</c>.</summary>
    /// <param name="range">The row range.</param>
    /// <param name="heightPt">The height to write, in points.</param>
    internal virtual void SetRowHeight(Excel.Range range, double heightPt) =>
        range.RowHeight = heightPt;

    /// <summary>
    /// Clears the diagnostic cell fill from a newly created row before the refresh paints it.
    /// </summary>
    /// <param name="rowRange">The new row's range, across every table column.</param>
    /// <remarks>
    /// A visible cell fill is copied with the row's format, so a new row can arrive already
    /// carrying the validation report's pastel colour from the row it was formatted from. The
    /// report's own reconcile can only clear addresses it wrote, so an inherited fill is
    /// otherwise permanent — reported as a milestone whose <c>Finish</c> cell, a column a
    /// milestone does not use, staying pink for the life of the workbook.
    /// </remarks>
    internal virtual void ClearRowFill(Excel.Range rowRange) =>
        rowRange.Interior.Color = (int)Excel.XlColorIndex.xlColorIndexNone;


    /// <summary>
    /// Re-asserts the theme's cell-border colour across the whole table after a row insert.
    /// </summary>
    /// <param name="table">The visible data table.</param>
    /// <remarks>
    /// <para>
    /// <b>Why the same write as Initialise.</b> <c>Borders.Color</c> is already the single
    /// authority for a cell border's colour (<see cref="GanttTableAppearance.BorderColour"/>),
    /// and it is what Initialise and Repair apply. Re-asserting it here does not draw a
    /// different grid — it restores the one the table style supplies after the host drops it.
    /// </para>
    /// <para>
    /// <b>Why after the insert.</b> Measured on Excel 16.0
    /// (<c>scripts/probe-insert-border-inheritance.ps1</c>): the loss happens when the table is
    /// <em>extended</em>, and only for the pair of cells the validation report has filled. Both
    /// facts matter — a fill with no following insert is harmless (phase D), and an insert with
    /// no fill is harmless (phase A).
    /// </para>
    /// <para>
    /// <b>Not sealed and virtual.</b> The two calls are real COM work on a
    /// <c>ListObject</c> and a <c>Borders</c> collection, so contract tests substitute the whole
    /// seam rather than a fake COM graph.
    /// </para>
    /// </remarks>
    internal virtual void EnsureTableBorderColour(Excel.ListObject table)
    {
        Excel.Range range = GetTableRange(table);
        Excel.Borders borders = range.Borders;
        borders.Color = GanttTableAppearance.BorderColour.ARGB;
    }

    internal virtual Excel.ListRow AddRow(Excel.ListRows rows) => rows.Add(Type.Missing);

    /// <summary>The active cell, or null. Test seam over <c>Application.ActiveCell</c>.</summary>
    /// <param name="application">The application object.</param>
    /// <returns>The active cell.</returns>
    internal virtual Excel.Range? GetActiveCell(Excel.Application application) => application.ActiveCell;

    /// <summary>Whether the table is the active one. Test seam over <c>ListObject.Active</c>.</summary>
    /// <param name="table">The table.</param>
    /// <returns>Whether the table is active.</returns>
    internal virtual bool GetTableActive(Excel.ListObject table) => table.Active;

    /// <summary>A range's first worksheet row. Test seam over <c>Range.Row</c>.</summary>
    /// <param name="range">The range.</param>
    /// <returns>The one-based worksheet row index.</returns>
    internal virtual int GetRangeRow(Excel.Range range) => range.Row;

    internal virtual int GetRowIndex(Excel.ListRow row) => row.Index;

    /// <summary>Reads one body row by its one-based list index. Test seam.</summary>
    /// <param name="rows">The table's list rows.</param>
    /// <param name="index">The one-based body-row index.</param>
    /// <returns>The list row.</returns>
    internal virtual Excel.ListRow GetListRowAt(Excel.ListRows rows, int index) => rows[index];

    internal virtual Excel.Range GetRowRange(Excel.ListRow row) => row.Range;

    internal virtual void DeleteRow(Excel.ListRow row) => row.Delete();

    int ITableWalkSeams.GetSheetCount(Excel.Sheets sheets) => GetSheetCount(sheets);

    object? ITableWalkSeams.GetSheetAt(Excel.Sheets sheets, int index) => GetSheetAt(sheets, index);

    int ITableWalkSeams.GetListObjectCount(Excel.ListObjects objects) => GetListObjectCount(objects);

    Excel.ListObject? ITableWalkSeams.GetTableAt(Excel.ListObjects objects, int index) => GetTableAt(objects, index);

    void ITableWalkSeams.ReleaseAcquired(object? proxy) => ComProxyRelease.Release(proxy);
}
