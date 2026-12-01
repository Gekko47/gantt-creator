using System.Globalization;
using System.Runtime.InteropServices;
using GanttCreator.Core;
using GanttCreator.Core.Scene;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

/// <summary>
/// Live, read-only <see cref="IPanelGridMeasurementPort"/> that measures the
/// data panel's exact column widths, per-row body heights, and header row height
/// from the visible <c>tblGanttData</c> table.
/// </summary>
/// <param name="application">
/// The Excel application object (for example <c>ExcelDnaUtil.Application</c>), or
/// <see langword="null"/> when the host supplied none (unit tests, non-Excel
/// host). A foreign object fails the interface cast and degrades to the
/// no-active-workbook refusal with no mutation.
/// </param>
/// <remarks>
/// <para>
/// <b>This adapter takes no protection guard.</b> It mutates nothing, and worksheet
/// protection blocks writes rather than reads, so a read-only measurement must not
/// refuse a readable target. Enforcement belongs at the Refresh/write boundary
/// (R4.9). The guard parameter was removed rather than left accepted-and-unused,
/// because a held-but-unconsulted field would read as "this adapter checks
/// protection" to the next reader. See ADR-0024.
/// </para>
/// <para>
/// COM ownership: the <c>Application</c>, <c>Workbook</c>, <c>Worksheet</c>,
/// <c>ListObject</c>, <c>ListColumn</c>, and <c>Range</c> objects reached here
/// are Excel-owned shared roots. This adapter takes no ownership of them, never
/// calls <c>FinalReleaseComObject</c>, and force-releases nothing. Every proxy
/// is held in a local and used without chained member expressions.
/// </para>
/// <para>
/// The <c>internal virtual</c> accessors isolate the Excel COM parameterised
/// properties (indexers) so contract tests can substitute them (CS0855); the
/// real indexer and <c>Width</c>/<c>RowHeight</c> behaviour is exercised by the
/// tagged live-Office integration test.
/// </para>
/// <para>
/// This adapter never mutates: it reads column widths, each body row's height, and
/// the header row's height, and constructs the <see cref="PanelCellGrid"/>. It never
/// writes a cell, changes a column width, or alters application state, so
/// <c>ProtectionGuardFirstTests</c> classifies it read-only.
/// </para>
/// <param name="trace">
/// Optional diagnostic sink for a measurement the host will not supply, or
/// <see langword="null"/> for no trace. A zero-width column is a hidden column and is
/// recorded as skipped; an unreadable (<see langword="null"/>) or negative width is
/// recorded with the column it refused.
/// </param>
/// </remarks>
public class ExcelPanelGridMeasurement(object? application, Action<string>? trace = null)
    : IPanelGridMeasurementPort, ITableWalkSeams
{
    private readonly Excel.Application? _application = application as Excel.Application;
    private readonly Action<string>? _trace = trace;

    /// <inheritdoc />
    /// <remarks>
    /// A zero-width column is a hidden column: it is not in the plot, so it is skipped and
    /// cannot stop the render (ADR-0065's zero-columns-supported rule). A <see langword="null"/>
    /// width is unreadable and a negative width is a width the host should never report; each
    /// still refuses with <see cref="PanelGridRefusalReason.InvalidMeasurement"/> (owner ruling
    /// 2026-11-30). Excluding a skipped column moves the plot left by that column's width.
    /// </remarks>
    public PanelGridOutcome Measure(
        IReadOnlyList<string> includedColumns,
        IReadOnlyList<double>? bodyRowHeightsPt = null,
        GanttChartRef? chart = null)
    {
        ArgumentNullException.ThrowIfNull(includedColumns);

        // ADR-0065 D4: an empty list is a real measurement of a fully hidden table, not a
        // caller error. Every column that IS listed is still measured and validated below.
        Excel.Application? application = _application;
        if (application is null)
        {
            return PanelGridOutcome.Refused(PanelGridRefusalReason.NoActiveWorkbook);
        }

        // This adapter writes nothing, and worksheet protection blocks writes rather
        // than reads: column widths and row heights are readable on a protected sheet.
        // It therefore does NOT consult the protection guard. The guard's rule
        // (ADR-0008 D4) is "first check in every *mutating* adapter", and this one is
        // not one; keeping the consultation made a read-only measurement - the input
        // to a read-only diagnostic or export - unavailable on any protected target,
        // which is a capability restriction with no product behind it. Enforcement
        // belongs at the Refresh/write boundary (R4.9), and that row is not built yet,
        // so removing it here opens no window in which a protected target is written.
        //
        // `NoActiveWorkbook` is unaffected and still typed: the check below reads
        // `ActiveWorkbook` directly rather than inferring it from the guard.

        Excel.Workbook? workbook = application.ActiveWorkbook;
        if (workbook is null)
        {
            return PanelGridOutcome.Refused(PanelGridRefusalReason.NoActiveWorkbook);
        }

        Excel.Sheets? sheets = workbook.Sheets;
        if (sheets is null)
        {
            return PanelGridOutcome.Refused(PanelGridRefusalReason.TableMissing);
        }

        Excel.ListObject? table = chart is null
            ? FindGanttTable(sheets)
            : FindGanttTableFor(sheets, chart);
        if (table is null)
        {
            return PanelGridOutcome.Refused(PanelGridRefusalReason.TableMissing);
        }

        List<PanelColumn> columns = [];
        foreach (string name in includedColumns)
        {
            Excel.ListColumn? column = FindColumn(table, name);
            if (column is null)
            {
                return PanelGridOutcome.Refused(PanelGridRefusalReason.TableMissing);
            }

            double? width = ReadColumnWidth(column);
            if (width is null)
            {
                _trace?.Invoke("gantt.grid measure-refused column=" + name + " width=unreadable");
                return PanelGridOutcome.Refused(PanelGridRefusalReason.InvalidMeasurement);
            }

            // A zero-width column is HIDDEN, not unreadable (owner ruling 2026-11-30): Excel
            // reports a hidden column's width as 0, and a zero width is not in the plot. Skipping
            // it here is the smallest change that matches ADR-0065's zero-columns-supported rule:
            // one hidden column can no longer stop the whole render, and the plot simply closes up
            // past it. The visible-set authority upstream is untouched; this is the only place the
            // host width is in hand.
            if (width.Value == 0d)
            {
                _trace?.Invoke("gantt.grid skipped zero-width column=" + name);
                continue;
            }

            if (width.Value < 0d)
            {
                // A negative width is not a hidden column, it is an unreadable one: refuse it
                // rather than silently dropping a column the sheet still claims to show.
                _trace?.Invoke(string.Create(
                    CultureInfo.InvariantCulture,
                    $"gantt.grid measure-refused column={name} width={width.Value:0.###}"));
                return PanelGridOutcome.Refused(PanelGridRefusalReason.InvalidMeasurement);
            }

            // The exported panel must read the same alignment the live worksheet cells
            // carry. Reading GanttTableAppearance (the authority Initialise/Repair write
            // onto the cells) rather than defaulting every column to left is what keeps
            // Start/Finish/Duration centred in the copy (owner report 2026-11-19).
            columns.Add(new PanelColumn(name, width.Value, GanttTableAppearance.SceneAlignmentFor(name)));
        }

        // Every body row is measured individually and the body range's aggregate
        // RowHeight is never consulted. That is not a preference: the reference
        // documents that a range of differing row heights "might return the height of
        // the first row or might return Null", so the aggregate is unreliable in
        // *both* directions for a non-uniform body. `DBNull` was catchable; the
        // "first row's height" case is a plain number that passes every check while
        // describing a body most of which is taller. Reading the rows removes the
        // ambiguity instead of detecting it.
        //
        // The caller may hand the heights over instead. The row-height normalisation that
        // runs immediately before this measurement has already read every one of them,
        // and when that pass wrote nothing its readings are still the sheet's state, so
        // reading them again is one COM read per body row for a value the caller holds.
        // The list is used only when its length matches the LIVE body row count: anything
        // else -- a list from a sheet that has since gained or lost a row -- falls back to
        // reading, so a stale or partial list can never be laid out as if it were the
        // sheet. A supplied height that is non-finite or negative is refused by
        // `PanelCellGrid.TryCreate`, exactly as a read one would be.
        Excel.Range? body = table.DataBodyRange;
        List<double> rowHeights = [];
        if (body is not null)
        {
            int bodyRowCount = GetBodyRowCount(body);
            if (bodyRowHeightsPt is { Count: > 0 } supplied && supplied.Count == bodyRowCount)
            {
                rowHeights.AddRange(supplied);
            }
            else
            {
                for (int rowIndex = 1; rowIndex <= bodyRowCount; rowIndex++)
                {
                    if (GetBodyRowAt(body, rowIndex) is not { } row || ToPoints(row.RowHeight) is not { } height)
                    {
                        // One absent row must not become one guessed height. The panel's row
                        // positions are cumulative, so a single wrong height would displace
                        // every row below it and the result would look plausible.
                        return PanelGridOutcome.Refused(PanelGridRefusalReason.InvalidMeasurement);
                    }

                    // A ZERO height is passed through deliberately (ADR-0034): Excel reports a
                    // HIDDEN row's height as zero, and a collapsed outline group hides its
                    // child rows, so zero is a real measurement of the displayed sheet rather
                    // than a missing one. Core accepts it and the rows below share its top;
                    // a negative height is still refused there.
                    rowHeights.Add(height);
                }
            }
        }

        // ADR-0050/R5.18j: an intentionally EMPTY table is a supported live state — the
        // first Refresh after Initialise draws the frame over the default range — and
        // Excel reports it as NO body at all (`DataBodyRange` is null), not as a
        // zero-row range. Refusing that state is why a freshly initialised workbook
        // never drew a chart: the measurement refused the one input the empty-chart
        // contract exists for. A body that EXISTS but yields no measurable height is
        // still refused, because that is an unreadable table rather than an empty one.
        if (body is not null && rowHeights.Count == 0)
        {
            return PanelGridOutcome.Refused(PanelGridRefusalReason.InvalidMeasurement);
        }

        // Section 4: the header is its own Excel row with its own height, so it is
        // measured separately rather than reusing a body height.
        if (ReadHeaderRowHeight(table) is not { } headerHeight)
        {
            return PanelGridOutcome.Refused(PanelGridRefusalReason.InvalidMeasurement);
        }

        // ADR-0030 D3: the sheet's absolute origin is measured, not assumed. It is the
        // first BODY row's top edge, so the header row's height is already included
        // and this value IS the plot's top (D1). Refused rather than defaulted when
        // the host reports no figure: a zero origin is exactly the page-coordinate
        // assumption this change removes, and it would reintroduce the misalignment
        // silently.
        // The plot originates at the PLOT ANCHOR COLUMN's left edge, not at the summed
        // widths of the visible columns. Read it before the origin so the zero-column
        // fallback below has the number it needs.
        double? plotOriginRight = ReadPlotAnchorLeft(table);
        double? originLeft = ReadOriginLeft(table);

        // ADR-0065 D4: with every table column hidden the anchor column's left edge and the
        // table's origin are the same measured coordinate (the probe measured both at
        // 14.25pt). Use the anchor only as the EMPTY-set fallback; a non-empty set with an
        // unreadable origin still refuses rather than guessing.
        if (originLeft is null && includedColumns.Count == 0)
        {
            originLeft = plotOriginRight;
        }

        if (ReadOriginTop(table) is not { } originTop
            || originLeft is not { } resolvedOriginLeft
            || ReadTopPaddingHeight(table) is not { } topPaddingHeight
            || ReadAnchorHeight(table) is not { } anchorHeight
            || ReadBottomPaddingHeight(table) is not { } bottomPaddingHeight)
        {
            return PanelGridOutcome.Refused(PanelGridRefusalReason.InvalidMeasurement);
        }

        // ADR-0059/R5.18k: column A is the add-in's leading gutter, not a table column,
        // and it is what gives the frame a left margin equal to the framing rows' top and
        // bottom margins. A column whose width the host does not report composes with NO
        // gutter rather than refusing: the gutter is decoration, and the alternative is
        // no chart at all over a missing border. Every measurement that POSITIONS content
        // — the origin, the rows — still refuses, which is the line this draws.
        double leadingGutter = ReadLeadingGutterWidth(table) ?? 0d;

        // Core validates the grid: a non-positive or non-finite width or height, a
        // blank or duplicated column name, a missing required column, and a negative
        // or non-finite origin are all refused there with their own typed reasons
        // rather than duplicated here.
        //
        // The required set is the columns that SURVIVED measurement, not the caller's
        // `includedColumns`: a zero-width column was skipped above and is not in the plot,
        // so requiring it here would make Core refuse the set with `MissingRequiredColumn`
        // and stop the render this ruling exists to allow. `columns` is the same measured
        // list the grid is built from, not another derivation of the visible set.
        PanelCellGridCreationOutcome created = PanelCellGrid.TryCreate(
            columns,
            rowHeights,
            headerHeight,
            [.. columns.Select(column => column.Name)],
            originTop,
            resolvedOriginLeft,
            topPaddingHeight,
            bottomPaddingHeight,
            anchorHeight,
            allowEmptyRows: true,
            leadingGutterPt: leadingGutter,
            plotOriginRightPt: plotOriginRight);
        if (created.Succeeded && created.Grid is not null)
        {
            return PanelGridOutcome.Ok(created.Grid);
        }

        // The assembled widths are the evidence PanelCellGrid refused on, so a refusal that
        // reached Core names every column and its value rather than the set alone.
        _trace?.Invoke(string.Create(
            CultureInfo.InvariantCulture,
            $"gantt.grid measure-refused columns={columns.Count} widths={string.Join(',', columns.Select(column => column.Name + "=" + column.WidthPt.ToString("0.###", CultureInfo.InvariantCulture)))}"));
        return PanelGridOutcome.Refused(PanelGridRefusalReason.InvalidMeasurement);
    }

    /// <summary>
    /// Reads the absolute worksheet Y of the first body row's top edge, in points
    /// (ADR-0030 D3).
    /// </summary>
    /// <param name="table">The Gantt table.</param>
    /// <returns>The origin, or <see langword="null"/> when the host reported none.</returns>
    /// <remarks>
    /// Read from <c>DataBodyRange</c>, not from the header range: the plot's top is
    /// the first BODY row's top, which is the header's bottom. Reading the header's
    /// top instead would put the plot a whole header-row too high — the same class of
    /// off-by-one-row error ADR-0030 corrects elsewhere.
    /// </remarks>
    internal virtual double? ReadOriginTop(Excel.ListObject table)
    {
        ArgumentNullException.ThrowIfNull(table);

        Excel.Range? body = table.DataBodyRange;

        // With no body rows the first body row's top is still the header's bottom, and
        // it is measured rather than defaulted for the same reason every other origin
        // is: a zero would be the page-coordinate assumption ADR-0030 removed.
        Excel.Range? header = table.HeaderRowRange;
        double? bodyTop = body is null ? null : ToPoints(body.Top);
        double? headerTop = header is null ? null : ToPoints(header.Top);
        double? headerHeight = header is null ? null : ToPoints(header.Height);

        return bodyTop
            ?? (headerTop is { } top && headerHeight is { } height ? top + height : null);
    }

    /// <summary>
    /// Reads the height of the top padding row, in points (ADR-0031 D2).
    /// </summary>
    /// <param name="table">The Gantt table.</param>
    /// <returns>The height, or <see langword="null"/> when the host reported none.</returns>
    /// <remarks>
    /// The row index comes from <see cref="GanttSheetLayout.TopPaddingRowIndex"/>
    /// rather than a literal, so this adapter cannot disagree with the layout
    /// authority about which row the chart's top margin is.
    /// </remarks>
    internal virtual double? ReadTopPaddingHeight(Excel.ListObject table) =>
        ReadRowHeightAt(table, GanttSheetLayout.TopPaddingRowIndex);

    /// <summary>
    /// Reads the height of the bottom padding row, in points (ADR-0031 D2).
    /// </summary>
    /// <param name="table">The Gantt table.</param>
    /// <returns>The height, or <see langword="null"/> when the host reported none.</returns>
    /// <remarks>
    /// This row sits below a body whose length the user controls, so its index is
    /// derived from the measured body row count through
    /// <see cref="GanttSheetLayout.BottomPaddingRowIndex"/>. A literal here would be
    /// correct for exactly one table length and wrong for every other.
    /// </remarks>
    internal virtual double? ReadBottomPaddingHeight(Excel.ListObject table) =>
        table.DataBodyRange is not { } body
            ? ReadEmptyBodyLayoutRowHeight(table, offsetBelowHeaderRow: 3)
            : ReadVerifiedBottomPaddingHeight(table, body);

    /// <summary>
    /// Resolves and verifies the reserved ANCHOR row and reads its height
    /// (ADR-0038 D6).
    /// </summary>
    /// <param name="table">The Gantt table.</param>
    /// <returns>The height, or <see langword="null"/> when the row cannot be verified.</returns>
    /// <remarks>
    /// <para>
    /// Resolved and verified for the same reason the padding row is (ADR-0035 D2), and
    /// verified SEPARATELY rather than as part of the padding read. A caller that
    /// verified one row and assumed the other would put the chart's bottom margin on
    /// a row the add-in does not own -- which is the reported defect this whole
    /// check exists to prevent.
    /// </para>
    /// <para>
    /// An absent result refuses the measurement, exactly as an unverifiable padding
    /// row does. The scene needs this height to place the closing line, and a guessed
    /// one would draw the line at a Y that corresponds to no row.
    /// </para>
    /// </remarks>
    internal virtual double? ReadAnchorHeight(Excel.ListObject table) =>
        table.DataBodyRange is not { } body
            ? ReadEmptyBodyLayoutRowHeight(table, offsetBelowHeaderRow: 2)
            : ReadVerifiedAnchorHeight(table, body);

    /// <summary>
    /// Reads a reserved row's height when the table has NO body rows (ADR-0050).
    /// </summary>
    /// <param name="table">The Gantt table.</param>
    /// <param name="offsetBelowHeaderRow">
    /// 2 for the anchor row, 3 for the bottom padding row. The offset is counted from the
    /// HEADER row and starts at 2, not 1, because an empty table still occupies one body
    /// row's worth of sheet: Excel shows the table's INSERT ROW directly below the header,
    /// at the standard row height, and the anchor sits below it (owner ruling 2026-11-14).
    /// Counting from 1 would read the insert row as the anchor.
    /// </param>
    /// <returns>The measured height, or <see langword="null"/> when the row cannot be verified.</returns>
    /// <remarks>
    /// <para>
    /// The layout authority derives these rows from a POSITIVE body length
    /// (<see cref="GanttSheetLayout.AnchorRowIndex"/> throws for zero), which is correct
    /// for a verification that needs a measured span. An empty body has no span to
    /// verify against, so the position comes from the measured HEADER row instead of a
    /// contract constant, and the row itself is still verified empty before its height
    /// is trusted — the two rules the non-empty path applies are kept, only the source
    /// of the index changes.
    /// </para>
    /// <para>
    /// An occupied or unreadable row returns <see langword="null"/>, which the caller
    /// maps to the typed measurement refusal: a user's own row is never resized or
    /// measured as a chart margin.
    /// </para>
    /// </remarks>
    private double? ReadEmptyBodyLayoutRowHeight(Excel.ListObject table, int offsetBelowHeaderRow)
    {
        if (table.HeaderRowRange is not { } header)
        {
            return null;
        }

        int row = GetRangeRow(header) + offsetBelowHeaderRow;
        return IsLayoutRowEmpty(table, row) is true ? ReadRowHeightAt(table, row) : null;
    }

    /// <summary>
    /// Resolves the reserved anchor row from the body's MEASURED span and reads its
    /// height, refusing to read a row the add-in does not own (ADR-0038 D6).
    /// </summary>
    /// <param name="table">The Gantt table.</param>
    /// <param name="body">The table's data-body range.</param>
    /// <returns>The height, or <see langword="null"/> when the row cannot be verified.</returns>
    private double? ReadVerifiedAnchorHeight(Excel.ListObject table, Excel.Range body)
    {
        int firstBodyRow = GetRangeRow(body);
        int rowCount = GetBodyRowCount(body);
        int lastBodyRow = rowCount > 0 && firstBodyRow > 0 ? firstBodyRow + rowCount - 1 : 0;
        int? candidate = lastBodyRow > 0 ? lastBodyRow + 1 : null;

        AnchorRowResolution resolved = GanttSheetLayout.ResolveAnchorRow(
            firstBodyRow,
            lastBodyRow,
            candidate,
            candidate is { } row ? IsLayoutRowEmpty(table, row) : null);

        return resolved.Succeeded ? ReadRowHeightAt(table, resolved.Row!.Value) : null;
    }

    /// <summary>
    /// Resolves the reserved bottom padding row from the body's MEASURED span and
    /// reads its height, refusing to read a row the add-in does not own
    /// (ADR-0035 D2).
    /// </summary>
    /// <param name="table">The Gantt table.</param>
    /// <param name="body">The table's data-body range.</param>
    /// <returns>The height, or <see langword="null"/> when the row cannot be verified.</returns>
    /// <remarks>
    /// <para>
    /// This adapter previously read <c>BottomPaddingRowIndex(rowCount)</c> -- a row
    /// derived from the body length on the assumption that the table sits exactly
    /// where the layout authority says. It then reported that height to Core as the
    /// chart's bottom margin. A table that had moved made this report an arbitrary
    /// user row's height as the chart's margin, which is how a row the user had
    /// resized or typed into silently changed the chart's geometry.
    /// </para>
    /// <para>
    /// <b>The candidate row moved down one in ADR-0038.</b> It is now the row below
    /// the reserved anchor row, not the row directly below the body. Passing
    /// <c>lastBodyRow + 1</c> would resolve the ANCHOR row as the padding row and
    /// report a 0.25pt margin for a chart whose bottom margin is 6pt.
    /// </para>
    /// <para>
    /// Returning <see langword="null"/> here is deliberate: the caller already maps
    /// an absent measurement to the typed
    /// <see cref="PanelGridRefusalReason.InvalidMeasurement"/> refusal, so an
    /// unverifiable margin is reported rather than guessed. A guessed margin would
    /// reproduce the original defect with a number attached.
    /// </para>
    /// </remarks>
    private double? ReadVerifiedBottomPaddingHeight(Excel.ListObject table, Excel.Range body)
    {
        int firstBodyRow = GetRangeRow(body);
        int rowCount = GetBodyRowCount(body);
        int lastBodyRow = rowCount > 0 && firstBodyRow > 0 ? firstBodyRow + rowCount - 1 : 0;

        // One past the anchor row, which is itself one past the body. Expressed as
        // anchor + 1 rather than lastBodyRow + 2 so the relationship between the two
        // reserved rows is the visible fact.
        int? candidate = lastBodyRow > 0 ? lastBodyRow + 2 : null;

        BottomPaddingResolution resolved = GanttSheetLayout.ResolveBottomPaddingRow(
            firstBodyRow,
            lastBodyRow,
            candidate,
            candidate is { } row ? IsLayoutRowEmpty(table, row) : null);

        return resolved.Succeeded ? ReadRowHeightAt(table, resolved.Row!.Value) : null;
    }

    /// <summary>
    /// Reads a range's first worksheet row. Test seam over the COM
    /// <c>Range.Row</c> property.
    /// </summary>
    /// <param name="range">The range whose first row index is wanted.</param>
    /// <returns>The one-based worksheet row index.</returns>
    internal virtual int GetRangeRow(Excel.Range range)
    {
        ArgumentNullException.ThrowIfNull(range);
        return range.Row;
    }

    /// <summary>
    /// Whether the reserved padding row reads as empty.
    /// </summary>
    /// <param name="table">The Gantt table, used only to reach its worksheet.</param>
    /// <param name="rowIndex">The one-based worksheet row.</param>
    /// <returns>
    /// <see langword="true"/> when the row was read and holds nothing;
    /// <see langword="false"/> when it holds something; <see langword="null"/> when
    /// the host would not report it.
    /// </returns>
    /// <remarks>
    /// Three-valued on purpose: "not read" and "empty" are different facts, and
    /// treating an unknown as empty is the substitution this whole check exists to
    /// prevent.
    /// </remarks>
    internal virtual bool? IsLayoutRowEmpty(Excel.ListObject table, int rowIndex)
    {
        ArgumentNullException.ThrowIfNull(table);
        if (table.Parent is not Excel.Worksheet worksheet)
        {
            return null;
        }

        Excel.Range? row = null;
        try
        {
            row = worksheet.Rows is { } rows ? rows[rowIndex] : null;
            if (row is null)
            {
                return null;
            }

            List<object?[]> values = ExcelValue2Matrix.ReadRows(row.Value2);
            return values.Count == 1 && values[0].All(
                static value =>
                    value is null
                    || value is DBNull
                    || value is System.Reflection.Missing
                    || (value is string text && string.IsNullOrWhiteSpace(text)));
        }
        finally
        {
            // This adapter OWNS the Range it created and no caller can release it.
            if (row is not null && Marshal.IsComObject(row))
            {
                _ = Marshal.FinalReleaseComObject(row);
            }
        }
    }

    /// <summary>
    /// Reads one absolute worksheet row's height by its 1-based index.
    /// </summary>
    /// <param name="table">The Gantt table, used only to reach its worksheet.</param>
    /// <param name="rowIndex">The 1-based worksheet row index.</param>
    /// <returns>The height, or <see langword="null"/> when it cannot be read.</returns>
    /// <remarks>
    /// <b>Whole-worksheet rows, not table rows.</b> Both padding rows lie outside
    /// <c>tblGanttData</c>, so neither is reachable through
    /// <c>DataBodyRange</c> or <c>HeaderRowRange</c>; they are addressed through the
    /// worksheet's own <c>Rows</c> collection by absolute index.
    /// </remarks>
    internal virtual double? ReadRowHeightAt(Excel.ListObject table, int rowIndex)
    {
        ArgumentNullException.ThrowIfNull(table);

        // `ListObject` exposes no `Worksheet` member in this PIA, so the parent is
        // unwrapped explicitly. `Parent` is typed `object`, so a non-worksheet parent
        // arrives as something that will not cast; that degrades to the absent case
        // below rather than throwing.
        if (table.Parent is not Excel.Worksheet worksheet || worksheet.Rows is not { } rows)
        {
            return null;
        }

        Excel.Range? row = null;
        try
        {
            row = rows[rowIndex];
            return row is null ? null : ToPoints(row.RowHeight);
        }
        finally
        {
            // This adapter OWNS the Range it created and no caller can release it: the
            // proxy is never returned. Without this it would survive to the finaliser
            // and land in the Office leak ratchet, which is exactly the signal the
            // ratchet exists to keep meaningful.
            if (row is not null && Marshal.IsComObject(row))
            {
                _ = Marshal.FinalReleaseComObject(row);
            }
        }
    }

    /// <summary>
    /// Reads the absolute worksheet X of the panel's left edge, in points
    /// (ADR-0030 D3).
    /// </summary>
    /// <param name="table">The Gantt table.</param>
    /// <returns>The origin, or <see langword="null"/> when the host reported none.</returns>
    /// <remarks>
    /// The table does not begin at column A: the engine columns before
    /// <c>Type</c> are hidden but still occupy worksheet positions, so this is a
    /// measurement. Reading the header row's left would give the same X — the panel's
    /// left edge is the table's left edge — and the header range is the member this
    /// adapter already measures through.
    /// </remarks>
    internal virtual double? ReadOriginLeft(Excel.ListObject table)
    {
        ArgumentNullException.ThrowIfNull(table);

        // With no body rows the table's left edge is the header's left: every column of
        // a table shares its left edge, so this is the same measured number the body
        // would report, read from the range that still exists (ADR-0050 empty table).
        Excel.Range? body = table.DataBodyRange;
        Excel.Range? header = table.HeaderRowRange;

        return body is not null
            ? ToPoints(body.Left)
            : header is null
                ? null
                : ToPoints(header.Left);
    }

    /// <summary>
    /// Reads the measured width of the add-in's leading gutter column, in points
    /// (ADR-0059, R5.18k).
    /// </summary>
    /// <param name="table">The Gantt data table, whose worksheet owns the gutter column.</param>
    /// <returns>The measured width, or <see langword="null"/> when it cannot be read.</returns>
    /// <remarks>
    /// The worksheet is reached through the table's <c>Parent</c> rather than through a
    /// second sheet walk, so this cannot measure the gutter of a DIFFERENT sheet than the
    /// one the table is on. Null is a real answer: an adapter that cannot see the column
    /// composes without a margin, which is what every composition did before the gutter
    /// existed.
    /// </remarks>
    internal virtual double? ReadPlotAnchorLeft(Excel.ListObject table)
    {
        ArgumentNullException.ThrowIfNull(table);

        // The ANCHOR COLUMN's left edge, with no inset. While the engine columns are
        // hidden this is the same coordinate as the table's visible right edge (a hidden
        // column has zero width), which is why it must be measured rather than summed:
        // the sum of the measured columns stops at the last VISIBLE one and the two only
        // agree by accident. The plot's own inset away from this edge is a width-budget
        // decision (GanttSheetLayout.LivePlotOriginInsetPt), applied as the plot's left
        // chrome by the scene-request factory, not here.
        return table.Parent is Excel.Worksheet worksheet
            && GetPlotAnchorColumn(worksheet) is { } column
            ? ToPoints(column.Left)
            : null;
    }

    /// <summary>
    /// Returns the worksheet column the plot anchor's left edge is measured from. Test
    /// seam over the <c>Columns</c> indexer.
    /// </summary>
    /// <param name="worksheet">The Gantt worksheet.</param>
    /// <returns>The whole-column range, or <see langword="null"/> when the host reports none.</returns>
    internal virtual Excel.Range? GetPlotAnchorColumn(Excel.Worksheet worksheet)
    {
        ArgumentNullException.ThrowIfNull(worksheet);

        return worksheet.Columns[GanttSheetLayout.PlotAnchorColumnIndex];
    }

    internal virtual double? ReadLeadingGutterWidth(Excel.ListObject table)
    {
        ArgumentNullException.ThrowIfNull(table);

        return table.Parent is Excel.Worksheet worksheet
            && GetLeadingGutterColumn(worksheet) is { } column
            ? ToPoints(column.Width)
            : null;
    }

    /// <summary>
    /// Returns the worksheet column that holds the leading gutter. Test seam over the
    /// <c>Columns</c> indexer.
    /// </summary>
    /// <param name="worksheet">The Gantt worksheet.</param>
    /// <returns>The whole-column range.</returns>
    internal virtual Excel.Range? GetLeadingGutterColumn(Excel.Worksheet worksheet)
    {
        ArgumentNullException.ThrowIfNull(worksheet);

        return worksheet.Columns[GanttSheetLayout.LeadingGutterColumnIndex];
    }

    /// <summary>
    /// Reads the table's header row height in points. Test seam over
    /// <c>ListObject.HeaderRowRange</c> and its <c>RowHeight</c>.
    /// </summary>
    /// <param name="table">The Gantt table.</param>
    /// <returns>The header height, or <see langword="null"/> when the host reported none.</returns>
    internal virtual double? ReadHeaderRowHeight(Excel.ListObject table)
    {
        ArgumentNullException.ThrowIfNull(table);

        return table.HeaderRowRange is { } header ? ToPoints(header.RowHeight) : null;
    }

    // ---- Test seams (internal virtual, per the ExcelGanttTableReader pattern) ----

    /// <summary>Finds the named chart's data table, bypassing the uncharted seam.</summary>
    /// <param name="sheets">The workbook's sheet collection.</param>
    /// <param name="chart">The chart to measure, or <see langword="null"/> for the first chart.</param>
    /// <returns>The chart's table, or <see langword="null"/> when absent.</returns>
    private Excel.ListObject? FindGanttTableFor(Excel.Sheets sheets, GanttChartRef? chart)
    {
        ArgumentNullException.ThrowIfNull(sheets);

        if (!GanttChartTableWalk.TryLocate(
                sheets,
                chart,
                this,
                GanttChartContract.IsDataTableNameExact,
                out Excel.Worksheet? worksheet,
                out Excel.ListObject? table)
            || table is null)
        {
            return null;
        }

        ComProxyRelease.Release(worksheet);
        return table;
    }

    /// <summary>
    /// Finds the <c>tblGanttData</c> table on the workbook. Test seam over the COM
    /// parameterised sheet and table indexers (CS0855).
    /// </summary>
    /// <param name="sheets">The workbook's sheet collection.</param>
    /// <returns>The Gantt table, or <see langword="null"/> when absent.</returns>
    internal virtual Excel.ListObject? FindGanttTable(Excel.Sheets sheets)
    {
        ArgumentNullException.ThrowIfNull(sheets);

        if (!GanttChartTableWalk.TryLocate(
                sheets,
                chart: null,
                this,
                GanttChartContract.IsDataTableNameExact,
                out Excel.Worksheet? worksheet,
                out Excel.ListObject? table)
            || table is null)
        {
            return null;
        }

        // The traversal returns the owning worksheet too; this adapter only needs the table.
        ComProxyRelease.Release(worksheet);
        return table;
    }

    /// <summary>Reads the sheet count. Test seam over <c>Worksheets.Count</c>.</summary>
    /// <param name="sheets">The sheet collection.</param>
    /// <returns>The number of sheets.</returns>
    internal virtual int GetSheetCount(Excel.Sheets sheets) => sheets.Count;

    /// <summary>Reads one sheet by index. Test seam over <c>Sheets.Item</c>.</summary>
    /// <param name="sheets">The sheet collection.</param>
    /// <param name="index">The 1-based sheet index.</param>
    /// <returns>The sheet, or <see langword="null"/>.</returns>
    internal virtual Excel._Worksheet? GetSheetAt(Excel.Sheets sheets, int index) =>
        sheets[index] as Excel._Worksheet;

    /// <summary>Reads the table count. Test seam over <c>ListObjects.Count</c>.</summary>
    /// <param name="objects">The table collection.</param>
    /// <returns>The number of tables.</returns>
    internal virtual int GetListObjectCount(Excel.ListObjects objects) => objects.Count;

    /// <summary>Reads one table by index. Test seam over <c>ListObjects.Item</c>.</summary>
    /// <param name="objects">The table collection.</param>
    /// <param name="index">The 1-based table index.</param>
    /// <returns>The table, or <see langword="null"/>.</returns>
    internal virtual Excel.ListObject? GetListObjectAt(Excel.ListObjects objects, int index) =>
        objects[index];

    // ---- ITableWalkSeams (explicit: the seams stay internal to this adapter) ----

    int ITableWalkSeams.GetSheetCount(Excel.Sheets sheets) => GetSheetCount(sheets);

    object? ITableWalkSeams.GetSheetAt(Excel.Sheets sheets, int index) => GetSheetAt(sheets, index);

    int ITableWalkSeams.GetListObjectCount(Excel.ListObjects objects) => GetListObjectCount(objects);

    Excel.ListObject? ITableWalkSeams.GetTableAt(Excel.ListObjects objects, int index) =>
        GetListObjectAt(objects, index);

    void ITableWalkSeams.ReleaseAcquired(object? proxy) => ComProxyRelease.Release(proxy);

    /// <summary>
    /// Finds a table column by its exact schema display name. Test seam over the
    /// <c>ListColumns.Item</c> indexed property and the <c>Name</c> read.
    /// </summary>
    /// <param name="table">The Gantt table.</param>
    /// <param name="name">The exact schema display name.</param>
    /// <returns>The column, or <see langword="null"/> when the table has no such column.</returns>
    internal virtual Excel.ListColumn? FindColumn(Excel.ListObject table, string name)
    {
        ArgumentNullException.ThrowIfNull(table);

        Excel.ListColumns? columns = table.ListColumns;
        if (columns is null)
        {
            return null;
        }

        int count = GetColumnCount(columns);
        for (int index = 1; index <= count; index++)
        {
            Excel.ListColumn? column = GetColumnAt(columns, index);
            if (column is not null && string.Equals(column.Name, name, StringComparison.Ordinal))
            {
                return column;
            }
        }

        return null;
    }

    /// <summary>Reads the column count. Test seam over <c>ListColumns.Count</c>.</summary>
    /// <param name="columns">The column collection.</param>
    /// <returns>The number of columns.</returns>
    internal virtual int GetColumnCount(Excel.ListColumns columns) => columns.Count;

    /// <summary>Reads one column by index. Test seam over <c>ListColumns.Item</c>.</summary>
    /// <param name="columns">The column collection.</param>
    /// <param name="index">The 1-based column index.</param>
    /// <returns>The column, or <see langword="null"/>.</returns>
    internal virtual Excel.ListColumn? GetColumnAt(Excel.ListColumns columns, int index) =>
        columns[index];

    /// <summary>
    /// Reads a column's width in points. Test seam over the COM
    /// <c>ListColumn.Range.Width</c> property, which is <c>System.Object</c>.
    /// </summary>
    /// <param name="column">The column to measure.</param>
    /// <returns>The width in points, or <see langword="null"/> when the host returned no numeric value.</returns>
    /// <remarks>
    /// A <c>ListColumn</c> does not expose <c>Width</c> directly; it inherits it
    /// through its own <c>Range</c> (probed 2026-09-27: <c>ListColumn</c> declares
    /// a <c>Range</c> member and <c>IRange.Width</c> is <c>Object</c>). Reading
    /// the column's range is therefore the real host path, and the
    /// <c>Convert.ToDouble</c> with the invariant culture is required because the
    /// value arrives boxed as a host number.
    /// </remarks>
    internal virtual double? ReadColumnWidth(Excel.ListColumn column)
    {
        ArgumentNullException.ThrowIfNull(column);

        return column.Range is { } range ? ToPoints(range.Width) : null;
    }


    /// <summary>Reads the number of rows in a range. Test seam over <c>Range.Rows.Count</c>.</summary>
    /// <param name="body">The body range.</param>
    /// <returns>The row count, or zero when the host does not report one.</returns>
    internal virtual int GetBodyRowCount(Excel.Range body)
    {
        ArgumentNullException.ThrowIfNull(body);

        Excel.Range? rows = body.Rows;
        return rows?.Count ?? 0;
    }

    /// <summary>Reads one body row by its 1-based index. Test seam over <c>Range.Rows.Item</c>.</summary>
    /// <param name="body">The body range.</param>
    /// <param name="index">The 1-based row index.</param>
    /// <returns>The row range, or <see langword="null"/> when the host does not resolve it.</returns>
    internal virtual Excel.Range? GetBodyRowAt(Excel.Range body, int index)
    {
        ArgumentNullException.ThrowIfNull(body);

        return body.Rows is { } rows ? rows[index] : null;
    }

    /// <summary>
    /// Converts one host-reported measurement to points, treating an absent
    /// measurement as an absent measurement.
    /// </summary>
    /// <param name="raw">The boxed host value, or <see langword="null"/>.</param>
    /// <returns>The points, or <see langword="null"/> when the host reported none.</returns>
    /// <remarks>
    /// Both absence encodings are refused, not converted:
    /// <list type="bullet">
    /// <item><description><see langword="null"/>, which the PIA surfaces for a
    /// member the host has no value for.</description></item>
    /// <item><description><see cref="DBNull.Value"/>, which an
    /// <c>Object</c>-typed Excel member returns when a multi-cell or multi-row
    /// range has no single value — a body with mixed row heights reports its
    /// <c>RowHeight</c> this way. <c>Convert.ToDouble(DBNull.Value)</c> throws
    /// <see cref="InvalidCastException"/>, so treating only <see langword="null"/>
    /// as absent would turn a measurable-in-principle table into an unhandled
    /// exception rather than the typed refusal.</description></item>
    /// </list>
    /// The invariant culture is required either way because the value arrives
    /// boxed as a host number.
    /// </remarks>
    private static double? ToPoints(object? raw) =>
        raw is null or DBNull ? null : Convert.ToDouble(raw, CultureInfo.InvariantCulture);
}
