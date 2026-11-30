using System.Diagnostics.CodeAnalysis;
using System.Runtime.InteropServices;
using GanttCreator.Core;
using Microsoft.Office.Interop.Excel;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

/// <summary>
/// Live adapter that writes the engine-owned <c>Duration</c> column in ONE bulk
/// pass over the column range (R4.7F D5).
/// </summary>
/// <param name="application">
/// The Excel application object, or <see langword="null"/> when the host supplied
/// none. A foreign object fails the interface cast and degrades to the
/// no-active-workbook refusal with no mutation.
/// </param>
/// <param name="protectionGuard">
/// The protection guard, consulted first per ADR-0008 D4 because this adapter
/// mutates.
/// </param>
/// <remarks>
/// <para>
/// <b>Why one ranged write rather than N cell writes.</b> D5 requires it and the cost
/// is observable: N COM round-trips over a 1,000-event table dominate Refresh time
/// (REV5 §22 instruction 12). The adapter therefore reads the whole <c>Duration</c>
/// column once, merges the plan into it, and assigns it back <b>once</b>. There is no
/// per-cell write path, so a regression that reintroduced one would have to add it.
/// </para>
/// <para>
/// <b>Why an empty plan writes nothing.</b> A correctly written sheet produces an
/// empty write set, and touching the range at all would mark the workbook dirty on
/// every Refresh.
/// </para>
/// <para>
/// <b>Why the adapter merges rather than overwrites.</b> The plan only names rows
/// whose value <em>changes</em>, so the range is read, patched at those rows, and
/// written back. Overwriting wholesale would be fewer reads but would stamp the
/// whole column on every Refresh.
/// </para>
/// <para>
/// COM ownership follows the approved traversal policy: the shared locator releases
/// the table and collection proxies it skips, and never releases the table or
/// worksheet it returns. The <c>Application</c>, <c>Workbook</c>, <c>Worksheet</c>,
/// <c>ListObject</c> and <c>Range</c> objects are Excel-owned shared roots; every
/// proxy is held in a local used without chained member expressions.
/// </para>
/// </remarks>
public class ExcelDurationWriter(
    object? application,
    IWorksheetProtectionGuard? protectionGuard = null) : ExcelTableAdapterBase, IDurationWritePort
{
    private readonly Application? _application = application as Application;
    private readonly IWorksheetProtectionGuard _protectionGuard =
        protectionGuard ?? new ExcelWorksheetProtectionGuard(application);

    /// <inheritdoc />
    public DurationWriteOutcome Write(DurationWritePlan plan, GanttChartRef? chart = null)
    {
        ArgumentNullException.ThrowIfNull(plan);

        if (plan.WriteCount == 0)
        {
            // No-op: do not touch the range, so a correctly written sheet is not
            // marked dirty by a Refresh.
            return DurationWriteOutcome.Ok(0, 0);
        }

        Application? application = _application;
        Workbook? workbook = application?.ActiveWorkbook;
        if (workbook is null)
        {
            return DurationWriteOutcome.Refused(DurationWriteRefusalReason.NoActiveWorkbook);
        }

        if (!TryFindTableFor(workbook.Sheets, chart, out Worksheet? worksheet, out ListObject? table)
            || worksheet is null
            || table is null)
        {
            return DurationWriteOutcome.Refused(DurationWriteRefusalReason.TableMissing);
        }

        // First check in a mutating adapter (ADR-0008 D4), before any COM write.
        ProtectionGuardOutcome protection = _protectionGuard.QueryTarget(worksheet);
        if (protection != ProtectionGuardOutcome.NotProtected)
        {
            return DurationWriteOutcome.Refused(
                protection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? DurationWriteRefusalReason.NoActiveWorkbook
                    : DurationWriteRefusalReason.TargetProtected);
        }

        if (!TryGetDurationColumnRange(table, out Excel.Range? column) || column is null)
        {
            return DurationWriteOutcome.Refused(DurationWriteRefusalReason.TableMissing);
        }

        // A one-row, one-column `Value2` range returns a bare scalar, not a
        // SAFEARRAY, so `ReadRows` (which only handles the array shape) reports no
        // rows. That is not an empty column -- it is a column with one cell -- and
        // treating it as empty refused the write for a workbook that plainly has a
        // `Duration` value to write. The scalar is normalised into the same one-row,
        // one-cell shape here; array payloads keep going through `ReadRows` unchanged.
        object? raw = GetRangeValues(column);
        List<object?[]> current = raw is Array
            ? ExcelValue2Matrix.ReadRows(raw)
            : [RawValueRow(raw)];
        if (current.Count == 0)
        {
            return DurationWriteOutcome.Refused(DurationWriteRefusalReason.WriteFailed);
        }

        // Merge the plan into the existing column, patching only the rows the plan
        // names. Row numbers are the one-based body index the plan uses, and the
        // matrix rows are in the same order.
        object?[] merged = new object?[current.Count];
        for (int index = 0; index < current.Count; index++)
        {
            merged[index] = current[index].Length > 0 ? current[index][0] : null;
        }

        foreach (DurationWrite write in plan.Writes)
        {
            int target = write.RowNumber - 1;
            if (target < 0 || target >= merged.Length)
            {
                // Refuse the whole write rather than `continue`. Skipping the row and
                // carrying on wrote back a column that silently omitted a planned
                // value, then reported `plan.WriteCount` cells as written -- so the
                // caller was told every planned duration had landed when one had not,
                // and the only symptom was a stale number in a cell nobody was
                // watching. An out-of-range target means the plan and the table
                // disagree about the table's extent, which is not something this
                // adapter may resolve by guessing.
                return DurationWriteOutcome.Refused(DurationWriteRefusalReason.WriteFailed);
            }

            // An empty text is written as null, which is how Excel stores a blank
            // cell; writing "" would leave a zero-length string the reader would
            // report as present-but-empty.
            merged[target] = write.Text.Length == 0 ? null : write.Text;
        }

        try
        {
            SetRangeValues(column, ToTwoDimensional(merged));
        }
        catch (COMException)
        {
            return DurationWriteOutcome.Refused(DurationWriteRefusalReason.WriteFailed);
        }

        return DurationWriteOutcome.Ok(plan.WriteCount, plan.WriteCount);
    }

    /// <summary>
    /// Wraps a scalar <c>Value2</c> payload as the one-row, one-cell shape the merge
    /// below reads, so a single-body-row table takes the same path as a many-row one.
    /// </summary>
    /// <param name="value">The scalar cell value Excel returned.</param>
    /// <returns>A single row carrying that one value.</returns>
    private static object?[] RawValueRow(object? value) => [value];

    /// <summary>
    /// Converts the merged column into the rectangular payload Excel's
    /// <c>Value2</c> assignment requires.
    /// </summary>
    /// <param name="values">The merged column values, one per body row.</param>
    /// <returns>A one-based <c>object[,]</c> for assignment.</returns>
    [SuppressMessage(
        "Performance",
        "CA1814:MultiDimArrays",
        Justification = "Excel's Value2 is a SAFEARRAY and is written through a multidimensional array. A jagged array cannot express it, so the analyzer's preferred shape is not available here.")]
    [SuppressMessage(
        "Performance",
        "CA1859:UseConcreteTypesWhenPossible",
        Justification = "The payload is assigned to a COM property typed as object, so the declared return type must stay object.")]
    private static object ToTwoDimensional(object?[] values)
    {
        object[,] payload = new object[values.Length, 1];
        for (int row = 0; row < values.Length; row++)
        {
            payload[row, 0] = values[row]!;
        }

        return payload;
    }

    /// <summary>
    /// Locates the <c>Duration</c> column's body range. Test seam over the COM
    /// parameterised properties.
    /// </summary>
    /// <param name="table">The Gantt data table.</param>
    /// <param name="column">The body range of the <c>Duration</c> column.</param>
    /// <returns>Whether the column was found and has a body.</returns>
    internal virtual bool TryGetDurationColumnRange(
        ListObject table,
        out Excel.Range? column)
    {
        ArgumentNullException.ThrowIfNull(table);

        column = null;
        ListColumns? columns = table.ListColumns;
        if (columns is null)
        {
            return false;
        }

        int columnCount = columns.Count;
        for (int index = 1; index <= columnCount; index++)
        {
            ListColumn candidate = GetColumnAt(columns, index);
            if (string.Equals(candidate.Name, "Duration", StringComparison.Ordinal))
            {
                column = candidate.DataBodyRange;
                return column is not null;
            }
        }

        return false;
    }

    /// <summary>Reads the range's bulk <c>Value2</c> payload. Test seam.</summary>
    /// <param name="range">The range to read.</param>
    /// <returns>The raw payload.</returns>
    internal virtual object? GetRangeValues(Excel.Range range)
    {
        ArgumentNullException.ThrowIfNull(range);
        return range.Value2;
    }

    /// <summary>Assigns the range's bulk <c>Value2</c> payload. Test seam.</summary>
    /// <param name="range">The range to write.</param>
    /// <param name="payload">The two-dimensional payload.</param>
    internal virtual void SetRangeValues(Excel.Range range, object payload)
    {
        ArgumentNullException.ThrowIfNull(range);
        range.Value2 = payload;
    }

    /// <summary>Finds the Gantt worksheet and its table. Test seam.</summary>
    /// <param name="sheets">The workbook's sheet collection.</param>
    /// <param name="worksheet">The resolved worksheet.</param>
    /// <param name="table">The resolved table.</param>
    /// <returns>Whether both were found.</returns>
    /// <remarks>
    /// <para>
    /// The sheets are enumerated as <see cref="object"/> rather than as
    /// <c>Excel.Worksheet</c>. A workbook can hold a chart sheet, and the strongly-typed
    /// <c>foreach</c> performs a runtime cast on every element: a chart sheet raised
    /// InvalidCastException out of the middle of the loop, so a workbook the add-in
    /// must handle refused to write with an exception rather than a typed refusal.
    /// Enumerating as <see cref="object"/> and skipping anything that is not a
    /// worksheet makes the scan total over whatever the workbook contains.
    /// </para>
    /// <para>
    /// The table name comes from <see cref="GanttTableSchema.TableName"/> rather than a
    /// literal, so the single authority for the name is the schema. The comparison is
    /// case-insensitive because Excel preserves whatever case a name was created with,
    /// and a workbook whose table was created by an earlier build with different
    /// capitalisation is the same table.
    /// </para>
    /// </remarks>
    internal virtual bool TryFindTable(
        Sheets sheets,
        out Worksheet? worksheet,
        out ListObject? table) =>
        TryLocateTable(sheets, out worksheet, out table);

    /// <summary>Locates the chart's table, keeping the uncharted seam for tests.</summary>
    /// <param name="sheets">The workbook's sheet collection.</param>
    /// <param name="chart">The chart to write, or <see langword="null"/> for the first chart.</param>
    /// <param name="worksheet">The owning worksheet, or <see langword="null"/>.</param>
    /// <param name="table">The table, or <see langword="null"/>.</param>
    /// <returns>Whether both were found.</returns>
    private bool TryFindTableFor(
        Sheets sheets,
        GanttChartRef? chart,
        out Worksheet? worksheet,
        out ListObject? table) =>
        chart is null
            ? TryFindTable(sheets, out worksheet, out table)
            : TryLocateTable(sheets, chart, out worksheet, out table);

    /// <summary>Returns the list column at the one-based index. Test seam.</summary>
    /// <param name="columns">The table's list columns.</param>
    /// <param name="index">The one-based column index.</param>
    /// <returns>The list column.</returns>
    internal virtual ListColumn GetColumnAt(ListColumns columns, int index) => columns[index];
}
