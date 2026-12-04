using GanttCreator.Core;
using Microsoft.CSharp.RuntimeBinder;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

/// <summary>
/// Live <see cref="IRowBatchDeleter"/>: verifies the recorded ids still form one contiguous,
/// child-free block and removes it with one worksheet-row delete, followed by one outline
/// rebuild.
/// </summary>
public class ExcelRowBatchDeleter(
    object? application,
    IWorksheetProtectionGuard? protectionGuard = null,
    IOutlineGroupPort? outlineGroups = null,
    Action<string>? trace = null) : IRowBatchDeleter, ITableWalkSeams
{
    private readonly Excel.Application? _application = application as Excel.Application;
    private readonly IWorksheetProtectionGuard _protectionGuard =
        protectionGuard ?? new ExcelWorksheetProtectionGuard(application);
    private readonly IOutlineGroupPort? _outlineGroups = outlineGroups;
    private readonly Action<string>? _trace = trace;

    /// <inheritdoc />
    public RowBatchDeleteOutcome RemoveRows(
        IReadOnlyList<GanttRowId> ids,
        GanttChartRef? chart = null)
    {
        ArgumentNullException.ThrowIfNull(ids);
        if (ids.Count == 0)
        {
            return RowBatchDeleteOutcome.Refused(RowBatchDeleteRefusalReason.RowsMoved, "No ids.");
        }

        ProtectionGuardOutcome protection = _protectionGuard.Query();
        if (protection != ProtectionGuardOutcome.NotProtected)
        {
            return RowBatchDeleteOutcome.Refused(
                protection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? RowBatchDeleteRefusalReason.NoActiveWorkbook
                    : RowBatchDeleteRefusalReason.TargetProtected);
        }

        Excel.Workbook? workbook = _application?.ActiveWorkbook;
        if (workbook is null)
        {
            return RowBatchDeleteOutcome.Refused(RowBatchDeleteRefusalReason.NoActiveWorkbook);
        }

        if (!GanttChartTableWalk.TryLocate(
                workbook.Sheets,
                chart,
                this,
                GanttChartContract.IsDataTableName,
                out Excel.Worksheet? worksheet,
                out Excel.ListObject? table)
            || worksheet is null
            || table is null
            || !TryBuildColumnMap(table, out int[]? columnMap)
            || columnMap is null)
        {
            return RowBatchDeleteOutcome.Refused(RowBatchDeleteRefusalReason.TableMissing);
        }

        ProtectionGuardOutcome targetProtection = _protectionGuard.QueryTarget(worksheet);
        if (targetProtection != ProtectionGuardOutcome.NotProtected)
        {
            return RowBatchDeleteOutcome.Refused(
                targetProtection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? RowBatchDeleteRefusalReason.NoActiveWorkbook
                    : RowBatchDeleteRefusalReason.TargetProtected);
        }

        List<object?[]> body = ReadBody(table);
        if (!TryResolveBlock(body, ids, columnMap, out int firstBodyIndex, out string? problem))
        {
            return RowBatchDeleteOutcome.Refused(RowBatchDeleteRefusalReason.RowsMoved, problem);
        }

        if (HasChildren(body, ids, columnMap))
        {
            return RowBatchDeleteOutcome.Refused(
                RowBatchDeleteRefusalReason.HasChildren,
                "A recorded row now has children.");
        }

        Excel.Range? bodyRange = GetDataBodyRange(table);
        if (bodyRange is null)
        {
            return RowBatchDeleteOutcome.Refused(
                RowBatchDeleteRefusalReason.RowsMoved,
                "The table has no body.");
        }

        int firstWorksheetRow = WorksheetRowFor(GetRangeRow(bodyRange), firstBodyIndex);
        int count = ids.Count;

        try
        {
            // The Rows indexer is dynamic in the Excel-DNA interop, so the range is
            // held in a typed local before the PIA accessor runs; a chained
            // `.get_Resize` binds by PIA name and fails on the COM object
            // (GC-20261203-085920-309-01).
            Excel.Range allRows = worksheet.Rows;
            Excel.Range rowRange = allRows[firstWorksheetRow];
            Excel.Range target = ResizeRows(rowRange, count);
            target.Delete(Type.Missing);
        }
        catch (Exception ex) when (ex is System.Runtime.InteropServices.COMException or RuntimeBinderException)
        {
            _trace?.Invoke("gantt.paste.undo refused: " + ex.Message);
            return RowBatchDeleteOutcome.Refused(
                RowBatchDeleteRefusalReason.RowsMoved,
                "Excel refused the row delete.");
        }

        RegroupOutline(table, columnMap, chart);
        _trace?.Invoke("gantt.paste.undo deleted=" + count);
        return RowBatchDeleteOutcome.Ok(count, firstBodyIndex);
    }

    /// <summary>
    /// Converts a one-based body index into the worksheet row that holds it.
    /// </summary>
    /// <param name="firstBodyRow">The one-based worksheet row of the table's first body row.</param>
    /// <param name="bodyIndex">The one-based body index, as <see cref="TryResolveBlock"/> returns it.</param>
    /// <returns>The one-based worksheet row.</returns>
    internal static int WorksheetRowFor(int firstBodyRow, int bodyIndex) =>
        firstBodyRow + bodyIndex - 1;

    /// <summary>
    /// Resolves the recorded ids to the one-based body index of the block's first row.
    /// </summary>
    /// <param name="body">The table body, in body order.</param>
    /// <param name="ids">The recorded row ids.</param>
    /// <param name="columnMap">The schema-column to table-column index map.</param>
    /// <param name="firstBodyIndex">The one-based body index of the first recorded row.</param>
    /// <param name="problem">The refusal sentence, or <see langword="null"/>.</param>
    /// <returns><see langword="true"/> when the ids form one contiguous, child-free block.</returns>
    internal static bool TryResolveBlock(
        IReadOnlyList<object?[]> body,
        IReadOnlyList<GanttRowId> ids,
        int[] columnMap,
        out int firstBodyIndex,
        out string? problem)
    {
        firstBodyIndex = -1;
        problem = null;
        if (ids.Count == 0)
        {
            problem = "No ids.";
            return false;
        }

        HashSet<string> wanted = new(ids.Select(static id => id.Value), StringComparer.Ordinal);
        List<int> positions = [];

        for (int index = 0; index < body.Count; index++)
        {
            string? text = ExcelGanttRowProjection.CellText(body[index], columnMap, "Id");
            if (text is not null && wanted.Contains(text.Trim()))
            {
                positions.Add(index);
            }
        }

        if (positions.Count != wanted.Count)
        {
            problem = "A recorded row is missing or duplicated.";
            return false;
        }

        positions.Sort();
        for (int index = 1; index < positions.Count; index++)
        {
            if (positions[index] != positions[index - 1] + 1)
            {
                problem = "The recorded rows are no longer contiguous.";
                return false;
            }
        }

        firstBodyIndex = positions[0] + 1;
        return true;
    }

    private static bool HasChildren(
        IReadOnlyList<object?[]> body,
        IReadOnlyList<GanttRowId> ids,
        int[] columnMap)
    {
        HashSet<string> wanted = new(ids.Select(static id => id.Value), StringComparer.Ordinal);
        foreach (object?[] row in body)
        {
            string? parent = ExcelGanttRowProjection.CellText(row, columnMap, "ParentId");
            if (parent is not null && wanted.Contains(parent.Trim()))
            {
                return true;
            }
        }

        return false;
    }

    private static bool TryBuildColumnMap(Excel.ListObject table, out int[]? columnMap)
    {
        columnMap = null;
        IReadOnlyList<GanttTableColumn> schema = GanttTableSchema.Default.Columns;
        int[] map = new int[schema.Count];
        Dictionary<string, int> byName = new(StringComparer.Ordinal);
        Excel.ListColumns columns = table.ListColumns;
        int columnCount = columns.Count;
        for (int index = 1; index <= columnCount; index++)
        {
            byName[columns[index].Name] = index;
        }

        for (int schemaIndex = 0; schemaIndex < schema.Count; schemaIndex++)
        {
            if (!byName.TryGetValue(schema[schemaIndex].Name, out int tableIndex))
            {
                if (schema[schemaIndex].IsRequired)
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

    private List<object?[]> ReadBody(Excel.ListObject table)
    {
        Excel.Range? body = GetDataBodyRange(table);
        return body is null ? [] : ExcelValue2Matrix.ReadRows(GetRangeValue2(body));
    }

    private void RegroupOutline(Excel.ListObject table, int[] columnMap, GanttChartRef? chart)
    {
        if (_outlineGroups is null)
        {
            return;
        }

        List<object?[]> body = ReadBody(table);
        List<GanttEvent>? events = ExcelGanttRowProjection.ProjectRows(
            body,
            columnMap,
            out int? _,
            out int? _);
        if (events is null)
        {
            return;
        }

        _ = _outlineGroups.Apply(events, forceRegroup: true, chart: chart);
    }

    internal virtual Excel.Range? GetDataBodyRange(Excel.ListObject table) => table.DataBodyRange;

    /// <summary>Resizes a one-row range to <paramref name="rowCount"/> rows. Test seam over <c>Range.get_Resize</c>.</summary>
    /// <param name="range">The one-row source range.</param>
    /// <param name="rowCount">The new row count.</param>
    /// <returns>The resized range.</returns>
    internal virtual Excel.Range ResizeRows(Excel.Range range, int rowCount) =>
        range.get_Resize(rowCount, Type.Missing);

    internal virtual object? GetRangeValue2(Excel.Range range) => range.Value2;

    internal virtual int GetRangeRow(Excel.Range range) => range.Row;

    internal virtual int GetSheetCount(Excel.Sheets sheets) => sheets.Count;

    internal virtual Excel.Worksheet GetSheetAt(Excel.Sheets sheets, int index) => sheets[index];

    internal virtual int GetListObjectCount(Excel.ListObjects listObjects) => listObjects.Count;

    internal virtual Excel.ListObject GetTableAt(Excel.ListObjects listObjects, int index) =>
        listObjects[index];

    int ITableWalkSeams.GetSheetCount(Excel.Sheets sheets) => GetSheetCount(sheets);

    object? ITableWalkSeams.GetSheetAt(Excel.Sheets sheets, int index) => GetSheetAt(sheets, index);

    int ITableWalkSeams.GetListObjectCount(Excel.ListObjects objects) => GetListObjectCount(objects);

    Excel.ListObject? ITableWalkSeams.GetTableAt(Excel.ListObjects objects, int index) =>
        GetTableAt(objects, index);

    void ITableWalkSeams.ReleaseAcquired(object? proxy) => ComProxyRelease.Release(proxy);
}
