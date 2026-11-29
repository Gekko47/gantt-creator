using GanttCreator.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

/// <summary>Excel identity repair adapter for the visible Gantt table.</summary>
public class ExcelGanttRowIdentityRepairer(object? application, IWorksheetProtectionGuard? protectionGuard = null)
    : IGanttRowIdentityRepairer, ITableWalkSeams
{
    private readonly Excel.Application? _application = application as Excel.Application;
    private readonly IWorksheetProtectionGuard _protectionGuard = protectionGuard ?? new ExcelWorksheetProtectionGuard(application);

    /// <inheritdoc />
    public GanttRowIdentityRepairOutcome Repair(GanttChartRef? chart = null)
    {
        Excel.Application? application = _application;
        Excel.Workbook? workbook = application?.ActiveWorkbook;
        if (workbook is null || !TryFindTable(workbook.Sheets, chart, out Excel.Worksheet? worksheet, out Excel.ListObject? table) || worksheet is null || table is null)
        {
            return GanttRowIdentityRepairOutcome.Refused(GanttRowIdentityRepairRefusalReason.TableMissing);
        }

        ProtectionGuardOutcome protection = _protectionGuard.QueryTarget(worksheet);
        if (protection != ProtectionGuardOutcome.NotProtected)
        {
            return GanttRowIdentityRepairOutcome.Refused(
                protection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? GanttRowIdentityRepairRefusalReason.NoActiveWorkbook
                    : GanttRowIdentityRepairRefusalReason.TargetProtected
            );
        }

        Excel.Range? body = GetTableBody(table);
        if (body is null)
        {
            return GanttRowIdentityRepairOutcome.Ok(0);
        }

        List<object?[]> rows = ExcelValue2Matrix.ReadRows(GetBodyValues(body));
        int idIndex = FindColumnIndex(table, "Id");
        int parentIdIndex = FindColumnIndex(table, "ParentId");
        if (idIndex < 0)
        {
            return GanttRowIdentityRepairOutcome.Refused(GanttRowIdentityRepairRefusalReason.TableMissing);
        }

        int rowCount = rows.Count;
        string[] originalIds = new string[rowCount];
        Dictionary<string, int> canonicalIndexes = new Dictionary<string, int>(StringComparer.Ordinal);
        Dictionary<string, int> idOccurrences = new Dictionary<string, int>(StringComparer.Ordinal);
        for (int rowIndex = 0; rowIndex < rowCount; rowIndex++)
        {
            originalIds[rowIndex] = ToText(rows[rowIndex].ElementAtOrDefault(idIndex)).Trim();
            _ = canonicalIndexes.TryAdd(originalIds[rowIndex], rowIndex);
            _ = idOccurrences.TryGetValue(originalIds[rowIndex], out int occurrences);
            idOccurrences[originalIds[rowIndex]] = occurrences + 1;
        }

        Dictionary<int, GanttRowId> replacements = [];
        HashSet<string> used = new HashSet<string>(StringComparer.Ordinal);
        for (int rowIndex = 0; rowIndex < rowCount; rowIndex++)
        {
            string original = originalIds[rowIndex];
            if (GanttRowId.TryParse(original, out _))
            {
                _ = used.Add(original);
            }
        }
        for (int rowIndex = 0; rowIndex < rowCount; rowIndex++)
        {
            string original = originalIds[rowIndex];
            bool malformed = !GanttRowId.TryParse(original, out _);
            bool duplicate = !canonicalIndexes.TryGetValue(original, out int canonicalIndex) || canonicalIndex != rowIndex;
            if (malformed || duplicate)
            {
                GanttRowId replacement = NewUniqueId(used);
                _ = used.Add(replacement.Value);
                replacements[rowIndex] = replacement;
            }
        }

        int repaired = 0;
        foreach (KeyValuePair<int, GanttRowId> pair in replacements.OrderBy(pair => pair.Key))
        {
            GetCell(body, pair.Key + 1, idIndex + 1).Value2 = pair.Value.Value;
            repaired++;
        }

        if (parentIdIndex >= 0)
        {
            for (int rowIndex = 0; rowIndex < rowCount; rowIndex++)
            {
                string parentText = ToText(rows[rowIndex].ElementAtOrDefault(parentIdIndex)).Trim();

                // A blank cell is not a reference. A duplicated Id has no single
                // canonical replacement, so ADR-0011 leaves it unchanged and
                // GanttRowValidator reports it as ParentAmbiguous instead.
                if (parentText.Length == 0
                    || !idOccurrences.TryGetValue(parentText, out int parentOccurrences)
                    || parentOccurrences > 1)
                {
                    continue;
                }

                if (canonicalIndexes.TryGetValue(parentText, out int parentRowIndex)
                    && replacements.TryGetValue(parentRowIndex, out GanttRowId? replacement)
                    && replacement is not null)
                {
                    GetCell(body, rowIndex + 1, parentIdIndex + 1).Value2 = replacement.Value;
                    repaired++;
                }
            }
        }

        return GanttRowIdentityRepairOutcome.Ok(repaired);
    }

    private static GanttRowId NewUniqueId(HashSet<string> used)
    {
        GanttRowId id;
        do
        {
            id = GanttRowId.New();
        } while (used.Contains(id.Value));

        return id;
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

    private static int FindColumnIndex(Excel.ListObject table, string name)
    {
        Excel.ListColumns columns = table.ListColumns;
        int count = columns.Count;
        for (int index = 1; index <= count; index++)
        {
            if (string.Equals(columns[index].Name, name, StringComparison.Ordinal))
            {
                return index - 1;
            }
        }

        return -1;
    }

    private static string ToText(object? value) =>
        Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture) ?? string.Empty;

    /// <summary>
    /// Returns the cell at the one-based body row and one-based table-column
    /// index. Test seam over the COM <c>Range.Cells[row, column]</c> dispatch,
    /// so contract tests can intercept per-cell writes without a worksheet.
    /// </summary>
    internal virtual Excel.Range GetCell(Excel.Range body, int row, int column)
    {
        Excel.Range cells = body.Cells;
        return cells[row, column];
    }

    internal virtual int GetSheetCount(Excel.Sheets sheets) => sheets.Count;

    internal virtual Excel.Worksheet GetSheetAt(Excel.Sheets sheets, int index) => sheets[index];

    internal virtual int GetListObjectCount(Excel.ListObjects objects) => objects.Count;

    internal virtual Excel.ListObject GetTableAt(Excel.ListObjects objects, int index) => objects[index];

    internal virtual Excel.Range? GetTableBody(Excel.ListObject table) => table.DataBodyRange;

    internal virtual object? GetBodyValues(Excel.Range body) => body.Value2;

    int ITableWalkSeams.GetSheetCount(Excel.Sheets sheets) => GetSheetCount(sheets);

    object? ITableWalkSeams.GetSheetAt(Excel.Sheets sheets, int index) => GetSheetAt(sheets, index);

    int ITableWalkSeams.GetListObjectCount(Excel.ListObjects objects) => GetListObjectCount(objects);

    Excel.ListObject? ITableWalkSeams.GetTableAt(Excel.ListObjects objects, int index) => GetTableAt(objects, index);

    void ITableWalkSeams.ReleaseAcquired(object? proxy) => ComProxyRelease.Release(proxy);
}
