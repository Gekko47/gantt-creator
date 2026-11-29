using System.Runtime.InteropServices;
using GanttCreator.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

/// <summary>
/// Excel adapter for the native-copy identity repair (ADR-0078 D9).
/// </summary>
/// <remarks>
/// <para>
/// The repair only acts on sheets the locator has already proved ambiguous: the locator reports a
/// sheet only when a non-default <c>GanttCreator.ChartId</c> is shared with a sheet whose table IS
/// contract-named, which is the proof that the other sheet is a copy of a chart.
/// </para>
/// <para>
/// Each repaired sheet gets the next free <c>tblGanttData[_N]</c> name, because Excel renamed the copy
/// outside the scheme, and a fresh sheet-scoped identity, because it kept the source's. Rows are never
/// read or written, so the repair cannot lose schedule data.
/// </para>
/// </remarks>
public class ExcelGanttChartIdentityRepairer(
    object? application,
    IGanttChartLocator? chartLocator = null,
    IWorksheetProtectionGuard? protectionGuard = null)
    : IGanttChartIdentityRepairer
{
    private readonly Excel.Application? _application = application as Excel.Application;
    private readonly IGanttChartLocator _chartLocator = chartLocator ?? new ExcelGanttChartLocator(application);
    private readonly IWorksheetProtectionGuard _protectionGuard =
        protectionGuard ?? new ExcelWorksheetProtectionGuard(application);

    /// <inheritdoc />
    public GanttChartIdentityRepairOutcome Repair()
    {
        // The shared guard is the first operation in this mutating entry point, per the
        // architecture rule every mutating adapter follows.
        ProtectionGuardOutcome protection = _protectionGuard.Query();
        if (protection == ProtectionGuardOutcome.NoActiveWorkbook)
        {
            return GanttChartIdentityRepairOutcome.Refused(GanttChartIdentityRepairRefusal.NoActiveWorkbook);
        }

        Excel.Application? app = _application;
        Excel.Workbook? workbook = app is null ? null : GetActiveWorkbook(app);
        if (workbook is null)
        {
            return GanttChartIdentityRepairOutcome.Refused(GanttChartIdentityRepairRefusal.NoActiveWorkbook);
        }

        IReadOnlyList<GanttChartAmbiguousCopy> copies = _chartLocator.FindAmbiguousCopies();
        if (copies.Count == 0)
        {
            return GanttChartIdentityRepairOutcome.Ok(0);
        }

        int repaired = 0;
        HashSet<string> takenTableNames = new(StringComparer.OrdinalIgnoreCase);
        foreach (string name in ReadWorkbookTableNames(workbook))
        {
            _ = takenTableNames.Add(name);
        }

        foreach (GanttChartAmbiguousCopy copy in copies)
        {
            Excel.Worksheet? sheet = FindSheet(workbook, copy.SheetName);
            if (sheet is null)
            {
                return GanttChartIdentityRepairOutcome.Refused(GanttChartIdentityRepairRefusal.SheetMissing);
            }

            Excel.ListObject? table = FindFirstTable(sheet);
            if (table is null)
            {
                return GanttChartIdentityRepairOutcome.Refused(GanttChartIdentityRepairRefusal.NotAChart);
            }

            string nextName = GanttChartContract.NextFreeTableName(takenTableNames);
            try
            {
                SetTableName(table, nextName);
                WriteIdentity(sheet, GanttChartId.New());
            }
            catch (COMException)
            {
                return GanttChartIdentityRepairOutcome.Refused(GanttChartIdentityRepairRefusal.WriteFailed);
            }
            finally
            {
                ComProxyRelease.Release(table);
            }

            _ = takenTableNames.Add(nextName);
            repaired++;
        }

        return GanttChartIdentityRepairOutcome.Ok(repaired);
    }

    /// <summary>Reads the active workbook. Test seam.</summary>
    /// <param name="application">The application object.</param>
    /// <returns>The active workbook, or null.</returns>
    internal virtual Excel.Workbook? GetActiveWorkbook(Excel.Application application) =>
        application.ActiveWorkbook;

    /// <summary>Reads a workbook's sheets. Test seam.</summary>
    /// <param name="workbook">The workbook.</param>
    /// <returns>The sheet collection.</returns>
    internal virtual Excel.Sheets GetSheets(Excel.Workbook workbook) => workbook.Sheets;

    /// <summary>Counts a sheet collection. Test seam.</summary>
    /// <param name="sheets">The collection.</param>
    /// <returns>The one-based count.</returns>
    internal virtual int GetSheetCount(Excel.Sheets sheets) => sheets.Count;

    /// <summary>Reads one sheet by one-based index. Test seam.</summary>
    /// <param name="sheets">The collection.</param>
    /// <param name="index">The one-based index.</param>
    /// <returns>The sheet.</returns>
    internal virtual object? GetSheetAt(Excel.Sheets sheets, int index) => sheets[index];

    /// <summary>Reads a sheet's name. Test seam.</summary>
    /// <param name="worksheet">The sheet.</param>
    /// <returns>The live name.</returns>
    internal virtual string GetSheetName(Excel.Worksheet worksheet) => worksheet.Name;

    /// <summary>Reads a sheet's tables. Test seam.</summary>
    /// <param name="worksheet">The sheet.</param>
    /// <returns>The table collection, or null.</returns>
    internal virtual Excel.ListObjects? GetListObjects(Excel.Worksheet worksheet) => worksheet.ListObjects;

    /// <summary>Counts a table collection. Test seam.</summary>
    /// <param name="tables">The collection.</param>
    /// <returns>The one-based count.</returns>
    internal virtual int GetTableCount(Excel.ListObjects tables) => tables.Count;

    /// <summary>Reads one table by one-based index. Test seam.</summary>
    /// <param name="tables">The collection.</param>
    /// <param name="index">The one-based index.</param>
    /// <returns>The table.</returns>
    internal virtual object? GetTableAt(Excel.ListObjects tables, int index) => tables[index];

    /// <summary>Reads a table's name. Test seam.</summary>
    /// <param name="table">The table.</param>
    /// <returns>The live name.</returns>
    internal virtual string GetTableName(Excel.ListObject table) => table.Name;

    /// <summary>Renames a table. Test seam.</summary>
    /// <param name="table">The table.</param>
    /// <param name="name">The new name.</param>
    internal virtual void SetTableName(Excel.ListObject table, string name) => table.Name = name;

    /// <summary>Writes a sheet's chart identity. Test seam.</summary>
    /// <param name="worksheet">The sheet.</param>
    /// <param name="id">The fresh identity.</param>
    /// <remarks>
    /// The copy already carries the source's sheet-scoped name, so the ordinary path replaces its
    /// <c>RefersTo</c>; the add path covers a sheet whose name was removed by hand.
    /// </remarks>
    internal virtual void WriteIdentity(Excel.Worksheet worksheet, GanttChartId id)
    {
        string refersTo = "=\"" + id.Value + "\"";
        Excel.Names names = worksheet.Names;
        try
        {
            foreach (object? entry in names)
            {
                try
                {
                    if (entry is Excel.Name located && GanttWorkbookContract.IsChartIdName(located.Name))
                    {
                        located.RefersTo = refersTo;
                        return;
                    }
                }
                finally
                {
                    ComProxyRelease.Release(entry);
                }
            }

            _ = names.Add(GanttWorkbookContract.ChartIdDefinedName, refersTo);
        }
        finally
        {
            ComProxyRelease.Release(names);
        }
    }

    /// <summary>Reads every table name in the workbook. Test seam.</summary>
    /// <param name="workbook">The workbook.</param>
    /// <returns>The live table names.</returns>
    internal virtual IReadOnlyList<string> ReadWorkbookTableNames(Excel.Workbook workbook)
    {
        List<string> names = [];
        Excel.Sheets sheets = GetSheets(workbook);
        int sheetCount = GetSheetCount(sheets);
        for (int index = 1; index <= sheetCount; index++)
        {
            object? sheet = GetSheetAt(sheets, index);
            try
            {
                if (sheet is not Excel.Worksheet worksheet)
                {
                    continue;
                }

                Excel.ListObjects? tables = GetListObjects(worksheet);
                if (tables is null)
                {
                    continue;
                }

                try
                {
                    int tableCount = GetTableCount(tables);
                    for (int tableIndex = 1; tableIndex <= tableCount; tableIndex++)
                    {
                        object? table = GetTableAt(tables, tableIndex);
                        try
                        {
                            if (table is Excel.ListObject located)
                            {
                                names.Add(GetTableName(located));
                            }
                        }
                        finally
                        {
                            ComProxyRelease.Release(table);
                        }
                    }
                }
                finally
                {
                    ComProxyRelease.Release(tables);
                }
            }
            finally
            {
                ComProxyRelease.Release(sheet);
            }
        }

        return names;
    }

    private Excel.Worksheet? FindSheet(Excel.Workbook workbook, string sheetName)
    {
        Excel.Sheets sheets = GetSheets(workbook);
        int count = GetSheetCount(sheets);
        for (int index = 1; index <= count; index++)
        {
            object? candidate = GetSheetAt(sheets, index);
            if (candidate is Excel.Worksheet worksheet
                && string.Equals(GetSheetName(worksheet), sheetName, StringComparison.OrdinalIgnoreCase))
            {
                return worksheet;
            }

            ComProxyRelease.Release(candidate);
        }

        return null;
    }

    private Excel.ListObject? FindFirstTable(Excel.Worksheet worksheet)
    {
        Excel.ListObjects? tables = GetListObjects(worksheet);
        if (tables is null)
        {
            return null;
        }

        try
        {
            return GetTableCount(tables) > 0 && GetTableAt(tables, 1) is Excel.ListObject table
                ? table
                : null;
        }
        finally
        {
            ComProxyRelease.Release(tables);
        }
    }
}
