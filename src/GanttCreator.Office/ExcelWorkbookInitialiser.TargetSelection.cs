using System.Globalization;
using GanttCreator.Core;
using Microsoft.Office.Interop.Excel;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

public partial class ExcelWorkbookInitialiser
{
    /// <summary>
    /// Determines whether the worksheet is pristine enough for GanttCreator to
    /// take over in place. The cell checks use the underlying used range, not
    /// formatted display text. Every collection is read once through a local
    /// COM proxy; the predicate never mutates workbook state.
    /// </summary>
    /// <param name="worksheet">The candidate target worksheet.</param>
    /// <param name="workbook">The workbook that owns the candidate.</param>
    /// <param name="application">The Excel application used for <c>CountA</c>.</param>
    /// <returns><see langword="true"/> when the worksheet is pristine.</returns>
    private bool IsPristy(Worksheet worksheet, Workbook workbook, Application application)
    {
        Excel.Range? usedRange = worksheet.UsedRange;
        if (usedRange is not null)
        {
            if (!string.Equals(GetUsedRangeAddress(usedRange), "$A$1", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            WorksheetFunction functions = application.WorksheetFunction;
            if (functions.CountA(usedRange) != 0)
            {
                return false;
            }
        }

        Shapes shapes = worksheet.Shapes;
        Comments comments = worksheet.Comments;
        CommentsThreaded threadedComments = worksheet.CommentsThreaded;
        Names sheetNames = worksheet.Names;
        ListObjects listObjects = worksheet.ListObjects;
        QueryTables queryTables = worksheet.QueryTables;
        Hyperlinks hyperlinks = worksheet.Hyperlinks;
        Names workbookNames = workbook.Names;

        return shapes.Count == 0
            && comments.Count == 0
            && threadedComments.Count == 0
            && sheetNames.Count == 0
            && workbookNames.Count == 0
            && listObjects.Count == 0
            && GetPivotTableCount(worksheet) == 0
            && queryTables.Count == 0
            && hyperlinks.Count == 0;
    }

    /// <summary>
    /// Determines whether any worksheet in the workbook already contains a
    /// list object named <c>tblGanttData</c>. This runs before any sheets or
    /// headers are created and inspects every worksheet.
    /// </summary>
    /// <param name="sheets">The workbook's sheets.</param>
    /// <returns><see langword="true"/> when the table name is already taken on any worksheet.</returns>
    private bool AnyWorksheetContainsTable(Sheets sheets)
    {
        ArgumentNullException.ThrowIfNull(sheets);

        if (!GanttChartTableWalk.TryLocate(
                sheets,
                chart: null,
                this,
                GanttChartContract.IsDataTableName,
                out Worksheet? worksheet,
                out ListObject? table)
            || worksheet is null
            || table is null)
        {
            return false;
        }

        ComProxyRelease.Release(table);
        ComProxyRelease.Release(worksheet);
        return true;
    }

    /// <summary>
    /// Resolves the deterministic Gantt sheet label: the contract label when
    /// no other sheet uses it, otherwise Excel's own <c>" (n)"</c> suffix
    /// convention with the first free <c>n</c>.
    /// </summary>
    /// <param name="sheets">The workbook's sheets.</param>
    /// <param name="excludeSheetName">
    /// The candidate target's own current name during an adopt (it is about
    /// to be renamed), or <see langword="null"/> on the create path.
    /// </param>
    /// <returns>The available, culture-invariant label.</returns>
    private string ResolveAvailableLabel(Sheets sheets, string? excludeSheetName)
    {
        string baseLabel = GanttWorkbookContract.GanttSheetLabel;
        if (!NameTakenByOtherSheet(sheets, baseLabel, excludeSheetName))
        {
            return baseLabel;
        }

        for (int suffix = 2; ; suffix++)
        {
            string candidate = string.Create(
                CultureInfo.InvariantCulture, $"{baseLabel} ({suffix})");
            if (!NameTakenByOtherSheet(sheets, candidate, excludeSheetName))
            {
                return candidate;
            }
        }
    }

    /// <summary>
    /// Determines whether <paramref name="name"/> is used by any sheet other
    /// than the one whose name equals <paramref name="excludeSheetName"/>.
    /// Workbook.Sheets includes chart sheets; the Sheets collection exposes
    /// Name on every sheet type, so chart-sheet names participate in
    /// availability validation.
    /// </summary>
    /// <param name="sheets">The workbook's sheets.</param>
    /// <param name="name">The candidate name.</param>
    /// <param name="excludeSheetName">The name to ignore, or <see langword="null"/>.</param>
    /// <returns><see langword="true"/> when the name is taken.</returns>
    private bool NameTakenByOtherSheet(Sheets sheets, string name, string? excludeSheetName)
    {
        int count = sheets.Count;
        for (int index = 1; index <= count; index++)
        {
            // Every sheet in the collection exposes Name, including chart
            // sheets (which are not Excel.Worksheet). Use the unsealed cast
            // chain via GetSheetAt to keep the seam consistent with the test
            // seam pattern, then widen to object only for Name access on
            // chart sheets that are not Excel.Worksheet.
            object sheet = GetSheetAt(sheets, index);
            string sheetName = sheet switch
            {
                Worksheet worksheet => worksheet.Name,
                _ => (string)sheet.GetType().InvokeMember(
                    "Name",
                    System.Reflection.BindingFlags.GetProperty,
                    null,
                    sheet,
                    null,
                    CultureInfo.InvariantCulture)!,
            };
            if (excludeSheetName is not null
                && string.Equals(sheetName, excludeSheetName, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            if (string.Equals(sheetName, name, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// Creates the new target worksheet after the active sheet.
    /// </summary>
    /// <param name="sheets">The workbook's sheets.</param>
    /// <param name="activeWorksheet">The current active worksheet, or <see langword="null"/>.</param>
    /// <returns>The created worksheet.</returns>
    private static Worksheet CreateTargetSheet(Sheets sheets, Worksheet? activeWorksheet)
    {
        Worksheet created = activeWorksheet is null
            ? (Worksheet)sheets.Add()
            : (Worksheet)sheets.Add(After: activeWorksheet);
        return created;
    }

    /// <summary>
    /// Finds the add-in's own table on <paramref name="target"/>, or
    /// <see langword="null"/> when it is absent or already deleted.
    /// </summary>
    /// <param name="target">The Gantt worksheet.</param>
    /// <returns>The named table, or <see langword="null"/>.</returns>
    private ListObject? FindDataTable(Worksheet target)
    {
        try
        {
            // One proxy in a local, used for BOTH the count and the indexed lookup.
            // Reaching `target.ListObjects` twice re-enters the COM property getter and
            // yields two RCWs for one host collection, which is exactly the chained
            // access the COM-ownership rule forbids.
            ListObjects listObjects = target.ListObjects;
            return GanttChartTableWalk.TryLocate(
                listObjects,
                this,
                GanttChartContract.IsDataTableName,
                out ListObject? table)
                ? table
                : null;
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            // The worksheet is gone; there is no table to find.
        }

        return null;
    }

    // ---- ITableWalkSeams (explicit: the seams stay internal to this initialiser) ----

    int ITableWalkSeams.GetSheetCount(Sheets sheets) => sheets.Count;

    object? ITableWalkSeams.GetSheetAt(Sheets sheets, int index) => GetSheetAt(sheets, index);

    int ITableWalkSeams.GetListObjectCount(ListObjects objects) => objects.Count;

    ListObject? ITableWalkSeams.GetTableAt(ListObjects objects, int index) => GetTableAt(objects, index);

    void ITableWalkSeams.ReleaseAcquired(object? proxy) => ComProxyRelease.Release(proxy);

    /// <summary>
    /// Determines whether the worksheet is protected against edits.
    /// </summary>
    /// <param name="worksheet">The worksheet to inspect.</param>
    /// <returns><see langword="true"/> when the worksheet is protected.</returns>
    private static bool IsWorksheetProtected(Worksheet worksheet) =>
        // The ProtectContents flag indicates cell-level protection is active.
        // A protected worksheet blocks headerRange.Value2 writes.
        worksheet.ProtectContents;

    /// <summary>
    /// Determines whether the workbook structure is protected, which blocks
    /// sheet creation, deletion, rename, and move operations.
    /// </summary>
    /// <param name="workbook">The workbook to inspect.</param>
    /// <returns><see langword="true"/> when the workbook structure is protected.</returns>
    private static bool IsWorkbookStructureProtected(Workbook workbook) =>
        // The ProtectStructure flag indicates workbook-structure protection is
        // active, blocking sheet-level structural changes.
        workbook.ProtectStructure;

}
