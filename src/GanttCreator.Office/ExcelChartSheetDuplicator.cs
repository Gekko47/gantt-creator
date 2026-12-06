using System.Runtime.InteropServices;
using GanttCreator.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

/// <summary>
/// Live <see cref="IChartSheetDuplicator"/> over the Excel application object (ADR-0078 D3, D5).
/// </summary>
/// <param name="application">
/// The Excel application object, or <see langword="null"/> when the host supplied none. A foreign
/// object fails the interface cast and the duplicate refuses before touching anything.
/// </param>
/// <param name="protectionGuard">
/// The shared read-only workbook-protection guard; defaults to a live guard over
/// <paramref name="application"/>.
/// </param>
/// <remarks>
/// <para>
/// <b>The measured sequence.</b> R11.3a recorded that <c>Worksheet.Copy</c> on a protected sheet
/// succeeds, that Excel renames the copied table to a bare-digit name foreign to the scheme, that
/// the sheet-scoped <c>PlotAnchor</c> travels, and that the copy carries no <c>ChartId</c>. The
/// live probe of 2026-11-29 refined one of those facts: the copy KEEPS the source's protection, and
/// a protected copy refuses <c>Shape.Left</c> on every copied shape ("The specified value is out of
/// range"), so the new chart's first refresh could not render and Duplicate ended in an error
/// dialog after a successful copy. The adapter therefore releases the copy's inherited protection,
/// renames the copy's table to the next free <c>tblGanttData_N</c>, writes a fresh <c>ChartId</c>,
/// and rolls the copy back on any failure after the copy.
/// </para>
/// <para>
/// <b>Guard first.</b> Creating a sheet is a workbook-structure mutation under ADR-0008 D4, so
/// <see cref="Duplicate"/> queries the shared guard before the first host access, which is what the
/// architecture test's ordering rule requires. The guard reads the active sheet; a protected one
/// refuses the duplicate rather than writing to a workbook the user has locked.
/// </para>
/// <para>
/// <b>COM ownership.</b> The application and workbook are Excel-owned roots and are never released.
/// The active sheet after a copy is also treated as a shared root (the same treatment the locator
/// gives it), so it is not released here. Every sheet, table collection, table and name collection
/// this adapter acquires is released through <see cref="ComProxyRelease.Release"/>.
/// </para>
/// <para>
/// The <c>internal virtual</c> accessors are the test seams for the COM indexers and the mutating
/// calls, per the adapter pattern: expression trees cannot contain indexed properties, and the
/// contract tests substitute them.
/// </para>
/// </remarks>
public class ExcelChartSheetDuplicator(
    object? application,
    IWorksheetProtectionGuard? protectionGuard = null) : IChartSheetDuplicator
{
    private readonly Excel.Application? _application = application as Excel.Application;

    private readonly IWorksheetProtectionGuard _guard =
        protectionGuard ?? new ExcelWorksheetProtectionGuard(application);

    /// <inheritdoc />
    public ChartDuplicateOutcome Duplicate(GanttChartRef source)
    {
        ArgumentNullException.ThrowIfNull(source);

        ProtectionGuardOutcome protection = _guard.Query();
        if (protection != ProtectionGuardOutcome.NotProtected)
        {
            return ChartDuplicateOutcome.Refused(ChartDuplicateRefusal.TargetProtected);
        }

        Excel.Application? app = _application;
        if (app is null)
        {
            return ChartDuplicateOutcome.Refused(ChartDuplicateRefusal.NoActiveWorkbook);
        }

        Excel.Workbook? workbook = GetActiveWorkbook(app);
        if (workbook is null)
        {
            return ChartDuplicateOutcome.Refused(ChartDuplicateRefusal.NoActiveWorkbook);
        }

        Excel.Worksheet? sourceSheet = FindSourceSheet(workbook, source);
        if (sourceSheet is null)
        {
            return ChartDuplicateOutcome.Refused(ChartDuplicateRefusal.SourceMissing);
        }

        string nextTableName;
        try
        {
            nextTableName = GanttChartContract.NextFreeTableName(ReadTableNames(workbook));
        }
        catch (InvalidOperationException)
        {
            // No free ordinal remains. No real workbook reaches this, and it must refuse rather
            // than wrap onto an existing chart's name.
            return ChartDuplicateOutcome.Refused(ChartDuplicateRefusal.TableRenameFailed);
        }

        try
        {
            try
            {
                CopySheet(sourceSheet);
            }
            catch (Exception exception) when (exception is COMException or InvalidOperationException)
            {
                return ChartDuplicateOutcome.Refused(ChartDuplicateRefusal.CopyFailed);
            }

            Excel.Worksheet? copy = GetActiveSheet(app);
            if (copy is null || ReferenceEquals(copy, sourceSheet))
            {
                return ChartDuplicateOutcome.Refused(ChartDuplicateRefusal.CopyFailed);
            }

            // Excel copies the sheet's protection WITH the sheet (live probe 2026-11-29: both
            // the source and the copy reported ProtectContents=True). A protected copy refuses
            // Shape.Left on every copied shape with "The specified value is out of range", so the
            // new chart's first refresh renders nothing and the command surfaces an error. The
            // source's protection is the add-in's own — the guard above admitted this write — so
            // the copy is released before the table rename and before the refresh.
            try
            {
                UnprotectCopy(copy);
            }
            catch (Exception exception) when (exception is COMException or InvalidOperationException)
            {
                RollBack(copy);
                return ChartDuplicateOutcome.Refused(ChartDuplicateRefusal.TargetProtected);
            }

            Excel.ListObject? table = FindCopyTable(copy);
            if (table is null)
            {
                RollBack(copy);
                return ChartDuplicateOutcome.Refused(ChartDuplicateRefusal.TableRenameFailed);
            }

            try
            {
                try
                {
                    SetTableName(table, nextTableName);
                }
                catch (Exception exception) when (exception is COMException or InvalidOperationException)
                {
                    RollBack(copy);
                    return ChartDuplicateOutcome.Refused(ChartDuplicateRefusal.TableRenameFailed);
                }

                GanttChartId id = GanttChartId.New();
                try
                {
                    AddSheetName(copy, GanttWorkbookContract.ChartIdDefinedName, StoredChartIdText(id));
                }
                catch (Exception exception) when (exception is COMException or InvalidOperationException)
                {
                    RollBack(copy);
                    return ChartDuplicateOutcome.Refused(ChartDuplicateRefusal.IdentityWriteFailed);
                }

                return ChartDuplicateOutcome.Ok(new GanttChartRef(id, GetSheetName(copy), nextTableName));
            }
            finally
            {
                ComProxyRelease.Release(table);
            }
        }
        finally
        {
            ComProxyRelease.Release(sourceSheet);
        }
    }

    /// <summary>
    /// The defined-name text that stores a chart identity, in the quoted form the locator reads.
    /// </summary>
    /// <param name="id">The new identity.</param>
    /// <returns>The <c>="…"</c> text.</returns>
    private static string StoredChartIdText(GanttChartId id) => "=\"" + id.Value + "\"";

    /// <summary>Finds the source chart's worksheet by its resolved sheet name.</summary>
    /// <param name="workbook">The active workbook.</param>
    /// <param name="source">The chart being copied.</param>
    /// <returns>The worksheet, or <see langword="null"/> when it is absent.</returns>
    private Excel.Worksheet? FindSourceSheet(Excel.Workbook workbook, GanttChartRef source)
    {
        Excel.Sheets? sheets = GetSheets(workbook);
        if (sheets is null)
        {
            return null;
        }

        int count = GetSheetCount(sheets);
        for (int index = 1; index <= count; index++)
        {
            object? sheet = GetSheetAt(sheets, index);
            if (sheet is Excel.Worksheet worksheet
                && string.Equals(GetSheetName(worksheet), source.SheetName, StringComparison.OrdinalIgnoreCase))
            {
                return worksheet;
            }

            ComProxyRelease.Release(sheet);
        }

        return null;
    }

    /// <summary>Reads every table name in the workbook, so the next free ordinal is known.</summary>
    /// <param name="workbook">The active workbook.</param>
    /// <returns>The table names, in workbook order.</returns>
    private List<string?> ReadTableNames(Excel.Workbook workbook)
    {
        List<string?> names = [];
        Excel.Sheets? sheets = GetSheets(workbook);
        if (sheets is null)
        {
            return names;
        }

        int sheetCount = GetSheetCount(sheets);
        for (int sheetIndex = 1; sheetIndex <= sheetCount; sheetIndex++)
        {
            object? sheet = GetSheetAt(sheets, sheetIndex);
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

    /// <summary>Finds the copied sheet's data table, which Excel renamed to a foreign name.</summary>
    /// <param name="copy">The copied worksheet.</param>
    /// <returns>The table, or <see langword="null"/> when the copy carries none.</returns>
    private Excel.ListObject? FindCopyTable(Excel.Worksheet copy)
    {
        Excel.ListObjects? tables = GetListObjects(copy);
        if (tables is null)
        {
            return null;
        }

        try
        {
            int count = GetTableCount(tables);
            for (int index = 1; index <= count; index++)
            {
                object? candidate = GetTableAt(tables, index);
                if (candidate is Excel.ListObject located)
                {
                    return located;
                }

                ComProxyRelease.Release(candidate);
            }

            return null;
        }
        finally
        {
            ComProxyRelease.Release(tables);
        }
    }

    /// <summary>
    /// Hides the copy and then deletes it, best effort.
    /// </summary>
    /// <param name="copy">The copied worksheet.</param>
    /// <remarks>
    /// The hidden step comes first because Excel refuses to delete a sheet while it is the active
    /// one on some hosts; hiding it hands the active position back before the delete. A rollback
    /// failure is swallowed: the caller has already produced a typed refusal, and the caller's next
    /// recovery pass reports the leftover sheet.
    /// </remarks>
    private void RollBack(Excel.Worksheet copy)
    {
#pragma warning disable CA1031
        try
        {
            HideThenDelete(copy);
        }
        catch
        {
        }
#pragma warning restore CA1031
    }

    // ---- Test seams (internal virtual, per the adapter pattern) ----

    /// <summary>Reads the active workbook. Test seam over <c>Application.ActiveWorkbook</c>.</summary>
    /// <param name="application">The application object.</param>
    /// <returns>The workbook, or <see langword="null"/>.</returns>
    internal virtual Excel.Workbook? GetActiveWorkbook(Excel.Application application) =>
        application.ActiveWorkbook;

    /// <summary>Reads a workbook's sheets. Test seam over <c>Workbook.Sheets</c>.</summary>
    /// <param name="workbook">The workbook.</param>
    /// <returns>The sheet collection, or <see langword="null"/>.</returns>
    internal virtual Excel.Sheets? GetSheets(Excel.Workbook workbook) => workbook.Sheets;

    /// <summary>Reads the sheet count. Test seam over <c>Sheets.Count</c>.</summary>
    /// <param name="sheets">The sheet collection.</param>
    /// <returns>The number of sheets.</returns>
    internal virtual int GetSheetCount(Excel.Sheets sheets) => sheets.Count;

    /// <summary>Reads one sheet by its 1-based index. Test seam over <c>Sheets.Item</c>.</summary>
    /// <param name="sheets">The sheet collection.</param>
    /// <param name="index">The 1-based sheet index.</param>
    /// <returns>The sheet, or <see langword="null"/> when the index does not resolve.</returns>
    internal virtual object? GetSheetAt(Excel.Sheets sheets, int index) => sheets[index];

    /// <summary>Reads one worksheet's table collection. Test seam over <c>Worksheet.ListObjects</c>.</summary>
    /// <param name="worksheet">The worksheet.</param>
    /// <returns>The collection, or <see langword="null"/>.</returns>
    internal virtual Excel.ListObjects? GetListObjects(Excel.Worksheet worksheet) => worksheet.ListObjects;

    /// <summary>Reads the table count. Test seam over <c>ListObjects.Count</c>.</summary>
    /// <param name="tables">The table collection.</param>
    /// <returns>The number of tables.</returns>
    internal virtual int GetTableCount(Excel.ListObjects tables) => tables.Count;

    /// <summary>Reads one table by its 1-based index. Test seam over <c>ListObjects.Item</c>.</summary>
    /// <param name="tables">The table collection.</param>
    /// <param name="index">The 1-based table index.</param>
    /// <returns>The table, or <see langword="null"/>.</returns>
    internal virtual object? GetTableAt(Excel.ListObjects tables, int index) => tables[index];

    /// <summary>Reads a table's name. Test seam over <c>ListObject.Name</c>.</summary>
    /// <param name="table">The table.</param>
    /// <returns>The name.</returns>
    internal virtual string GetTableName(Excel.ListObject table) => table.Name;

    /// <summary>Reads a worksheet's name. Test seam over <c>Worksheet.Name</c>.</summary>
    /// <param name="worksheet">The worksheet.</param>
    /// <returns>The name.</returns>
    internal virtual string GetSheetName(Excel.Worksheet worksheet) => worksheet.Name;

    /// <summary>Copies the source sheet after itself. Test seam over <c>Worksheet.Copy</c>.</summary>
    /// <param name="source">The sheet to copy.</param>
    internal virtual void CopySheet(Excel.Worksheet source) => source.Copy(Type.Missing, source);

    /// <summary>Releases the copy's inherited sheet protection.</summary>
    /// <param name="copy">The freshly copied worksheet.</param>
    /// <remarks>
    /// The add-in protects without a password, so the release supplies the one deterministic
    /// sentinel password every release path uses (<see cref="WorksheetProtectionReleaseSentinel"/>).
    /// A plain <c>Unprotect()</c> would make the host prompt on a user-protected source, while the
    /// attempt costs one comparison and refuses immediately when the user set a password; the
    /// duplicate is then refused rather than leaving a copy the refresh cannot render.
    /// </remarks>
    internal virtual void UnprotectCopy(Excel.Worksheet copy) =>
        copy.Unprotect(WorksheetProtectionReleaseSentinel.Value);

    /// <summary>Reads the active sheet after a copy. Test seam over <c>Application.ActiveSheet</c>.</summary>
    /// <param name="application">The application object.</param>
    /// <returns>The active worksheet, or <see langword="null"/>.</returns>
    internal virtual Excel.Worksheet? GetActiveSheet(Excel.Application application) =>
        application.ActiveSheet as Excel.Worksheet;

    /// <summary>Renames a table. Test seam over the <c>ListObject.Name</c> setter.</summary>
    /// <param name="table">The table.</param>
    /// <param name="nameText">The new name.</param>
    internal virtual void SetTableName(Excel.ListObject table, string nameText) => table.Name = nameText;

    /// <summary>Adds a sheet-scoped defined name. Test seam over <c>Worksheet.Names.Add</c>.</summary>
    /// <param name="worksheet">The worksheet.</param>
    /// <param name="nameText">The name.</param>
    /// <param name="refersTo">The stored text.</param>
    internal virtual void AddSheetName(Excel.Worksheet worksheet, string nameText, string refersTo) =>
        _ = worksheet.Names.Add(nameText, refersTo);

    /// <summary>Hides then deletes a sheet. Test seam over <c>Visible</c> and <c>Delete</c>.</summary>
    /// <param name="worksheet">The worksheet to remove.</param>
    internal virtual void HideThenDelete(Excel.Worksheet worksheet)
    {
        worksheet.Visible = Excel.XlSheetVisibility.xlSheetHidden;
        worksheet.Delete();
    }
}
