using System.Diagnostics;
using System.Globalization;
using GanttCreator.Core;
using Microsoft.Office.Interop.Excel;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

/// <summary>
/// Live <see cref="IWorkbookInitialiser"/> over the Excel application object
/// supplied by the host at add-in load.
/// </summary>
/// <param name="application">
/// The Excel application object (for example <c>ExcelDnaUtil.Application</c>), or
/// <see langword="null"/> when the host supplied none (unit tests, non-Excel
/// host). A foreign object fails the interface cast and degrades to the
/// no-active-workbook refusal with no mutation.
/// </param>
/// <param name="catalogueWriter">
/// The catalogue writer that materialises the <c>_GanttCreatorConfig</c>
/// tables (R2.7); a production default is created when <see langword="null"/>.
/// Tests pass a stub to isolate the sheet contract from the catalogue
/// contract.
/// </param>
/// <param name="protectionGuard">The shared read-only workbook-protection guard.</param>
/// <param name="typeOptionsMaterialiser">The TypeOptions name and validation materialiser.</param>
/// <param name="trace">
/// Optional technical-record sink. When supplied, one <c>gantt.initialise steps</c>
/// record splits the mutation sequence — header row, table, the 17-column presentation
/// pass, configuration sheet plus catalogue write, plot anchor, and the TypeOptions
/// validation — because "Initialise feels slow" cannot be answered by the refresh
/// timings, which begin only after all of this has run. Absent in tests, where the
/// timings are not a product behaviour.
/// </param>
/// <remarks>
/// <para>
/// COM ownership: the <c>Application</c>, <c>Workbook</c>, <c>Worksheet</c>,
/// <c>Range</c>, <c>ListObject</c>, and <c>Names</c> objects reached here are
/// Excel-owned shared roots. This adapter takes no ownership of them, never
/// calls <c>FinalReleaseComObject</c>, and force-releases nothing (the
/// ownership policy of <see cref="ExcelApplicationAdapter"/>). Every proxy is
/// held in a local and used without chained member expressions; sheets are
/// reached by index through <see cref="GetSheetAt"/> rather than a COM
/// enumerator.
/// </para>
/// <para>
/// Mutation order (work item R2.2 decision D4, extended by R2.7): all
/// read-only checks first, then rename, header row, table (with the R2.7
/// appearance settings), configuration sheet, catalogue tables, defined
/// name. A failure before the rename mutates nothing; a failure after it
/// leaves at most a renamed blank worksheet (cosmetic) and propagates to
/// the command boundary, which translates it to one safe message. The
/// catalogues live only on the configuration sheet, so the configuration
/// rollback removes them with the sheet; a typed catalogue refusal rolls
/// back every mutation above and returns the matching initialise refusal.
/// Every rollback is best-effort: a host refusal during a rollback is
/// caught there, so it neither masks the exception that triggered it --
/// the command boundary logs that original exception -- nor aborts the
/// remaining rollbacks that restore the user's sheet.
/// </para>
/// <para>
/// The three <c>internal virtual</c> accessors (<see cref="GetSheetAt"/>,
/// <see cref="GetTableAt"/>, <see cref="GetHeaderRange"/>) isolate the Excel
/// COM parameterised properties (indexers). Expression trees cannot contain
/// indexed properties (CS0855), so contract tests substitute these seams and
/// every other member through Moq; the real indexer behaviour is exercised by
/// the tagged live-Office integration test.
/// </para>
/// </remarks>
public partial class ExcelWorkbookInitialiser(
    object? application,
    IConfigCatalogueWriter? catalogueWriter = null,
    IWorksheetProtectionGuard? protectionGuard = null,
    ITypeOptionsMaterialiser? typeOptionsMaterialiser = null,
    Action<string>? trace = null) : IWorkbookInitialiser, ITableWalkSeams
{
    /// <summary>
    /// Optional technical-record sink. When supplied, one
    /// <c>gantt.initialise steps</c> record splits the mutation sequence, which is the
    /// half of "Initialise feels slow" the refresh timings cannot describe: the table,
    /// the 17-column presentation pass and the catalogue write all happen here.
    /// </summary>
    private readonly Action<string>? _trace = trace;

    private static double Ms(long ticks) => ticks * 1000d / Stopwatch.Frequency;

    /// <summary>The four border indices that form a table's outside edge.</summary>
    private static readonly XlBordersIndex[] _outsideBorderEdges =
    [
        XlBordersIndex.xlEdgeTop,
        XlBordersIndex.xlEdgeBottom,
        XlBordersIndex.xlEdgeLeft,
        XlBordersIndex.xlEdgeRight,
    ];

    private readonly Application? _application = application as Application;
    private readonly IWorksheetProtectionGuard _protectionGuard =
        protectionGuard ?? new ExcelWorksheetProtectionGuard(application);

    private readonly IConfigCatalogueWriter _catalogueWriter =
        catalogueWriter ?? new ExcelConfigCatalogueWriter(application);

    private readonly ITypeOptionsMaterialiser _typeOptionsMaterialiser =
        typeOptionsMaterialiser ?? new ExcelTypeOptionsMaterialiser(application);

    /// <inheritdoc />
    public WorkbookInitialiseOutcome Initialise()
    {
        Application? application = _application;
        if (application is null)
        {
            return WorkbookInitialiseOutcome.Refused(InitialiseRefusalReason.NoActiveWorkbook);
        }

        // ADR-0008 D4: the shared protection guard is the first read-only check
        // for every mutating adapter. The target-specific checks below remain
        // authoritative for the sheet this command actually writes.
        ProtectionGuardOutcome protection = _protectionGuard.Query();
        if (protection != ProtectionGuardOutcome.NotProtected)
        {
            return WorkbookInitialiseOutcome.Refused(
                protection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? InitialiseRefusalReason.NoActiveWorkbook
                    : InitialiseRefusalReason.TargetProtected);
        }

        // Resolve the actual mutation target before the authoritative protection
        // check. The active-sheet query remains the early host/workbook preflight.
        // One proxy per local: no chained `app.ActiveWorkbook.Worksheets[…]`
        // member expressions (docs/02-ARCHITECTURE.md COM ownership).
        Workbook? workbook = application.ActiveWorkbook;
        if (workbook is null)
        {
            return WorkbookInitialiseOutcome.Refused(InitialiseRefusalReason.NoActiveWorkbook);
        }

        Sheets sheets = workbook.Sheets;

        // Read-only check 1: the workbook must not already carry the
        // configuration sheet — creating a second helper sheet is a product
        // invariant violation, so this check runs before any mutation.
        if (NameTakenByOtherSheet(sheets, GanttWorkbookContract.ConfigSheetName, excludeSheetName: null))
        {
            return WorkbookInitialiseOutcome.Refused(InitialiseRefusalReason.ConfigSheetExists);
        }

        // Read-only check 2: scan every worksheet for a table named
        // GanttTableSchema.TableName before any sheets or headers are created.
        // This catches the table on any worksheet, not only the active one.
        if (AnyWorksheetContainsTable(sheets))
        {
            return WorkbookInitialiseOutcome.Refused(InitialiseRefusalReason.TableExists);
        }

        // Read-only check 3: select the target. The active worksheet is
        // adopted only when it is pristine; a chart sheet or any cell/non-cell
        // user state causes a fresh sheet to be created. A chart sheet is not
        // an Excel.Worksheet, so the cast selects the create path for it.
        Worksheet? activeWorksheet = workbook.ActiveSheet as Worksheet;
        bool adopt = activeWorksheet is not null
            && IsPristy(activeWorksheet, workbook, application);

        // Read-only check 3: resolve the label against every other sheet
        // (OrdinalIgnoreCase, matching Excel's own case-insensitive sheet-name
        // uniqueness) before any mutation. On the adopt path the target's own
        // current name is excluded — it is about to be renamed.
        string label = ResolveAvailableLabel(sheets, adopt ? activeWorksheet!.Name : null);

        // Read-only check 4: verify worksheet and workbook-structure
        // protection before any mutation. On the create path, both the
        // worksheet-level protection (which would block headerRange.Value2
        // writes) and the workbook-structure protection (which would block
        // sheet creation or rename) are checked here on the active worksheet
        // so the create path does not add a sheet before validation.
        if (!adopt && activeWorksheet is not null)
        {
            if (IsWorkbookStructureProtected(workbook))
            {
                return WorkbookInitialiseOutcome.Refused(InitialiseRefusalReason.TargetProtected);
            }
        }
        else if (adopt)
        {
            // The adopt path writes directly onto the active worksheet, so its
            // protection is authoritative for the later headerRange.Value2
            // write.
            if (IsWorksheetProtected(activeWorksheet!))
            {
                return WorkbookInitialiseOutcome.Refused(InitialiseRefusalReason.TargetProtected);
            }
        }

        Worksheet target = adopt ? activeWorksheet! : CreateTargetSheet(sheets, activeWorksheet);
        ProtectionGuardOutcome targetProtection = _protectionGuard.QueryTarget(target);
        if (targetProtection != ProtectionGuardOutcome.NotProtected)
        {
            if (!adopt)
            {
                RollBackCreatedSheet(target);
            }

            return WorkbookInitialiseOutcome.Refused(
                targetProtection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? InitialiseRefusalReason.NoActiveWorkbook
                    : InitialiseRefusalReason.TargetProtected);
        }

        try
        {
            if (!string.Equals(target.Name, label, StringComparison.OrdinalIgnoreCase))
            {
                target.Name = label;
            }
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            // Expected user situation: the target (or the workbook
            // structure) is protected, so the rename — the first mutation —
            // cannot proceed. Nothing else has been written yet.
            return WorkbookInitialiseOutcome.Refused(InitialiseRefusalReason.TargetProtected);
        }

        // Post-creation protection re-check: if a sheet was created on the
        // create path, validate that the new worksheet and workbook structure
        // still permit writes before attempting headerRange.Value2. If
        // protection would block later writes, roll back the sheet creation.
        if (!adopt)
        {
            if (IsWorksheetProtected(target) || IsWorkbookStructureProtected(workbook))
            {
                // Roll back the sheet creation: delete the sheet we just
                // added, then refuse. Nothing else has been written yet.
                RollBackCreatedSheet(target);
                return WorkbookInitialiseOutcome.Refused(InitialiseRefusalReason.TargetProtected);
            }
        }

        bool wroteHeader = false;
        bool createdTable = false;
        ListObject? createdDataTable = null;
        bool createdConfigSheet = false;
        bool wrotePlotAnchor = false;

        long stepStart = _trace is null ? 0L : Stopwatch.GetTimestamp();
        long headerTicks = 0;
        long tableTicks = 0;
        long columnsTicks = 0;
        long configTicks = 0;
        long anchorTicks = 0;
        long typeTicks = 0;

        try
        {
            // The engine columns are hidden BEFORE their names are written, so the header
            // row never paints a schema name at a visible width before the presentation
            // pass hides it (live report 2026-11-15: "i briefly see all the table headings
            // before they are hidden").
            HideSchemaHiddenColumns(target);
            WriteHeaderRow(target);
            wroteHeader = true;
            if (_trace is not null)
            {
                long now = Stopwatch.GetTimestamp();
                headerTicks = now - stepStart;
                stepStart = now;
            }

            // The table is split into "add" and "present" so `createdTable` can be set
            // BETWEEN them. Everything after `ListObjects.Add` can throw -- the host
            // refuses a rename or a presentation write on a locked or otherwise hostile
            // target -- and each of those throws while `createdTable` was still false,
            // so the catch block rolled back only the header row and left a real
            // `tblGanttData` on the sheet behind a refusal that promised no mutation.
            // Recording the creation immediately after the Add makes every one of those
            // paths roll the table back too.
            //
            // The reference itself is recorded as well, because a table whose rename
            // never landed is not findable by name and the rollback must still remove
            // it -- see RollBackDataTable.
            createdDataTable = AddDataTable(target);
            createdTable = true;
            PresentDataTable(createdDataTable);
            if (_trace is not null)
            {
                long now = Stopwatch.GetTimestamp();
                tableTicks = now - stepStart;
                stepStart = now;
            }

            ApplyColumnPresentation(createdDataTable);
            ApplyLeadingGutterWidth(createdDataTable);
            if (_trace is not null)
            {
                long now = Stopwatch.GetTimestamp();
                columnsTicks = now - stepStart;
                stepStart = now;
            }

            CreateConfigurationSheet(sheets, target);
            createdConfigSheet = true;
            ConfigWriteOutcome catalogueOutcome = _catalogueWriter.Write();
            if (_trace is not null)
            {
                long now = Stopwatch.GetTimestamp();
                configTicks = now - stepStart;
                stepStart = now;
            }
            if (!catalogueOutcome.Succeeded)
            {
                RollBackForCatalogueRefusal(
                    target,
                    sheets,
                    catalogueOutcome,
                    wroteHeader,
                    createdTable,
                    createdConfigSheet,
                    createdDataTable);

                // Map each reason explicitly. A catch-all "everything else is
                // TargetProtected" would tell the user their sheet is protected
                // when the actual cause was a missing config sheet, an
                // unpreservable catalogue, or a host write failure.
                InitialiseRefusalReason reason = catalogueOutcome.Refusal switch
                {
                    ConfigWriteRefusalReason.NoActiveWorkbook => InitialiseRefusalReason.NoActiveWorkbook,
                    ConfigWriteRefusalReason.TargetProtected => InitialiseRefusalReason.TargetProtected,
                    ConfigWriteRefusalReason.ConfigSheetMissing => InitialiseRefusalReason.ConfigSheetExists,
                    ConfigWriteRefusalReason.CataloguePreservationInvalid => InitialiseRefusalReason.CatalogueDrift,
                    ConfigWriteRefusalReason.HostRejected or null => InitialiseRefusalReason.CatalogueWriteFailed,
                    ConfigWriteRefusalReason.ThemeValidationFailed => InitialiseRefusalReason.CatalogueWriteFailed,
                    ConfigWriteRefusalReason.DefaultChartUsesGlobals => InitialiseRefusalReason.CatalogueWriteFailed,
                    _ => InitialiseRefusalReason.CatalogueWriteFailed,
                };
                return WorkbookInitialiseOutcome.Refused(reason);
            }

            WritePlotAnchorName(target);
            wrotePlotAnchor = true;
            if (_trace is not null)
            {
                long now = Stopwatch.GetTimestamp();
                anchorTicks = now - stepStart;
                stepStart = now;
            }

            TypeOptionsMaterialiseOutcome typeOptionsOutcome = _typeOptionsMaterialiser.Materialise();
            if (_trace is not null)
            {
                typeTicks = Stopwatch.GetTimestamp() - stepStart;
            }
            if (!typeOptionsOutcome.Succeeded)
            {
                RollBackPlotAnchorName(target);
                RollBackConfigurationSheet(sheets);
                RollBackDataTable(target, createdDataTable);
                RollBackHeaderRow(target);
                return typeOptionsOutcome.Refusal == TypeOptionsRefusalReason.NoActiveWorkbook
                    ? WorkbookInitialiseOutcome.Refused(InitialiseRefusalReason.NoActiveWorkbook)
                    : typeOptionsOutcome.Refusal == TypeOptionsRefusalReason.TargetProtected
                        ? WorkbookInitialiseOutcome.Refused(InitialiseRefusalReason.TargetProtected)
                        : WorkbookInitialiseOutcome.Refused(InitialiseRefusalReason.CatalogueDrift);
            }
        }
        catch
        {
            if (wrotePlotAnchor)
            {
                RollBackPlotAnchorName(target);
            }

            if (createdConfigSheet)
            {
                RollBackConfigurationSheet(sheets);
            }

            if (createdTable)
            {
                RollBackDataTable(target, createdDataTable);
            }

            if (wroteHeader)
            {
                RollBackHeaderRow(target);
            }

            throw;
        }

        // Last, and outside the try: the sheet is complete, so the window's own gridlines
        // come off only once there is a chart for them to be under, and a refused
        // Initialise leaves the user's view exactly as it was.
        HideGridlines(application);

        _trace?.Invoke(string.Create(
            CultureInfo.InvariantCulture,
            $"gantt.initialise steps header={Ms(headerTicks):F1} table={Ms(tableTicks):F1}"
            + $" columns={Ms(columnsTicks):F1} config={Ms(configTicks):F1}"
            + $" anchor={Ms(anchorTicks):F1} types={Ms(typeTicks):F1}"));

        return adopt
            ? WorkbookInitialiseOutcome.Adopted(label)
            : WorkbookInitialiseOutcome.CreatedNew(label);
    }

    /// <summary>
    /// Returns the sheet at the one-based index. Test seam over the COM
    /// parameterised <c>Sheets.Item</c> property (see the type remarks).
    /// </summary>
    /// <param name="sheets">The workbook's sheets.</param>
    /// <param name="index">The one-based sheet index.</param>
    /// <returns>The worksheet at the index.</returns>
    internal virtual object GetSheetAt(Sheets sheets, int index)
        => sheets[index];

    /// <summary>
    /// Returns the used-range address. This indexed COM property cannot be
    /// used from a Moq expression tree, so contract tests substitute this
    /// seam and live Office proves the real call.
    /// </summary>
    /// <param name="usedRange">The used range to inspect.</param>
    /// <returns>The Excel A1-style address.</returns>
    internal virtual string GetUsedRangeAddress(Excel.Range usedRange) => usedRange.Address;

    /// <summary>
    /// Returns the number of pivot tables on the worksheet. This indexed COM
    /// method cannot be used from a Moq expression tree, so contract tests
    /// substitute this seam and live Office proves the real call.
    /// </summary>
    /// <param name="worksheet">The worksheet to inspect.</param>
    /// <returns>The pivot-table count.</returns>
    internal virtual int GetPivotTableCount(Worksheet worksheet) => worksheet.PivotTables().Count;

    /// <summary>
    /// Returns the list object at the one-based index. Test seam over the COM
    /// parameterised <c>ListObjects.Item</c> property (see the type remarks).
    /// </summary>
    /// <param name="listObjects">The worksheet's list objects.</param>
    /// <param name="index">The one-based table index.</param>
    /// <returns>The list object at the index.</returns>
    internal virtual ListObject GetTableAt(ListObjects listObjects, int index)
        => listObjects[index];

    /// <summary>
    /// Returns the header row range over the requested column count. Test seam
    /// over the COM parameterised <c>Range.Item</c> and <c>Range.Resize</c>
    /// properties (see the type remarks).
    /// </summary>
    /// <param name="target">The Gantt worksheet.</param>
    /// <param name="columnCount">The header column count.</param>
    /// <returns>The one-row range spanning the header columns.</returns>
    internal virtual Excel.Range GetHeaderRange(Worksheet target, int columnCount)
        => target.Cells[GanttSheetLayout.HeaderRowIndex, GanttSheetLayout.TableOriginColumnIndex]
            .Resize[1, columnCount];

    /// <summary>Returns the leading gutter column. Test seam over the <c>Columns</c> indexer.</summary>
    /// <param name="worksheet">The Gantt worksheet.</param>
    /// <returns>The whole-column range, or <see langword="null"/> when the host reports none.</returns>
    internal virtual Excel.Range? GetColumnRange(Worksheet worksheet)
    {
        ArgumentNullException.ThrowIfNull(worksheet);

        return worksheet.Columns[GanttSheetLayout.LeadingGutterColumnIndex];
    }

    /// <summary>Reads a column's width in Excel's character unit. Test seam over <c>ColumnWidth</c>.</summary>
    /// <param name="column">The whole-column range.</param>
    /// <returns>The width in characters, or <see langword="null"/> when the host reports none.</returns>
    internal virtual double? ReadColumnWidthCharacters(Excel.Range column)
    {
        ArgumentNullException.ThrowIfNull(column);

        return column.ColumnWidth is double width ? width : null;
    }

    /// <summary>Reads a column's measured width in points. Test seam over <c>Width</c>.</summary>
    /// <param name="column">The whole-column range.</param>
    /// <returns>The width in points, or <see langword="null"/> when the host reports none.</returns>
    internal virtual double? ReadColumnWidthPoints(Excel.Range column)
    {
        ArgumentNullException.ThrowIfNull(column);

        return column.Width is double width ? width : null;
    }

    /// <summary>Writes a column's width in Excel's character unit. Test seam over <c>ColumnWidth</c>.</summary>
    /// <param name="column">The whole-column range.</param>
    /// <param name="width">The width in characters.</param>
    internal virtual void SetColumnWidthCharacters(Excel.Range column, double width)
    {
        ArgumentNullException.ThrowIfNull(column);

        column.ColumnWidth = width;
    }

    /// <summary>
    /// Returns one whole worksheet column by its one-based index. Test seam over the
    /// <c>Columns</c> indexer, which the pre-header engine-column pass addresses before
    /// the table exists.
    /// </summary>
    /// <param name="worksheet">The Gantt worksheet.</param>
    /// <param name="columnIndex">The one-based worksheet column.</param>
    /// <returns>The whole-column range, or <see langword="null"/> when the host reports none.</returns>
    internal virtual Excel.Range? GetWorksheetColumn(Worksheet worksheet, int columnIndex)
    {
        ArgumentNullException.ThrowIfNull(worksheet);

        return worksheet.Columns[columnIndex];
    }

    /// <summary>
    /// Reads a whole column's <c>Hidden</c> flag as a real boolean.
    /// </summary>
    /// <param name="column">The whole-column range.</param>
    /// <returns>Whether the host reports the column hidden; a non-boolean reads as visible.</returns>
    /// <remarks>
    /// <c>Range.Hidden</c> is declared <see langword="object"/> in this interop assembly
    /// (probed), so it is unwrapped rather than compared boxed. A host that reports
    /// something other than a flag is treated as "not hidden", which makes the caller
    /// write the state the schema wants instead of assuming it is already there.
    /// </remarks>
    private static bool ReadColumnHidden(Excel.Range column) => column.Hidden is bool hidden && hidden;

    /// <summary>
    /// Returns the application's active window. Test seam over
    /// <c>Application.ActiveWindow</c>, because the gridline switch is a window setting.
    /// </summary>
    /// <param name="application">The running Excel application.</param>
    /// <returns>The active window, or <see langword="null"/> when the host reports none.</returns>
    internal virtual Window? GetActiveWindow(Application application)
    {
        ArgumentNullException.ThrowIfNull(application);

        return application.ActiveWindow;
    }

    /// <summary>
    /// Returns the table's list-column collection. Test seam over the COM
    /// parameterised <c>ListObject.ListColumns</c> collection, so contract tests
    /// can supply columns without a host.
    /// </summary>
    /// <param name="table">The created data table.</param>
    /// <returns>The table's list columns.</returns>
    internal virtual ListColumns GetTableColumns(ListObject table) => table.ListColumns;

    /// <summary>
    /// Returns the list column at the one-based index. Test seam over the COM
    /// parameterised <c>ListColumns.Item</c> property (see the type remarks).
    /// </summary>
    /// <param name="columns">The table's list columns.</param>
    /// <param name="index">The one-based column index.</param>
    /// <returns>The list column at the index.</returns>
    internal virtual ListColumn GetColumnAt(ListColumns columns, int index)
        => columns[index];

    /// <summary>
    /// Returns the whole worksheet column behind a range. Test seam over the
    /// COM parameterised <c>Range.EntireColumn</c> property, which is where the
    /// per-column hidden state actually lives.
    /// </summary>
    /// <param name="range">The column's range.</param>
    /// <returns>The entire worksheet column.</returns>
    internal virtual Excel.Range GetEntireColumn(Excel.Range range) => range.EntireColumn;

    /// <summary>
    /// Reads <c>Range.NumberFormat</c>, which is <see cref="object"/>-typed in this PIA.
    /// </summary>
    /// <param name="range">The range to read.</param>
    /// <returns>The format code, or <see langword="null"/> when the host did not report one.</returns>
    /// <remarks>
    /// A range whose cells carry different formats reports no single code, so null is
    /// the honest answer and the caller writes rather than assuming the format matches.
    /// </remarks>
    internal virtual string? ReadNumberFormat(Excel.Range range) =>
        range.NumberFormat is string format ? format : null;

    /// <summary>Writes a format code onto a range.</summary>
    /// <param name="range">The range to format.</param>
    /// <param name="pattern">The host format code.</param>
    internal virtual void SetNumberFormat(Excel.Range range, string pattern) =>
        range.NumberFormat = pattern;
}
