using GanttCreator.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

/// <summary>
/// Live recovery adapter for the visible <c>tblGanttData</c> table.
/// </summary>
/// <remarks>
/// <para>
/// The adapter is split into a read-only <see cref="Inspect"/> and a mutating
/// <see cref="Recover"/>. The inspection carries the pure Core plans, so the
/// command can confirm before any host write. Recovery only fills blank header
/// cells, creates a missing table over the contract header row, or applies a
/// provable column repair; anything ambiguous refuses with no mutation.
/// </para>
/// <para>
/// COM ownership follows the repository rule: every proxy is held in a local
/// and used without chained member expressions. The parameterised COM
/// properties are exposed as <c>internal virtual</c> seams for contract tests.
/// </para>
/// </remarks>
public partial class ExcelWorkbookRecovery(
    object? application,
    IGanttTableReader? tableReader = null,
    IWorksheetProtectionGuard? protectionGuard = null,
    IApplicationStateScope? stateScope = null,
    IConfigCatalogueWriter? catalogueWriter = null,
    Action<string>? trace = null,
    ExcelConfigSheetInspector? configSheetInspector = null,
    IConfigCatalogueReader? catalogueReader = null,
    IColumnVisibilityPort? columnVisibilityPort = null,
    IGanttChartLocator? chartLocator = null,
    GanttChartRef? chart = null) : IWorkbookRecovery, ITableWalkSeams
{
    private readonly Excel.Application? _application = application as Excel.Application;
    private readonly IGanttTableReader _tableReader = tableReader ?? new ExcelGanttTableReader(application);

    /// <summary>
    /// The chart the user is repairing, or <see langword="null"/> for the historical first-match walk.
    /// </summary>
    /// <remarks>
    /// A repair started from a chart sheet repairs THAT chart's sheet and nothing else (owner report
    /// 2026-11-30). The command refuses when no chart is active, so production always supplies one;
    /// the null path exists for the contract harness and for a caller that owns its own targeting.
    /// </remarks>
    private readonly GanttChartRef? _chart = chart;
    private readonly IWorksheetProtectionGuard _protectionGuard =
        protectionGuard ?? new ExcelWorksheetProtectionGuard(application);
    private readonly IApplicationStateScope? _stateScope = stateScope;
    private readonly IConfigCatalogueWriter _catalogueWriter =
        catalogueWriter ?? new ExcelConfigCatalogueWriter(application);
    private readonly Action<string>? _trace = trace;
    private readonly ExcelConfigSheetInspector _configSheets =
        configSheetInspector ?? new ExcelConfigSheetInspector();

    /// <summary>The four border indices that form a table's outside edge.</summary>
    private static readonly Excel.XlBordersIndex[] _outsideBorderEdges =
    [
        Excel.XlBordersIndex.xlEdgeTop,
        Excel.XlBordersIndex.xlEdgeBottom,
        Excel.XlBordersIndex.xlEdgeLeft,
        Excel.XlBordersIndex.xlEdgeRight,
    ];

    /// <summary>
    /// Reads the persisted settings, so a repair can re-apply the user's column
    /// visibility after recreating a sheet (R5.18h).
    /// </summary>
    private readonly IConfigCatalogueReader _catalogueReader =
        catalogueReader ?? new ExcelConfigCatalogueReader(application);

    /// <summary>Applies the stored column visibility to the live table (R5.18h).</summary>
    private readonly IColumnVisibilityPort _columnVisibilityPort =
        columnVisibilityPort ?? new ExcelColumnVisibilityPort(application);

    /// <summary>
    /// Resolves the chart the user is looking at, so recovery targets that chart (ADR-0078 D11).
    /// </summary>
    private readonly IGanttChartLocator _chartLocator = chartLocator ?? new ExcelGanttChartLocator(application);

    /// <inheritdoc />
    public WorkbookRecoveryInspection Inspect()
    {
        Excel.Application? application = _application;
        Excel.Workbook? workbook = application?.ActiveWorkbook;
        if (application is null || workbook is null)
        {
            return Refused(WorkbookRecoveryRefusalReason.NoActiveWorkbook);
        }

        Excel.Sheets sheets = workbook.Sheets;
        ConfigSheetLocation configSheet = _configSheets.Locate(sheets);
        if (RefusalForConfigState(configSheet.State) is { } configRefusal)
        {
            return Refused(configRefusal);
        }

        bool configurationNeedsRename = configSheet.NeedsRename;
        bool configurationMissing = configSheet.State == ConfigSheetState.Missing;
        bool configurationPresent =
            configSheet.State is ConfigSheetState.Present or ConfigSheetState.Renamed;

        GanttTableReadOutcome read = ReadTable();
        if (read.Succeeded)
        {
            if (read.ConfigurationPresent && !configurationNeedsRename)
            {
                return new WorkbookRecoveryInspection(
                    TableReadable: true,
                    TablePresent: true,
                    ConfigurationPresent: true,
                    NeedsRecovery: false,
                    TargetSheetName: null,
                    BodyRowCount: 0,
                    HeaderPlan: null,
                    StructurePlan: null,
                    RequiresConfirmation: false,
                    ConfirmationMessage: null,
                    Refusal: null);
            }

            string? tableSheet = null;
            if (TryFindTable(sheets, out Excel.Worksheet? gantt, out _) && gantt is not null)
            {
                tableSheet = GetSheetName(gantt);
            }

            return new WorkbookRecoveryInspection(
                TableReadable: true,
                TablePresent: true,
                configurationPresent,
                NeedsRecovery: true,
                TargetSheetName: tableSheet,
                BodyRowCount: 0,
                HeaderPlan: null,
                StructurePlan: null,
                RequiresConfirmation: false,
                ConfirmationMessage: null,
                Refusal: null)
            {
                NeedsConfigurationRecovery = configurationMissing,
                NeedsConfigurationRename = configurationNeedsRename,
            };
        }

        return read.Refusal switch
        {
            GanttTableReadRefusalReason.NoActiveWorkbook =>
                Refused(WorkbookRecoveryRefusalReason.NoActiveWorkbook),
            GanttTableReadRefusalReason.DateSystemUnsupported =>
                Refused(WorkbookRecoveryRefusalReason.DateSystemUnsupported),
            GanttTableReadRefusalReason.TableUnreadable =>
                InspectStructureRepair(
                    sheets,
                    configurationPresent,
                    configurationMissing,
                    configurationNeedsRename),
            GanttTableReadRefusalReason.TableMissing =>
                InspectRebuild(
                    sheets,
                    configurationPresent,
                    configurationMissing,
                    configurationNeedsRename),
            null => InspectRebuild(
                sheets,
                configurationPresent,
                configurationMissing,
                configurationNeedsRename),
            _ => InspectRebuild(
                sheets,
                configurationPresent,
                configurationMissing,
                configurationNeedsRename),
        };
    }

    /// <inheritdoc />
    public WorkbookRecoveryOutcome Recover(WorkbookRecoveryInspection inspection, bool confirmed)
    {
        ArgumentNullException.ThrowIfNull(inspection);

        ProtectionGuardOutcome protection = _protectionGuard.Query();
        if (protection != ProtectionGuardOutcome.NotProtected)
        {
            return WorkbookRecoveryOutcome.Refused(
                protection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? WorkbookRecoveryRefusalReason.NoActiveWorkbook
                    : WorkbookRecoveryRefusalReason.TargetProtected);
        }

        if (inspection.Refusal is { } refusal)
        {
            return WorkbookRecoveryOutcome.Refused(refusal);
        }

        if (!inspection.NeedsRecovery)
        {
            return WorkbookRecoveryOutcome.NoChange();
        }

        if (inspection.RequiresConfirmation && !confirmed)
        {
            return WorkbookRecoveryOutcome.Refused(WorkbookRecoveryRefusalReason.ConfirmationDeclined);
        }

        using IApplicationStateScope scope = _stateScope ?? NullApplicationStateScope.Instance;
        scope.SuppressScreenUpdating();
        scope.SuppressEvents();
        scope.SuppressAlerts();
        scope.CaptureSelection();

        bool configurationCreated = false;
        bool configurationRenamed = false;
        if (inspection.NeedsConfigurationRename || inspection.NeedsConfigurationRecovery)
        {
            WorkbookRecoveryRefusalReason? configRefusal = inspection.NeedsConfigurationRename
                ? RenameConfigurationSheet()
                : CreateConfigurationSheet(inspection);
            if (configRefusal is not null)
            {
                return WorkbookRecoveryOutcome.Refused(configRefusal.Value);
            }

            configurationCreated = inspection.NeedsConfigurationRecovery;
            configurationRenamed = inspection.NeedsConfigurationRename;
        }

        if (inspection.NeedsGanttSheet)
        {
            return ApplyCreateGanttSheet() with
            {
                ConfigurationCreated = configurationCreated,
                ConfigurationRenamed = configurationRenamed,
            };
        }

        if (inspection.NeedsTableRename)
        {
            return ApplyTableRename(inspection) with
            {
                ConfigurationCreated = configurationCreated,
                ConfigurationRenamed = configurationRenamed,
            };
        }

        if (inspection.TableReadable && inspection.StructurePlan is null)
        {
            return new WorkbookRecoveryOutcome(
                Changed: true,
                TableRebuilt: false,
                TableStructureRepaired: false,
                AdoptedRowCount: 0,
                Refusal: null)
            {
                ConfigurationCreated = configurationCreated,
                ConfigurationRenamed = configurationRenamed,
            };
        }

        WorkbookRecoveryOutcome outcome = inspection.StructurePlan is { } structure
            ? ApplyStructureRepair(structure)
            : ApplyRebuild(inspection);
        if (outcome.Refusal is not null && configurationCreated)
        {
            DeleteCreatedConfigurationSheet();
        }

        return outcome with
        {
            ConfigurationCreated = configurationCreated,
            ConfigurationRenamed = configurationRenamed,
        };
    }

    private Excel.Worksheet? FindConfigurationSheet(Excel.Sheets sheets)
    {
        int count = GetSheetCount(sheets);
        for (int index = 1; index <= count; index++)
        {
            if (GetSheetAt(sheets, index) is Excel.Worksheet worksheet
                && GanttWorkbookContract.IsConfigSheetName(GetSheetName(worksheet)))
            {
                return worksheet;
            }
        }

        return null;
    }

    /// <summary>
    /// The workbook's chart sheets: by the standard label OR by a sheet-scoped chart identity
    /// (ADR-0078 D11, "labelled becomes label-or-<c>ChartId</c>").
    /// </summary>
    /// <param name="sheets">The workbook's sheets.</param>
    /// <returns>The chart sheets, in workbook order.</returns>
    /// <remarks>
    /// The identity half is what makes a renamed chart sheet recoverable without teaching the user a
    /// label rule the add-in itself no longer relies on. The configuration sheet never carries this
    /// name, so it cannot be mistaken for a chart here.
    /// </remarks>
    private List<Excel.Worksheet> FindChartSheets(Excel.Sheets sheets)
    {
        List<Excel.Worksheet> charts = [];
        int count = GetSheetCount(sheets);
        for (int index = 1; index <= count; index++)
        {
            if (GetSheetAt(sheets, index) is not Excel.Worksheet worksheet)
            {
                continue;
            }

            if (GanttWorkbookContract.IsGanttSheetLabel(GetSheetName(worksheet)) || HasChartIdentity(worksheet))
            {
                charts.Add(worksheet);
            }
        }

        return charts;
    }

    private Excel.ListObject? GetSingleTable(Excel.Worksheet worksheet)
    {
        Excel.ListObjects objects = worksheet.ListObjects;
        return GetTableCount(objects) == 1 ? GetTableAt(objects, 1) : null;
    }

    /// <summary>Returns a worksheet column by index. Test seam over the <c>Columns</c> indexer.</summary>
    /// <param name="worksheet">The Gantt worksheet.</param>
    /// <param name="columnIndex">The one-based column index.</param>
    /// <returns>The whole-column range, or <see langword="null"/> when the host reports none.</returns>
    internal virtual Excel.Range? FindColumnByIndex(Excel.Worksheet worksheet, int columnIndex)
    {
        ArgumentNullException.ThrowIfNull(worksheet);

        return worksheet.Columns[columnIndex];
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

    internal virtual int GetSheetCount(Excel.Sheets sheets) => sheets.Count;

    internal virtual object GetSheetAt(Excel.Sheets sheets, int index) => sheets[index];

    internal virtual string GetSheetName(Excel.Worksheet worksheet) => worksheet.Name;

    internal virtual int GetNameCount(Excel.Names names) => names.Count;

    internal virtual Excel.Name GetNameAt(Excel.Names names, int index) => names.Item(index);

    internal virtual string GetNameText(Excel.Name name) => name.Name;

    internal virtual int GetTableCount(Excel.ListObjects objects) => objects.Count;

    internal virtual Excel.ListObject GetTableAt(Excel.ListObjects objects, int index) => objects[index];

    internal virtual string GetTableName(Excel.ListObject table) => table.Name;

    internal virtual void SetTableName(Excel.ListObject table, string name) => table.Name = name;

    internal virtual void SetShowAutoFilter(Excel.ListObject table, bool value) => table.ShowAutoFilter = value;

    /// <summary>Reads the table's own Excel table-style name.</summary>
    /// <param name="table">The table to read.</param>
    /// <returns>The style's name, or <see langword="null"/> when the host reports none.</returns>
    /// <remarks>
    /// <c>ListObject.TableStyle</c> is <c>object</c>-typed and reports either a
    /// <c>TableStyle</c> proxy or the name it was assigned by. The proxy's <c>Name</c> is
    /// read through a local rather than chained, per the COM ownership rule.
    /// </remarks>
    internal virtual string? ReadTableStyleName(Excel.ListObject table)
    {
        object style = table.TableStyle;
        return style switch
        {
            Excel.TableStyle named => named.Name,
            string text => text,
            _ => null,
        };
    }

    /// <summary>Assigns a built-in table style by name.</summary>
    /// <param name="table">The table to style.</param>
    /// <param name="styleName">The built-in style's name.</param>
    internal virtual void SetTableStyle(Excel.ListObject table, string styleName) =>
        table.TableStyle = styleName;

    internal virtual void SetShowTableStyleRowStripes(Excel.ListObject table, bool value) =>
        table.ShowTableStyleRowStripes = value;

    internal virtual void SetShowTableStyleColumnStripes(Excel.ListObject table, bool value) =>
        table.ShowTableStyleColumnStripes = value;

    internal virtual Excel.ListColumns GetTableColumns(Excel.ListObject table) => table.ListColumns;

    internal virtual int GetColumnCount(Excel.ListColumns columns) => columns.Count;

    internal virtual Excel.ListColumn GetColumnAt(Excel.ListColumns columns, int index) => columns[index];

    internal virtual Excel.ListColumn AddColumnAt(Excel.ListColumns columns, int position) =>
        columns.Add(position);

    internal virtual string GetColumnName(Excel.ListColumn column) => column.Name;

    internal virtual void SetColumnName(Excel.ListColumn column, string name) => column.Name = name;

    internal virtual Excel.Range GetColumnRange(Excel.ListColumn column) => column.Range;

    internal virtual Excel.Range GetEntireColumn(Excel.Range range) => range.EntireColumn;

    /// <summary>Writes the body font onto a range, holding the <c>Font</c> proxy locally.</summary>
    /// <param name="range">The range to format.</param>
    /// <param name="family">The font family.</param>
    /// <param name="sizePt">The size in points.</param>
    internal virtual void SetFont(Excel.Range range, string family, double sizePt)
    {
        Excel.Font font = range.Font;
        font.Name = family;
        font.Size = sizePt;
    }

    /// <summary>Writes vertical alignment onto a range.</summary>
    /// <param name="range">The range to format.</param>
    /// <param name="alignment">The alignment.</param>
    internal virtual void SetVerticalAlignment(Excel.Range range, Excel.XlVAlign alignment) =>
        range.VerticalAlignment = alignment;

    /// <summary>Writes horizontal alignment onto a range.</summary>
    /// <param name="range">The range to format.</param>
    /// <param name="alignment">The alignment.</param>
    internal virtual void SetHorizontalAlignment(Excel.Range range, Excel.XlHAlign alignment) =>
        range.HorizontalAlignment = alignment;

    internal virtual string? ReadNumberFormat(Excel.Range range) =>
        range.NumberFormat is string format ? format : null;

    internal virtual void SetNumberFormat(Excel.Range range, string pattern) =>
        range.NumberFormat = pattern;

    internal virtual void SetColumnLocked(Excel.Range range, bool value) => range.Locked = value;

    internal virtual void SetColumnHidden(Excel.Range range, bool value) => range.Hidden = value;

    internal virtual object? GetHeaderValue(Excel.Worksheet target, int columnIndex) =>
        target.Cells[GanttSheetLayout.HeaderRowIndex, HeaderColumn(columnIndex)].Value2;

    internal virtual void SetHeaderValue(Excel.Worksheet target, int columnIndex, string? value) =>
        target.Cells[GanttSheetLayout.HeaderRowIndex, HeaderColumn(columnIndex)].Value2 = value;

    internal virtual int GetUsedRangeLastRow(Excel.Worksheet target)
    {
        Excel.Range used = target.UsedRange;
        return used.Row + used.Rows.Count - 1;
    }

    internal virtual Excel.Range GetRange(
        Excel.Worksheet target,
        int firstRow,
        int firstColumn,
        int lastRow,
        int lastColumn) =>
        target.Range[target.Cells[firstRow, firstColumn], target.Cells[lastRow, lastColumn]];

    internal virtual object? GetRangeValues(Excel.Range range) => range.Value2;

    internal virtual Excel.Range GetTableRange(
        Excel.Worksheet target,
        int headerRow,
        int bodyRowCount,
        int columnCount) =>
        target.Range[
            target.Cells[headerRow, GanttSheetLayout.TableOriginColumnIndex],
            target.Cells[headerRow + bodyRowCount, HeaderColumn(columnCount)]];

    internal virtual Excel.ListObject AddTable(Excel.Worksheet target, Excel.Range range)
    {
        Excel.ListObjects objects = target.ListObjects;
        return objects.Add(
            Excel.XlListObjectSourceType.xlSrcRange,
            range,
            Type.Missing,
            Excel.XlYesNoGuess.xlYes,
            Type.Missing);
    }

    internal virtual void DeleteTable(Excel.ListObject table)
    {
        if (_application is not null)
        {
            bool original = _application.DisplayAlerts;
            try
            {
                _application.DisplayAlerts = false;
                table.Delete();
            }
            finally
            {
                _application.DisplayAlerts = original;
            }
        }
        else
        {
            table.Delete();
        }
    }

    internal virtual void DeleteColumn(Excel.ListColumn column) => column.Delete();

    internal virtual Excel.Worksheet AddSheetAfter(Excel.Sheets sheets, Excel.Worksheet? after) =>
        after is null ? (Excel.Worksheet)sheets.Add() : (Excel.Worksheet)sheets.Add(After: after);

    internal virtual void SetSheetName(Excel.Worksheet sheet, string name) => sheet.Name = name;

    internal virtual void SetSheetVisibility(Excel.Worksheet sheet, Excel.XlSheetVisibility visibility) =>
        sheet.Visible = visibility;
}
