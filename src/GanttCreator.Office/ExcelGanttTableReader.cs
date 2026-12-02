using System.Runtime.InteropServices;
using GanttCreator.Core;
using Microsoft.Office.Interop.Excel;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

/// <summary>
/// Live <see cref="IGanttTableReader"/> over the Excel application object
/// supplied by the host at add-in load. Bulk-reads <c>tblGanttData</c> via
/// one <c>DataBodyRange.Value2</c> call; never writes cells, creates sheets,
/// or changes application state.
/// </summary>
/// <param name="application">
/// The Excel application object (for example <c>ExcelDnaUtil.Application</c>), or
/// <see langword="null"/> when the host supplied none (unit tests, non-Excel
/// host). A foreign object fails the interface cast and degrades to the
/// no-active-workbook refusal with no mutation.
/// </param>
/// <param name="dateSystemConverter">The Office-free date-system converter; defaults to the shared Windows-1900 implementation.</param>
/// <remarks>
/// <para>
/// COM ownership: the <c>Application</c>, <c>Workbook</c>, <c>Worksheet</c>,
/// <c>Range</c>, and <c>ListObject</c> objects reached here are Excel-owned
/// shared roots. This adapter takes no ownership of them: every proxy it is
/// given, and every proxy it returns through an <c>out</c> parameter, belongs
/// to the caller and is never released here. Every proxy is held in a local and
/// used without chained member expressions.
/// </para>
/// <para>
/// <b>Self-acquired proxies are released.</b> A sheet read through
/// <c>Sheets.Item</c>, a <c>ListObjects</c> collection, and a candidate
/// <c>ListObject</c> that is not the table being searched for are acquired by
/// this adapter and never leave it, so nothing else can release them. They go
/// through <see cref="ReleaseAcquired"/> — deliberately <c>ReleaseComObject</c>,
/// not <c>FinalReleaseComObject</c>, because a worksheet and a table are
/// shared-identity objects whose RCW another component in this process may also
/// be holding; cancelling one acquisition is the whole of this adapter's claim.
/// </para>
/// <para>
/// The <c>internal virtual</c> accessors isolate the Excel COM parameterised
/// properties (indexers). Expression trees cannot contain indexed properties
/// (CS0855), so contract tests substitute these seams and every other member
/// through Moq; the real indexer behaviour is exercised by the tagged
/// live-Office integration test.
/// </para>
/// </remarks>
public class ExcelGanttTableReader(
    object? application,
    IExcelDateSystemConverter? dateSystemConverter = null)
    : IGanttTableReader, ITableWalkSeams
{
    private readonly Application? _application = application as Application;
    private readonly IExcelDateSystemConverter _dateSystemConverter =
        dateSystemConverter ?? ExcelDateSystemConverter.Instance;

    /// <inheritdoc />
    public GanttTableReadOutcome Read(GanttChartRef? chart) => ReadCore(chart);

    /// <inheritdoc />
    public GanttTableReadOutcome Read(GanttChartRef? chart, IReadOnlyList<int> rowNumbers) =>
        ReadRowsCore(chart, rowNumbers);

    private GanttTableReadOutcome ReadCore(GanttChartRef? chart)
    {
        Application? application = _application;
        if (application is null)
        {
            return GanttTableReadOutcome.Refused(GanttTableReadRefusalReason.NoActiveWorkbook);
        }

        Workbook? workbook = application.ActiveWorkbook;
        if (workbook is null)
        {
            return GanttTableReadOutcome.Refused(GanttTableReadRefusalReason.NoActiveWorkbook);
        }

        ExcelDateSystemKind dateSystem = GetDateSystem(workbook);
        if (!_dateSystemConverter.IsSupported(dateSystem))
        {
            return GanttTableReadOutcome.Refused(GanttTableReadRefusalReason.DateSystemUnsupported);
        }

        Sheets sheets = workbook.Sheets;
        bool configurationPresent = HasConfigurationSheet(sheets);
        bool ganttSheetPresent = ChartSheetPresent(sheets, chart);
        if (!TryFindTable(sheets, chart, out ListObject? table, out Worksheet? tableSheet) || table is null)
        {
            return RefuseTableMissing(
                configurationPresent,
                ganttSheetPresent,
                ActiveSheetIsGanttSheet(application, tableSheet));
        }

        bool activeSheetIsGanttSheet = ActiveSheetIsGanttSheet(application, tableSheet);

        if (!TryBuildColumnMap(table, out int[]? columnMap) || columnMap is null)
        {
            return GanttTableReadOutcome.Refused(
                GanttTableReadRefusalReason.TableUnreadable,
                configurationPresent,
                tablePresent: true,
                ganttSheetPresent,
                activeSheetIsGanttSheet);
        }

        Excel.Range? body = table.DataBodyRange;
        if (body is null)
        {
            return GanttTableReadOutcome.Ok(
                [],
                configurationPresent,
                ganttSheetPresent: ganttSheetPresent,
                activeSheetIsGanttSheet: activeSheetIsGanttSheet);
        }

        object? raw = GetBodyValues(body);
        List<GanttRowDto> rows = ConvertBody(raw, columnMap, dateSystem);
        return GanttTableReadOutcome.Ok(
            rows,
            configurationPresent,
            ganttSheetPresent: ganttSheetPresent,
            activeSheetIsGanttSheet: activeSheetIsGanttSheet);
    }

    private GanttTableReadOutcome ReadRowsCore(
        GanttChartRef? chart,
        IReadOnlyList<int> rowNumbers)
    {
        Application? application = _application;
        if (application is null)
        {
            return GanttTableReadOutcome.Refused(GanttTableReadRefusalReason.NoActiveWorkbook);
        }

        Workbook? workbook = application.ActiveWorkbook;
        if (workbook is null)
        {
            return GanttTableReadOutcome.Refused(GanttTableReadRefusalReason.NoActiveWorkbook);
        }

        ExcelDateSystemKind dateSystem = GetDateSystem(workbook);
        if (!_dateSystemConverter.IsSupported(dateSystem))
        {
            return GanttTableReadOutcome.Refused(GanttTableReadRefusalReason.DateSystemUnsupported);
        }

        Sheets sheets = workbook.Sheets;
        bool configurationPresent = HasConfigurationSheet(sheets);
        bool ganttSheetPresent = ChartSheetPresent(sheets, chart);
        if (!TryFindTable(sheets, chart, out ListObject? table, out Worksheet? tableSheet) || table is null)
        {
            return GanttTableReadOutcome.Refused(
                GanttTableReadRefusalReason.TableMissing,
                configurationPresent,
                ganttSheetPresent: ganttSheetPresent,
                activeSheetIsGanttSheet: ActiveSheetIsGanttSheet(application, tableSheet));
        }

        bool activeSheetIsGanttSheet = ActiveSheetIsGanttSheet(application, tableSheet);

        if (!TryBuildColumnMap(table, out int[]? columnMap) || columnMap is null)
        {
            return GanttTableReadOutcome.Refused(
                GanttTableReadRefusalReason.TableUnreadable,
                configurationPresent,
                tablePresent: true,
                ganttSheetPresent,
                activeSheetIsGanttSheet);
        }

        Excel.Range? body = table.DataBodyRange;
        if (body is null)
        {
            return GanttTableReadOutcome.Ok(
                [],
                configurationPresent,
                ganttSheetPresent: ganttSheetPresent,
                activeSheetIsGanttSheet: activeSheetIsGanttSheet);
        }

        ArgumentNullException.ThrowIfNull(rowNumbers);

        if (rowNumbers.Count == 0)
        {
            return GanttTableReadOutcome.Ok(
                [],
                activeSheetIsGanttSheet: activeSheetIsGanttSheet);
        }

        // rowNumbers are worksheet row numbers. Convert to body-row indexes
        // (1-based within DataBodyRange) using the table's first body row.
        int firstBodyRow = GetBodyFirstRow(body);
        int bodyRowCount = GetBodyRowCount(body);
        List<GanttRowDto> rows = new List<GanttRowDto>(rowNumbers.Count);

        foreach (int worksheetRowNumber in rowNumbers)
        {
            int bodyRowIndex = worksheetRowNumber - firstBodyRow + 1;
            if (bodyRowIndex < 1 || bodyRowIndex > bodyRowCount)
            {
                continue;
            }

            Excel.Range rowRange = GetBodyRow(body, bodyRowIndex);
            object? rawRow = GetBodyValues(rowRange);
            List<object?[]> matrixRows = ExcelValue2Matrix.ReadRows(rawRow);
            if (matrixRows.Count == 0)
            {
                continue;
            }

            object?[] matrix = matrixRows[0];
            object?[] cells = new object?[columnMap.Length];
            for (int schemaIndex = 0; schemaIndex < columnMap.Length; schemaIndex++)
            {
                int tableIndex = columnMap[schemaIndex];
                cells[schemaIndex] = tableIndex < 1 || tableIndex > matrix.Length ? null : CoerceCell(matrix[tableIndex - 1]);
            }

            rows.Add(ConvertRow(bodyRowIndex, cells, dateSystem));
        }

        return GanttTableReadOutcome.Ok(
            rows,
            configurationPresent,
            activeSheetIsGanttSheet: activeSheetIsGanttSheet);
    }

    /// <summary>
    /// Builds the table-missing refusal, recording whether the workbook still
    /// carries the configuration worksheet (R5.16, ADR-0056). The ribbon uses
    /// that fact to choose <c>NeedsRepair</c> over a first run, so a workbook
    /// that has lost its table but kept its configuration does not hide the
    /// only command that can repair it.
    /// </summary>
    /// <param name="configurationPresent">Whether the configuration worksheet exists.</param>
    /// <param name="ganttSheetPresent">Whether a standard-labelled Gantt worksheet exists.</param>
    /// <param name="activeSheetIsGanttSheet">Whether the active sheet carries the Gantt table or label.</param>
    /// <returns>The typed refusal with the configuration and sheet facts.</returns>
    private static GanttTableReadOutcome RefuseTableMissing(
        bool configurationPresent,
        bool ganttSheetPresent,
        bool activeSheetIsGanttSheet) =>
        GanttTableReadOutcome.Refused(
            GanttTableReadRefusalReason.TableMissing,
            configurationPresent,
            ganttSheetPresent: ganttSheetPresent,
            activeSheetIsGanttSheet: activeSheetIsGanttSheet);

    /// <summary>
    /// Whether a worksheet named <c>_GanttCreatorConfig</c> exists. Reads names
    /// through the same <see cref="GetSheetAt"/> seam as the table search, so a
    /// chart sheet cannot satisfy it and contract tests substitute it.
    /// </summary>
    /// <param name="sheets">The active workbook's sheets.</param>
    /// <returns><see langword="true"/> when the configuration worksheet exists.</returns>
    private bool HasConfigurationSheet(Sheets sheets)
    {
        int count = sheets.Count;
        for (int index = 1; index <= count; index++)
        {
            object sheet = GetSheetAt(sheets, index);
            try
            {
                if (sheet is Worksheet worksheet
                    && GanttWorkbookContract.IsConfigSheetName(worksheet.Name))
                {
                    return true;
                }
            }
            finally
            {
                // Acquired here and never returned, so only this method can
                // release it. Without this the sheet proxy survives to the
                // finaliser and keeps Excel alive past Quit().
                ReleaseAcquired(sheet);
            }
        }

        return false;
    }

    /// <summary>
    /// Whether the workbook carries a Gantt chart sheet, from the label or from a chart the caller
    /// could only have resolved from one.
    /// </summary>
    /// <param name="sheets">The active workbook's sheets.</param>
    /// <param name="chart">The chart being read, or <see langword="null"/>.</param>
    /// <returns><see langword="true"/> when a chart sheet exists.</returns>
    /// <remarks>
    /// A chart is evidence only when it is NOT the default one. The default chart is named by the
    /// Gantt label, so a caller that holds no chart of its own still passes it (the ribbon's
    /// snapshot probe does exactly that, R11.3 C1c) and it proves nothing about the workbook: taking
    /// it as proof reported a chart sheet in a workbook that has none, which resolved the ribbon to
    /// <c>NeedsRepair</c> instead of <c>FirstRun</c> and hid the Initialise button (owner report
    /// 2026-12-01). A duplicated chart can only have been resolved off a real sheet, so it stays
    /// evidence — that is the case the original disjunction existed for.
    /// </remarks>
    private bool ChartSheetPresent(Sheets sheets, GanttChartRef? chart) =>
        (chart is { IsDefault: false }) || HasGanttSheet(sheets);

    /// <summary>
    /// Whether a worksheet carries the contract Gantt label.
    /// </summary>
    /// <param name="sheets">The active workbook's sheets.</param>
    /// <returns><see langword="true"/> when a standard-labelled worksheet exists.</returns>
    private bool HasGanttSheet(Sheets sheets)
    {
        int count = sheets.Count;
        for (int index = 1; index <= count; index++)
        {
            object sheet = GetSheetAt(sheets, index);
            try
            {
                if (sheet is Worksheet worksheet
                    && GanttWorkbookContract.IsGanttSheetLabel(worksheet.Name))
                {
                    return true;
                }
            }
            finally
            {
                ReleaseAcquired(sheet);
            }
        }

        return false;
    }

    /// <summary>
    /// Finds the requested chart's <c>tblGanttData</c> through the shared traversal. Chart sheets
    /// carry no list objects and are skipped via the worksheet cast.
    /// </summary>
    /// <remarks>
    /// The traversal is <see cref="GanttChartTableWalk"/>, so the release policy is the shared one:
    /// skipped proxies are released, and the returned table and owner are not. The reader's contract
    /// tests substitute the same seams as the adapters that use the base class.
    /// </remarks>
    /// <param name="sheets">The workbook's sheets.</param>
    /// <param name="chart">The chart to read, or <see langword="null"/> for the first-match walk.</param>
    /// <param name="table">The table when found.</param>
    /// <param name="owner">The worksheet that carries the table, when found.</param>
    /// <returns><see langword="true"/> when the table was found.</returns>
    private bool TryFindTable(Sheets sheets, GanttChartRef? chart, out ListObject? table, out Worksheet? owner) =>
        GanttChartTableWalk.TryLocate(
            sheets,
            chart,
            this,
            GanttChartContract.IsDataTableName,
            out owner,
            out table);

    /// <summary>
    /// Builds the schema-column to table-column index map from live header
    /// names (Ordinal), so a reordered table still maps correctly.
    /// </summary>
    /// <param name="table">The Gantt data table.</param>
    /// <param name="columnMap">Per-schema-column one-based table indexes, or <see langword="null"/>.</param>
    /// <returns><see langword="true"/> when every required header resolved.</returns>
    private bool TryBuildColumnMap(ListObject table, out int[]? columnMap)
    {
        columnMap = null;
        IReadOnlyList<GanttTableColumn> schema = GanttTableSchema.Default.Columns;
        int[] map = new int[schema.Count];
        Dictionary<string, int> byName = new Dictionary<string, int>(StringComparer.Ordinal);
        ListColumns columns = table.ListColumns;
        int columnCount = columns.Count;
        for (int index = 1; index <= columnCount; index++)
        {
            ListColumn column = GetColumnAt(columns, index);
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
    /// Converts the bulk <c>Value2</c> payload into DTOs in body order.
    /// An empty body yields no rows. Excel error cells are
    /// <see cref="int"/> and map to <see langword="null"/> fields with the
    /// row preserved.
    /// </summary>
    /// <param name="raw">The <c>Value2</c> payload.</param>
    /// <param name="columnMap">The schema-column to table-column index map.</param>
    /// <param name="dateSystem">The workbook date system used for date cells.</param>
    /// <returns>The rows in body order.</returns>
    private List<GanttRowDto> ConvertBody(object? raw, int[] columnMap, ExcelDateSystemKind dateSystem)
    {
        List<object?[]> matrixRows = ExcelValue2Matrix.ReadRows(raw);
        List<GanttRowDto> rows = new List<GanttRowDto>(matrixRows.Count);
        for (int rowIndex = 0; rowIndex < matrixRows.Count; rowIndex++)
        {
            object?[] matrix = matrixRows[rowIndex];
            object?[] cells = new object?[columnMap.Length];
            for (int schemaIndex = 0; schemaIndex < columnMap.Length; schemaIndex++)
            {
                int tableIndex = columnMap[schemaIndex];
                cells[schemaIndex] = tableIndex < 1 || tableIndex > matrix.Length ? null : CoerceCell(matrix[tableIndex - 1]);
            }

            rows.Add(ConvertRow(rowIndex + 1, cells, dateSystem));
        }

        return rows;
    }

    /// <summary>
    /// Coerces one matrix cell: COM empty markers become <see langword="null"/>.
    /// </summary>
    /// <param name="cell">The raw matrix cell.</param>
    /// <returns>The coerced payload.</returns>
    private static object? CoerceCell(object? cell) => cell is null or System.Reflection.Missing ? null : cell;


    /// <summary>
    /// Converts one body row of cell payloads into a DTO. Text is trimmed;
    /// dates, stack index, and visibility go through
    /// <see cref="ExcelCellConverter"/>; <c>SortOrder</c> stays raw text.
    /// </summary>
    /// <param name="rowNumber">The one-based body-row index.</param>
    /// <param name="cells">The per-schema-column cell payloads.</param>
    /// <param name="dateSystem">The workbook date system used for date cells.</param>
    /// <returns>The neutral DTO.</returns>
    private GanttRowDto ConvertRow(int rowNumber, object?[] cells, ExcelDateSystemKind dateSystem)
    {
        IReadOnlyList<GanttTableColumn> schema = GanttTableSchema.Default.Columns;
        Dictionary<string, object?> byName = new Dictionary<string, object?>(StringComparer.Ordinal);
        for (int index = 0; index < schema.Count; index++)
        {
            byName[schema[index].Name] = cells[index];
        }

        _ = _dateSystemConverter.TryConvertDate(byName["Start"], dateSystem, out DateOnly? start);
        _ = _dateSystemConverter.TryConvertDate(byName["Finish"], dateSystem, out DateOnly? finish);
        _ = ExcelCellConverter.TryConvertStackIndex(byName["StackIndex"], out int? stackIndex);
        _ = ExcelCellConverter.TryConvertVisible(byName["Visible"], out bool? visible);

        return new GanttRowDto(
            rowNumber,
            ToTextCell(byName["Id"]),
            ToTextCell(byName["LaneId"]),
            ToIntCell(byName["StackIndex"], stackIndex),
            ToTextCell(byName["Type"]),
            ToTextCell(byName["Description"]),
            ToDateCell(byName["Start"], start),
            ToDateCell(byName["Finish"], finish),
            ToTextCell(byName["Duration"]),
            ToTextCell(byName["ParentId"]),
            ToIntCell(byName["SiblingOrder"], ExcelCellConverter.TryConvertStackIndex(byName["SiblingOrder"], out int? siblingOrder) ? siblingOrder : null),
            ToTextCell(byName["StyleKey"]),
            ToTextCell(byName["LabelPosition"]),
            ToTextCell(byName["DateLabelPosition"]),
            ToTextCell(byName["FillColour"]),
            ToTextCell(byName["StrokeColour"]),
            ToBoolCell(byName["Visible"], visible),
            ToTextCell(byName["SortOrder"]),
            ToTextCell(byName["Activity ID"]));
    }
    private static bool IsBlank(object? value)
        => value is null || (value is string text && string.IsNullOrWhiteSpace(text));



    private static GanttCell<string> ToTextCell(object? value) => value switch
    {
        _ when IsBlank(value) => GanttCells.Empty<string>(),
        int errorValue => GanttCells.ExcelError<string>(MapError(errorValue)),
        _ => ExcelCellConverter.ToText(value) is { } text
            ? GanttCells.Value(text)
            : GanttCells.Unsupported<string>(),
    };

    private static GanttCell<DateOnly?> ToDateCell(object? value, DateOnly? date) => value switch
    {
        _ when IsBlank(value) => GanttCells.Empty<DateOnly?>(),
        int errorValue => GanttCells.ExcelError<DateOnly?>(MapError(errorValue)),
        _ => date is { } converted
            ? GanttCells.Value<DateOnly?>(converted)
            : GanttCells.Unsupported<DateOnly?>(),
    };

    private static GanttCell<int?> ToIntCell(object? value, int? converted) => value switch
    {
        _ when IsBlank(value) => GanttCells.Empty<int?>(),
        int errorValue => GanttCells.ExcelError<int?>(MapError(errorValue)),
        _ => converted is { } parsed
            ? GanttCells.Value<int?>(parsed)
            : GanttCells.Unsupported<int?>(),
    };

    private static GanttCell<bool?> ToBoolCell(object? value, bool? converted) => value switch
    {
        _ when IsBlank(value) => GanttCells.Empty<bool?>(),
        int errorValue => GanttCells.ExcelError<bool?>(MapError(errorValue)),
        _ => converted is { } parsed
            ? GanttCells.Value<bool?>(parsed)
            : GanttCells.Unsupported<bool?>(),
    };

    private static GanttExcelErrorCode MapError(int value)
    {
        _ = GanttExcelErrorMapper.TryMap(value, out GanttExcelErrorCode code);
        return code;
    }

    /// <summary>
    /// Reads the workbook date-system kind. The test seam keeps the existing
    /// Date1904 contract while the conversion decision belongs to Core.
    /// </summary>
    /// <param name="workbook">The active workbook.</param>
    /// <returns>The workbook date-system kind.</returns>
    internal virtual ExcelDateSystemKind GetDateSystem(Workbook workbook)
        => GetDate1904(workbook) ? ExcelDateSystemKind.Macintosh1904 : ExcelDateSystemKind.Windows1900;

    /// <summary>
    /// Reads the raw workbook date-system flag. Retained as a narrow COM seam
    /// for contract tests; <see cref="GetDateSystem"/> is the reader policy seam.
    /// </summary>
    /// <param name="workbook">The active workbook.</param>
    /// <returns><see langword="true"/> when the workbook uses the 1904 date system.</returns>
    internal virtual bool GetDate1904(Workbook workbook) => workbook.Date1904;

    /// <summary>
    /// Reads the workbook's active sheet. Test seam over the COM
    /// <c>Application.ActiveSheet</c> property, which returns a
    /// <c>Worksheet</c> or a <c>Chart</c>.
    /// </summary>
    /// <param name="application">The Excel application object.</param>
    /// <returns>The active sheet, or <see langword="null"/> when none is resolvable.</returns>
    internal virtual object? GetActiveSheet(Application application) => application.ActiveSheet;

    /// <summary>
    /// Whether the active sheet is the worksheet that carries the Gantt table
    /// (R5.16b, ADR-0058). When the table is missing, the Gantt label on the
    /// active sheet stands in for ownership so the repair commands keep their
    /// context. A chart sheet or any other visible worksheet reports
    /// <see langword="false"/>, which the Ribbon turns into disabled controls.
    /// </summary>
    /// <param name="application">The Excel application object.</param>
    /// <param name="tableSheet">The worksheet that owns <c>tblGanttData</c>, when found.</param>
    /// <returns><see langword="true"/> when the active sheet is the Gantt sheet.</returns>
    private bool ActiveSheetIsGanttSheet(Application application, Worksheet? tableSheet)
    {
        object? active = GetActiveSheet(application);
        if (active is not Worksheet activeSheet)
        {
            return false;
        }

        string activeName = activeSheet.Name;
        return tableSheet is null
            ? GanttWorkbookContract.IsGanttSheetLabel(activeName)
            : string.Equals(activeName, tableSheet.Name, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>Reads the sheet count. Test seam over <c>Sheets.Count</c>.</summary>
    /// <param name="sheets">The workbook's sheets.</param>
    /// <returns>The number of entries.</returns>
    internal virtual int GetSheetCount(Sheets sheets) => sheets.Count;

    /// <summary>Reads the table count. Test seam over <c>ListObjects.Count</c>.</summary>
    /// <param name="listObjects">The sheet's table collection.</param>
    /// <returns>The number of tables.</returns>
    internal virtual int GetListObjectCount(ListObjects listObjects) => listObjects.Count;

    /// <summary>
    /// Returns the sheet at the one-based index. Test seam over the COM
    /// parameterised <c>Sheets.Item</c> property.
    /// </summary>
    /// <param name="sheets">The workbook's sheets.</param>
    /// <param name="index">The one-based sheet index.</param>
    /// <returns>The sheet at the index.</returns>
    internal virtual object GetSheetAt(Sheets sheets, int index) => sheets[index];

    int ITableWalkSeams.GetSheetCount(Sheets sheets) => GetSheetCount(sheets);

    object? ITableWalkSeams.GetSheetAt(Sheets sheets, int index) => GetSheetAt(sheets, index);

    int ITableWalkSeams.GetListObjectCount(ListObjects objects) => GetListObjectCount(objects);

    ListObject? ITableWalkSeams.GetTableAt(ListObjects objects, int index) => GetTableAt(objects, index);

    void ITableWalkSeams.ReleaseAcquired(object? proxy) => ReleaseAcquired(proxy);

    /// <summary>
    /// Releases a proxy this adapter acquired itself, so a body that reads the
    /// table cannot keep Excel alive past <c>Quit()</c>.
    /// </summary>
    /// <param name="proxy">The self-acquired proxy, or <see langword="null"/>.</param>
    /// <remarks>
    /// <para>
    /// <b>Never called for a proxy the caller owns</b> — the application, the
    /// workbook, the <c>Sheets</c> collection handed in, or the table and owner
    /// returned through <c>out</c>. Releasing those would cancel a reference
    /// this adapter never took.
    /// </para>
    /// <para>
    /// <b><c>ReleaseComObject</c>, not <c>FinalReleaseComObject</c>.</b> A
    /// worksheet, a <c>ListObjects</c> collection and a <c>ListObject</c> have
    /// stable COM identity, so the RCW the host returns may be one another
    /// component in this process is still using; this call cancels exactly the
    /// acquisition made here. A transient object with no other holder — a
    /// <c>Range</c> created for one read — is the case
    /// <c>ExcelPanelGridMeasurement</c> final-releases, and it is not this one.
    /// </para>
    /// <para>
    /// Best-effort: a release must never change the read's outcome or escape
    /// into Excel, so a non-COM value (the plain object a contract test
    /// supplies) is ignored, and a refused release is swallowed with the
    /// exception recorded for the debugger rather than rethrown.
    /// </para>
    /// </remarks>
    internal virtual void ReleaseAcquired(object? proxy)
    {
        if (proxy is null || !Marshal.IsComObject(proxy))
        {
            return;
        }

        try
        {
            _ = Marshal.ReleaseComObject(proxy);
        }
        catch (Exception ex) when (ex is ArgumentException or COMException)
        {
            // Already released, or the host refused it. The read has already
            // produced its answer, so there is nothing to report to the user.
            _ = ex;
        }
    }

    /// <summary>
    /// Returns the list object at the one-based index. Test seam over the COM
    /// parameterised <c>ListObjects.Item</c> property.
    /// </summary>
    /// <param name="listObjects">The worksheet's list objects.</param>
    /// <param name="index">The one-based table index.</param>
    /// <returns>The list object at the index.</returns>
    internal virtual ListObject GetTableAt(ListObjects listObjects, int index) => listObjects[index];

    /// <summary>
    /// Returns the list column at the one-based index. Test seam over the COM
    /// parameterised <c>ListColumns.Item</c> property.
    /// </summary>
    /// <param name="columns">The table's list columns.</param>
    /// <param name="index">The one-based column index.</param>
    /// <returns>The list column at the index.</returns>
    internal virtual ListColumn GetColumnAt(ListColumns columns, int index) => columns[index];

    /// <summary>
    /// Returns the bulk <c>Value2</c> payload of the table body. Test seam so
    /// contract tests inject <c>object[,]</c> without COM.
    /// </summary>
    /// <param name="body">The table body range.</param>
    /// <returns>The <c>Value2</c> payload.</returns>
    internal virtual object? GetBodyValues(Excel.Range body) => body.Value2;

    /// <summary>
    /// Reads the body range's first worksheet row. Test seam over the COM
    /// <c>Range.Row</c> property.
    /// </summary>
    /// <param name="body">The table body range.</param>
    /// <returns>The one-based worksheet row of the body's first row.</returns>
    internal virtual int GetBodyFirstRow(Excel.Range body) => body.Row;

    /// <summary>
    /// Reads the body range's row count. Test seam over <c>Range.Rows.Count</c>.
    /// </summary>
    /// <param name="body">The table body range.</param>
    /// <returns>The number of body rows.</returns>
    internal virtual int GetBodyRowCount(Excel.Range body) => body.Rows.Count;

    /// <summary>
    /// Returns one body row by its one-based index. Test seam over the COM
    /// parameterised <c>Range.Rows.Item</c> property.
    /// </summary>
    /// <param name="body">The table body range.</param>
    /// <param name="index">The one-based body-row index.</param>
    /// <returns>The row range.</returns>
    internal virtual Excel.Range GetBodyRow(Excel.Range body, int index) => body.Rows[index];
}
