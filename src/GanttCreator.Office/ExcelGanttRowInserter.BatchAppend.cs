using System.Globalization;
using System.Reflection;
using GanttCreator.Core;
using Microsoft.CSharp.RuntimeBinder;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

public partial class ExcelGanttRowInserter
{
    /// <inheritdoc />
    public GanttRowBatchOutcome InsertMany(
        IReadOnlyList<GanttRowDto> rows,
        GanttChartRef? chart = null)
    {
        ArgumentNullException.ThrowIfNull(rows);
        if (rows.Count == 0)
        {
            return GanttRowBatchOutcome.Refused(GanttRowBatchRefusalReason.NoRows);
        }

        // ADR-0008 D4: protection is the first operation, before any table access.
        ProtectionGuardOutcome protection = _protectionGuard.Query();
        if (protection != ProtectionGuardOutcome.NotProtected)
        {
            return GanttRowBatchOutcome.Refused(
                protection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? GanttRowBatchRefusalReason.NoActiveWorkbook
                    : GanttRowBatchRefusalReason.TargetProtected);
        }

        Excel.Application? application = _application;
        Excel.Workbook? workbook = application?.ActiveWorkbook;
        if (workbook is null)
        {
            return GanttRowBatchOutcome.Refused(GanttRowBatchRefusalReason.NoActiveWorkbook);
        }

        Excel.Sheets sheets = workbook.Sheets;
        if (!TryFindTable(sheets, chart, out Excel.Worksheet? worksheet, out Excel.ListObject? table)
            || worksheet is null
            || table is null
            || !TryBuildColumnMap(table, out int[]? columnMap)
            || columnMap is null)
        {
            return GanttRowBatchOutcome.Refused(GanttRowBatchRefusalReason.TableMissing);
        }

        ProtectionGuardOutcome targetProtection = _protectionGuard.QueryTarget(worksheet);
        if (targetProtection != ProtectionGuardOutcome.NotProtected)
        {
            return GanttRowBatchOutcome.Refused(
                targetProtection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? GanttRowBatchRefusalReason.NoActiveWorkbook
                    : GanttRowBatchRefusalReason.TargetProtected);
        }

        Excel.ListRows listRows = GetListRows(table);
        int existingRows = GetListRowCount(listRows);

        // A table created from a header plus one blank row reports one ListRow, not zero (Step 0
        // probe Q7), so a one-row table is still an empty table here: reusing its blank row keeps
        // the pasted block flush with the header instead of leaving a blank row above it.
        Excel.Range? reusableRow = MayReuseInitialBlankRow(existingRows)
            ? GetReusableInitialBlankRow(table)
            : null;
        Excel.Range originalRange = GetTableRange(table);
        int worksheetInsertCount = reusableRow is null ? rows.Count : rows.Count - 1;
        int? position = reusableRow is null
            ? GetInsertionPosition(application!, table, listRows)
            : null;
        bool appending = position is null;

        bool insertedWorksheetRows = false;
        int anchorRow = 0;
        if (worksheetInsertCount > 0)
        {
            anchorRow = position is int bodyPosition
                ? GetRangeRow(originalRange) + bodyPosition
                : GetRangeRow(originalRange) + originalRange.Rows.Count;

            insertedWorksheetRows = InsertWorksheetRows(table, anchorRow, worksheetInsertCount);
            if (!insertedWorksheetRows)
            {
                return GanttRowBatchOutcome.Refused(GanttRowBatchRefusalReason.RowInsertRefused);
            }
        }

        bool grewTable = false;
        if (appending && worksheetInsertCount > 0)
        {
            Excel.Range grown = ResizeRange(
                originalRange,
                originalRange.Rows.Count + worksheetInsertCount,
                originalRange.Columns.Count);
            ResizeTable(table, grown);
            grewTable = true;
        }

        int firstBodyRow = reusableRow is not null
            ? 1
            : position ?? (existingRows + 1);

        Excel.Range firstRowRange = GetRowRange(GetListRowAt(listRows, firstBodyRow));

        // BuildMatrix skips a schema column whose table index exceeds the write width, so the width
        // must cover the whole table: a row range narrower than the table silently dropped the last
        // mapped columns (live defect 2026-12-04, Activity ID read back blank while Id, Type and
        // Description matched).
        Excel.ListColumns listColumns = table.ListColumns;
        int tableWidth = listColumns.Count;
        int liveWidth = Math.Max(GetRangeColumnCount(firstRowRange), tableWidth);
        Excel.Range target = ResizeRange(firstRowRange, rows.Count, liveWidth);
        object[,] matrix = BuildMatrix(rows, columnMap, liveWidth);
        int activityIdTableIndex = columnMap[ExcelGanttRowProjection.SchemaIndexOf("Activity ID")];

        // A block Value2 write can leave an individual mapped cell unwritten while its neighbours
        // land: twice live (2026-12-04 15:38:45 and 17:10:21) Id, Type and Description round-tripped
        // on identical coordinates that verified a paste fifteen seconds earlier, and only
        // Activity ID read blank. Rather than guess which side is wrong, every mapped cell is
        // confirmed against the matrix using the SAME coordinate basis as the write and written back
        // when it did not take; the read-back verify below still decides success, so a genuine
        // mismatch can never be reported as a success. `cellAfterWrite` records the pre-repair state
        // and `repaired` the cells the block write dropped.
        string cellAfterWrite = "not-read";
        int repaired = 0;
        try
        {
            WriteMatrix(target, matrix);
            cellAfterWrite = activityIdTableIndex < 1
                ? "unmapped"
                : GetCellValue(target, 1, activityIdTableIndex) is not (null or "") ? "present" : "blank";
            repaired = RepairUnwrittenCells(
                matrix,
                columnMap,
                liveWidth,
                (row, column) => GetCellValue(target, row, column),
                (row, column, value) => WriteCell(target, row, column, value));
        }
        catch (Exception ex) when (ex is System.Runtime.InteropServices.COMException or RuntimeBinderException)
        {
            return GanttRowBatchOutcome.Refused(GanttRowBatchRefusalReason.RowWriteRefused);
        }

        // Plan §6.4: success is never reported from a non-throwing COM call, and the claim belongs
        // to the WRITE. Verifying here — immediately after the repair and before the cosmetic,
        // type-options, height and outline passes — bounds the claim to what the write did, so a
        // value lost by a later pass becomes its own refusal instead of being reported as a partial
        // write (live 2026-12-04: the pre-repair probe read the cell as present and the comparison
        // read it as blank, and the ordering made the two indistinguishable for three rounds).
        //
        // The block is read from the written range, cell by cell, in the same one-based row and
        // table-column basis the write used: the bulk DataBodyRange read returned blank for a cell
        // the written range reported present (live 2026-12-04 20:33:14).
        List<object?[]> readBack = ReadWrittenBlock(target, rows.Count, liveWidth);
        Excel.Range? bodyRange = GetDataBodyRange(table);
        string matrixActivityId = activityIdTableIndex < 1
            ? "unmapped"
            : activityIdTableIndex > liveWidth
                ? "outside-width"
                : matrix[0, activityIdTableIndex - 1] is string written && written.Length > 0
                    ? "present"
                    : "blank";
        string readActivityId =
            readBack.Count > 0
            && ExcelGanttRowProjection.CellText(readBack[0], columnMap, "Activity ID").Length > 0
                ? "present"
                : "blank";
        _trace?.Invoke(string.Create(
            CultureInfo.InvariantCulture,
            $"gantt.paste write firstBodyRow={firstBodyRow} anchor={anchorRow} targetFirstRow={GetRangeRow(target)} targetCol={GetRangeColumn(target)} bodyFirstRow={(bodyRange is null ? 0 : GetRangeRow(bodyRange))} bodyCol={(bodyRange is null ? 0 : GetRangeColumn(bodyRange))} bodyCount={readBack.Count} rows={rows.Count} width={liveWidth} tableWidth={tableWidth} table={table.Name} activityIdCol={activityIdTableIndex} matrixActivityId={matrixActivityId} cellAfterWrite={cellAfterWrite} repaired={repaired} readActivityId={readActivityId}"));

        // The block IS the written rows, so the first written row is index 0. Passing the body
        // index here made every paste that did not start at body row 1 refuse with "Fewer rows were
        // written than requested." (live 2026-12-04 22:29-22:30, bodyCount=7, firstBodyRow=4).
        string? mismatch = CompareBatch(readBack, 0, rows, columnMap);
        if (mismatch is not null)
        {
            List<string> landed = LandedIds(readBack, rows, columnMap);
            _trace?.Invoke(string.Create(
                CultureInfo.InvariantCulture,
                $"gantt.paste verify refused: {mismatch} (landed {landed.Count} of {rows.Count})"));
            return GanttRowBatchOutcome.Refused(
                GanttRowBatchRefusalReason.PartialWrite,
                landed);
        }

        try
        {
            ClearRowFill(target);
            EnsureTableBorderColour(table);
        }
        catch (Exception ex) when (ex is System.Runtime.InteropServices.COMException or RuntimeBinderException)
        {
            // Cosmetic passes; the rows are already written.
        }

        ITypeOptionsMaterialiser materialiser =
            _typeOptionsMaterialiser ?? new ExcelTypeOptionsMaterialiser(_application, chart: chart);
        TypeOptionsMaterialiseOutcome? typeOptions = null;
        try
        {
            typeOptions = materialiser.EnsureCurrent();
        }
        catch (Exception ex) when (ex is System.Runtime.InteropServices.COMException or RuntimeBinderException)
        {
            typeOptions = null;
        }

        if (typeOptions is null || !typeOptions.Succeeded)
        {
            if (grewTable)
            {
                ResizeTable(table, originalRange);
            }

            if (insertedWorksheetRows)
            {
                DeleteRows(target);
            }
            else if (reusableRow is not null)
            {
                ClearRange(reusableRow);
            }

            return GanttRowBatchOutcome.Refused(
                GanttRowBatchRefusalReason.TypeOptionsUnavailable,
                typeOptionsRefusal: typeOptions?.Refusal);
        }

        bool normalised;
        try
        {
            normalised = _rowHeightNormaliser.Normalise(
                GanttCatalogues.MetricDefault("GanttRowHeightPt"),
                GanttCatalogues.MetricDefault("SplitterHeightPt"),
                GanttCatalogues.MetricDefault("SpacerHeightPt"),
                GanttCatalogues.MetricDefault("PeriodBandHeightPt"),
                GanttCatalogues.MetricDefault("YearBandHeightPt"),
                GanttCatalogues.MetricDefault("ChartPaddingRowHeightPt"),
                GanttCatalogues.MetricDefault("ChartAnchorRowHeightPt"),
                ProjectTypeTexts(rows),
                chart).Succeeded;
        }
        catch (Exception ex) when (ex is System.Runtime.InteropServices.COMException or RuntimeBinderException)
        {
            normalised = false;
        }

        RegroupOutline(table, columnMap, firstBodyRow, chart);

        bool paddingReserved = IsPaddingRowAtTokenHeight(worksheet, table);
        return GanttRowBatchOutcome.Ok(
            rows.Count,
            firstBodyRow,
            paddingReserved,
            normalised,
            [.. rows.Select(static row => row.Id ?? string.Empty)]);
    }

    /// <summary>
    /// Builds the verification block from the written range, one cell at a time, in the same
    /// one-based row and table-column basis the block write used.
    /// </summary>
    /// <param name="target">The range the matrix was written to.</param>
    /// <param name="rowCount">The number of written rows.</param>
    /// <param name="columnCount">The written width.</param>
    /// <returns>One array per written row, in block order.</returns>
    private List<object?[]> ReadWrittenBlock(Excel.Range target, int rowCount, int columnCount) =>
        BuildBlock(rowCount, columnCount, (row, column) => GetCellValue(target, row, column));

    /// <summary>
    /// Reads a block cell by cell into row arrays. Separated from COM so the mapping the
    /// verification depends on is testable without a host.
    /// </summary>
    /// <param name="rowCount">The number of rows.</param>
    /// <param name="columnCount">The number of columns.</param>
    /// <param name="readCell">Reads one cell by one-based row and column.</param>
    /// <returns>One array per row, in block order.</returns>
    internal static List<object?[]> BuildBlock(
        int rowCount,
        int columnCount,
        Func<int, int, object?> readCell)
    {
        ArgumentNullException.ThrowIfNull(readCell);

        List<object?[]> block = new(rowCount);
        for (int row = 1; row <= rowCount; row++)
        {
            object?[] values = new object?[columnCount];
            for (int column = 1; column <= columnCount; column++)
            {
                values[column - 1] = readCell(row, column);
            }

            block.Add(values);
        }

        return block;
    }

    /// <summary>
    /// Compares the re-read block with the rows the matrix wrote (plan §6.4).
    /// </summary>
    /// <param name="body">The table body after the write, in body order.</param>
    /// <param name="firstBodyIndex">The zero-based body index of the first written row.</param>
    /// <param name="rows">The rows that were written.</param>
    /// <param name="columnMap">The schema-column to table-column index map.</param>
    /// <returns>The first mismatch as a diagnostic sentence, or <see langword="null"/>.</returns>
    internal static string? CompareBatch(
        IReadOnlyList<object?[]> body,
        int firstBodyIndex,
        IReadOnlyList<GanttRowDto> rows,
        int[] columnMap)
    {
        if (firstBodyIndex < 0 || body.Count < firstBodyIndex + rows.Count)
        {
            return "Fewer rows were written than requested.";
        }

        HashSet<string> ids = new(StringComparer.Ordinal);
        for (int index = 0; index < rows.Count; index++)
        {
            object?[] row = body[firstBodyIndex + index];
            GanttRowDto expected = rows[index];

            string idText = ExcelGanttRowProjection.CellText(row, columnMap, "Id");
            if (expected.Id is not null
                && !string.Equals(idText, expected.Id, StringComparison.Ordinal))
            {
                return $"Row {index + 1} has an unexpected Id.";
            }

            if (!GanttRowId.TryParse(idText, out GanttRowId? id)
                || id is null
                || !ids.Add(id.Value))
            {
                return $"Row {index + 1} has a missing, malformed or repeated Id.";
            }

            if (!string.Equals(
                    ExcelGanttRowProjection.CellText(row, columnMap, "Type"),
                    expected.TypeText,
                    StringComparison.Ordinal))
            {
                return $"Row {index + 1} has an unexpected Type.";
            }

            if (!string.Equals(
                    ExcelGanttRowProjection.CellText(row, columnMap, "Description"),
                    expected.Description ?? string.Empty,
                    StringComparison.Ordinal))
            {
                return $"Row {index + 1} has an unexpected Description.";
            }

            string activityIdText = ExcelGanttRowProjection.CellText(row, columnMap, "Activity ID");
            if (!string.Equals(activityIdText, expected.ActivityId ?? string.Empty, StringComparison.Ordinal))
            {
                return string.Create(
                    CultureInfo.InvariantCulture,
                    $"Row {index + 1} has an unexpected Activity ID: expected '{expected.ActivityId ?? string.Empty}', read '{activityIdText}' at body index {firstBodyIndex + index} of {body.Count}.");
            }

            if (!DateMatches(row, columnMap, "Start", expected.Start)
                || !DateMatches(row, columnMap, "Finish", expected.Finish))
            {
                return $"Row {index + 1} has an unexpected date.";
            }
        }

        return null;
    }

    /// <summary>Reads and compares one date cell. Blank expected values must read blank.</summary>
    private static bool DateMatches(
        object?[] row,
        int[] columnMap,
        string columnName,
        DateOnly? expected)
    {
        int tableIndex = columnMap[ExcelGanttRowProjection.SchemaIndexOf(columnName)];
        object? cell = tableIndex >= 1 && tableIndex <= row.Length ? row[tableIndex - 1] : null;
        bool read = ExcelCellConverter.TryConvertDate(cell, out DateOnly? actual);
        return expected is null
            ? !read || actual is null
            : read && actual == expected;
    }

    /// <summary>
    /// Returns the ids that round-tripped anywhere in the re-read block. Undo must reverse every
    /// row that actually landed, so a position shift in the comparison must never leave a pasted
    /// row behind.
    /// </summary>
    internal static List<string> LandedIds(
        IReadOnlyList<object?[]> body,
        IReadOnlyList<GanttRowDto> rows,
        int[] columnMap)
    {
        HashSet<string> present = new(StringComparer.Ordinal);
        foreach (object?[] bodyRow in body)
        {
            string idText = ExcelGanttRowProjection.CellText(bodyRow, columnMap, "Id");
            if (idText.Length > 0)
            {
                _ = present.Add(idText);
            }
        }

        List<string> landed = [];
        foreach (GanttRowDto row in rows)
        {
            if (row.Id is string expected && present.Contains(expected))
            {
                landed.Add(expected);
            }
        }

        return landed;
    }

    /// <summary>Whether the chart's 6pt padding row still sits below the table at its token height.</summary>
    private bool IsPaddingRowAtTokenHeight(Excel.Worksheet worksheet, Excel.ListObject table)
    {
        Excel.Range tableRange = GetTableRange(table);
        int lastTableRow =
            GetRangeRow(tableRange) + GetRangeRowCount(GetRangeRows(tableRange)) - 1;
        double expected = GanttCatalogues.MetricDefault("ChartPaddingRowHeightPt");
        return Math.Abs(GetWorksheetRowHeight(worksheet, lastTableRow + 1) - expected) <= 0.5;
    }

    private static string?[] ProjectTypeTexts(IReadOnlyList<GanttRowDto> rows)
    {
        string?[] texts = new string?[rows.Count];
        for (int i = 0; i < rows.Count; i++)
        {
            texts[i] = rows[i].TypeText;
        }

        return texts;
    }

#pragma warning disable CA1814 // Excel Range.Value2 requires a rectangular SAFEARRAY.

    internal static object[,] BuildMatrix(
        IReadOnlyList<GanttRowDto> rows,
        int[] columnMap,
        int liveWidth)
    {
        object[,] matrix = new object[rows.Count, liveWidth];
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++)
        {
            GanttRowDto row = rows[rowIndex];
            for (int schemaIndex = 0; schemaIndex < columnMap.Length; schemaIndex++)
            {
                int tableIndex = columnMap[schemaIndex];
                if (tableIndex < 1 || tableIndex > liveWidth)
                {
                    continue;
                }

                string columnName = GanttTableSchema.Default.Columns[schemaIndex].Name;
                matrix[rowIndex, tableIndex - 1] = ValueFor(row, columnName) ?? string.Empty;
            }
        }

        return matrix;
    }

    private static object? ValueFor(GanttRowDto row, string columnName) => columnName switch
    {
        "Type" => row.TypeText,
        "Activity ID" => row.ActivityId,
        "Description" => row.Description,
        "Start" => row.Start is { } start ? start.ToDateTime(TimeOnly.MinValue) : null,
        "Finish" => row.Finish is { } finish ? finish.ToDateTime(TimeOnly.MinValue) : null,
        "Duration" => row.Duration,
        "Id" => row.Id,
        "LaneId" => row.LaneId,
        "StackIndex" => row.StackIndex,
        "ParentId" => row.ParentId,
        "SiblingOrder" => row.SiblingOrder,
        "StyleKey" => row.StyleKey,
        "LabelPosition" => row.LabelPositionText,
        "DateLabelPosition" => row.DateLabelPositionText,
        "FillColour" => row.FillColourText,
        "StrokeColour" => row.StrokeColourText,
        "Visible" => row.Visible,
        "SortOrder" => row.SortOrder,
        _ => null,
    };

    /// <summary>
    /// Writes back every mapped cell of a written block whose value Excel did not take.
    /// </summary>
    /// <remarks>
    /// A block <c>Value2</c> write is a single COM call, so a cell it skips cannot be detected from
    /// the call's outcome. This pass confirms each mapped cell through the same coordinate basis the
    /// block write used — one-based block row and table column — and rewrites only the cells that
    /// read back blank with a non-blank value expected, so it can never overwrite a value that
    /// landed. The caller's read-back verify still decides success.
    /// </remarks>
    /// <param name="matrix">The matrix that was written.</param>
    /// <param name="columnMap">The schema-column to table-column index map.</param>
    /// <param name="liveWidth">The width the matrix was built for.</param>
    /// <param name="readCell">Reads one cell by one-based block row and table column.</param>
    /// <param name="writeCell">Writes one cell by one-based block row and table column.</param>
    /// <returns>The number of cells written back.</returns>
    internal static int RepairUnwrittenCells(
        object[,] matrix,
        int[] columnMap,
        int liveWidth,
        Func<int, int, object?> readCell,
        Action<int, int, object?> writeCell)
    {
        ArgumentNullException.ThrowIfNull(matrix);
        ArgumentNullException.ThrowIfNull(columnMap);
        ArgumentNullException.ThrowIfNull(readCell);
        ArgumentNullException.ThrowIfNull(writeCell);

        int repaired = 0;
        int rowCount = matrix.GetLength(0);
        for (int schemaIndex = 0; schemaIndex < columnMap.Length; schemaIndex++)
        {
            int tableIndex = columnMap[schemaIndex];
            if (tableIndex < 1 || tableIndex > liveWidth)
            {
                continue;
            }

            for (int row = 1; row <= rowCount; row++)
            {
                object? expected = matrix[row - 1, tableIndex - 1];
                if (expected is null or "" || readCell(row, tableIndex) is not (null or ""))
                {
                    continue;
                }

                writeCell(row, tableIndex, expected);
                repaired++;
            }
        }

        return repaired;
    }
#pragma warning restore CA1814

    private static bool IsBlankValue(object? value) =>
        value is null
        || value is Missing
        || value is DBNull
        || (value is string text && string.IsNullOrWhiteSpace(text));

    /// <summary>
    /// Whether the batch may reuse the table's trailing blank body row instead of inserting a new
    /// one.
    /// </summary>
    /// <param name="existingBodyRows">The table's live body-row count.</param>
    /// <returns>
    /// <see langword="true"/> for a table with no body rows and for the single blank row a freshly
    /// initialised table reports; <see langword="false"/> once the table holds a real row.
    /// </returns>
    /// <remarks>
    /// The Step 0 probe measured that a table created from a header plus one blank row reports
    /// <c>ListRows == 1</c>, so a gate on zero alone never reached
    /// <see cref="GetReusableInitialBlankRow"/> on the shape a new chart actually has. The row is
    /// still only reused when its cells are blank, so a one-row table with real data is untouched.
    /// </remarks>
    internal static bool MayReuseInitialBlankRow(int existingBodyRows) => existingBodyRows <= 1;

}
