using System.Globalization;
using System.Text;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office.IntegrationTests;

/// <summary>One defined name, workbook- or sheet-scoped.</summary>
internal sealed record NameSnapshot(string Name, string RefersTo);

/// <summary>One live table: its name, range address, and header row.</summary>
internal sealed record TableSnapshot(string Name, string Address, IReadOnlyList<string> Headers);

/// <summary>One live shape with geometry rounded to three decimals.</summary>
internal sealed record ShapeSnapshot(
    string Name,
    string? AlternativeText,
    string Type,
    double Top,
    double Left,
    double Width,
    double Height,
    bool Visible);

/// <summary>Everything R9.3 must prove unchanged on one worksheet.</summary>
internal sealed record SheetSnapshot(
    string Name,
    Excel.XlSheetVisibility Visible,
    int UsedRow,
    int UsedColumn,
    IReadOnlyList<IReadOnlyList<object?>> Values,
    IReadOnlyList<TableSnapshot> Tables,
    IReadOnlyList<ShapeSnapshot> Shapes,
    IReadOnlyList<NameSnapshot> Names);

/// <summary>A full-workbook capture in deterministic order.</summary>
internal sealed record WorksheetSnapshot(
    IReadOnlyList<SheetSnapshot> Sheets,
    IReadOnlyList<NameSnapshot> WorkbookNames);

/// <summary>
/// Captures and compares the whole workbook so a recovery case can prove that a
/// refusal changed nothing and that a repair touched only the configuration sheet.
/// </summary>
/// <remarks>
/// Proxies acquired here are tracked by the caller's <see cref="OfficeFixture.ComScope"/>,
/// which is the leak-gate discipline every live test follows. Values are rendered with
/// <see cref="CultureInfo.InvariantCulture"/>, dates stay as their <c>Value2</c> serial,
/// and shape geometry uses <see cref="MidpointRounding.ToEven"/> to three decimals, so the
/// same host state always produces the same text.
/// </remarks>
internal static class WorksheetSnapshotReader
{
    internal static WorksheetSnapshot Capture(Excel.Workbook workbook, OfficeFixture.ComScope scope)
    {
        Excel.Sheets sheets = scope.Track(workbook.Sheets);
        int sheetCount = sheets.Count;
        List<SheetSnapshot> captured = new(sheetCount);
        for (int index = 1; index <= sheetCount; index++)
        {
            Excel.Worksheet sheet = scope.Track((Excel.Worksheet)sheets[index]);
            captured.Add(CaptureSheet(sheet, scope));
        }

        Excel.Names names = scope.Track(workbook.Names);
        List<NameSnapshot> workbookNames = [];
        int nameCount = names.Count;
        for (int index = 1; index <= nameCount; index++)
        {
            Excel.Name name = scope.Track(names.Item(index));
            workbookNames.Add(new NameSnapshot(name.Name, RefersTo(name)));
        }

        return new WorksheetSnapshot(captured, workbookNames);
    }

    /// <summary>Asserts that two captures are identical, sheet for sheet and cell for cell.</summary>
    internal static void AssertEqual(WorksheetSnapshot expected, WorksheetSnapshot actual) =>
        Assert.Equal(Describe(expected), Describe(actual));

    /// <summary>
    /// Asserts that every visible worksheet is identical and that only the configuration
    /// worksheet's own contents, names, and visibility changed.
    /// </summary>
    internal static void AssertVisibleDataEqual(WorksheetSnapshot expected, WorksheetSnapshot actual)
    {
        Assert.Equal(expected.Sheets.Count, actual.Sheets.Count);
        for (int index = 0; index < expected.Sheets.Count; index++)
        {
            SheetSnapshot expectedSheet = expected.Sheets[index];
            SheetSnapshot actualSheet = actual.Sheets[index];
            if (GanttCreator.Core.GanttWorkbookContract.IsConfigSheetName(expectedSheet.Name))
            {
                Assert.Equal(expectedSheet.Name, actualSheet.Name, StringComparer.Ordinal);
                continue;
            }

            StringBuilder expectedText = new();
            AppendSheet(expectedText, expectedSheet);
            StringBuilder actualText = new();
            AppendSheet(actualText, actualSheet);
            Assert.Equal(expectedText.ToString(), actualText.ToString());
        }
    }

    /// <summary>Renders a capture as the canonical text both assertions compare.</summary>
    internal static string Describe(WorksheetSnapshot snapshot)
    {
        StringBuilder text = new();
        foreach (SheetSnapshot sheet in snapshot.Sheets)
        {
            AppendSheet(text, sheet);
        }

        foreach (NameSnapshot name in snapshot.WorkbookNames)
        {
            text.Append("workbook-name|").Append(name.Name).Append('|').Append(name.RefersTo).Append('\n');
        }

        return text.ToString();
    }

    private static void AppendSheet(StringBuilder text, SheetSnapshot sheet)
    {
        text.Append("sheet|")
            .Append(sheet.Name)
            .Append('|')
            .Append(sheet.Visible)
            .Append('|')
            .Append(sheet.UsedRow.ToString(CultureInfo.InvariantCulture))
            .Append('|')
            .Append(sheet.UsedColumn.ToString(CultureInfo.InvariantCulture))
            .Append('\n');

        for (int row = 0; row < sheet.Values.Count; row++)
        {
            IReadOnlyList<object?> values = sheet.Values[row];
            text.Append("row|").Append(row.ToString(CultureInfo.InvariantCulture));
            for (int column = 0; column < values.Count; column++)
            {
                text.Append('|').Append(CellText(values[column]));
            }

            text.Append('\n');
        }

        foreach (TableSnapshot table in sheet.Tables)
        {
            text.Append("table|").Append(table.Name).Append('|').Append(table.Address).Append('|');
            text.AppendJoin(',', table.Headers).Append('\n');
        }

        foreach (ShapeSnapshot shape in sheet.Shapes)
        {
            text.Append("shape|")
                .Append(shape.Name)
                .Append('|')
                .Append(shape.AlternativeText ?? string.Empty)
                .Append('|')
                .Append(shape.Type)
                .Append('|')
                .Append(Round(shape.Top).ToString(CultureInfo.InvariantCulture))
                .Append(',')
                .Append(Round(shape.Left).ToString(CultureInfo.InvariantCulture))
                .Append(',')
                .Append(Round(shape.Width).ToString(CultureInfo.InvariantCulture))
                .Append(',')
                .Append(Round(shape.Height).ToString(CultureInfo.InvariantCulture))
                .Append('|')
                .Append(shape.Visible ? "true" : "false")
                .Append('\n');
        }

        foreach (NameSnapshot name in sheet.Names)
        {
            text.Append("sheet-name|").Append(name.Name).Append('|').Append(name.RefersTo).Append('\n');
        }
    }

    private static SheetSnapshot CaptureSheet(Excel.Worksheet sheet, OfficeFixture.ComScope scope)
    {
        Excel.Range used = scope.Track(sheet.UsedRange);
        int row = used.Row;
        int column = used.Column;
        int rowCount = used.Rows.Count;
        int columnCount = used.Columns.Count;
        object? raw = used.Value2;

        return new SheetSnapshot(
            sheet.Name,
            (Excel.XlSheetVisibility)sheet.Visible,
            row,
            column,
            ReadMatrix(raw, rowCount, columnCount),
            CaptureTables(sheet, scope),
            CaptureShapes(sheet, scope),
            CaptureNames(scope.Track(sheet.Names)));
    }

    private static List<IReadOnlyList<object?>> ReadMatrix(
        object? raw,
        int rowCount,
        int columnCount)
    {
        if (raw is object[,] matrix)
        {
            int firstRow = matrix.GetLowerBound(0);
            int firstColumn = matrix.GetLowerBound(1);
            List<IReadOnlyList<object?>> rows = new(rowCount);
            for (int row = 0; row < rowCount; row++)
            {
                object?[] values = new object?[columnCount];
                for (int column = 0; column < columnCount; column++)
                {
                    values[column] = matrix[firstRow + row, firstColumn + column];
                }

                rows.Add(values);
            }

            return rows;
        }

        return rowCount == 0 || columnCount == 0 ? [] : [new object?[] { raw }];
    }

    private static List<TableSnapshot> CaptureTables(
        Excel.Worksheet sheet,
        OfficeFixture.ComScope scope)
    {
        Excel.ListObjects listObjects = scope.Track(sheet.ListObjects);
        int count = listObjects.Count;
        List<TableSnapshot> tables = new(count);
        for (int index = 1; index <= count; index++)
        {
            Excel.ListObject table = scope.Track(listObjects[index]);
            Excel.ListColumns columns = scope.Track(table.ListColumns);
            int columnCount = columns.Count;
            List<string> headers = new(columnCount);
            for (int columnIndex = 1; columnIndex <= columnCount; columnIndex++)
            {
                Excel.ListColumn listColumn = scope.Track(columns[columnIndex]);
                headers.Add(listColumn.Name);
            }

            tables.Add(new TableSnapshot(table.Name, scope.Track(table.Range).Address, headers));
        }

        return tables;
    }

    private static List<ShapeSnapshot> CaptureShapes(
        Excel.Worksheet sheet,
        OfficeFixture.ComScope scope)
    {
        Excel.Shapes shapes = scope.Track(sheet.Shapes);
        int count = shapes.Count;
        List<ShapeSnapshot> captured = new(count);
        for (int index = 1; index <= count; index++)
        {
            Excel.Shape shape = scope.Track(shapes.Item(index));
            captured.Add(
                new ShapeSnapshot(
                    shape.Name,
                    shape.AlternativeText,
                    shape.Type.ToString(),
                    shape.Top,
                    shape.Left,
                    shape.Width,
                    shape.Height,
                    Convert.ToInt32(shape.Visible, CultureInfo.InvariantCulture) == -1));
        }

        return captured;
    }

    private static List<NameSnapshot> CaptureNames(Excel.Names names)
    {
        int count = names.Count;
        List<NameSnapshot> captured = new(count);
        for (int index = 1; index <= count; index++)
        {
            Excel.Name name = names.Item(index);
            captured.Add(new NameSnapshot(name.Name, RefersTo(name)));
        }

        return captured;
    }

    private static string RefersTo(Excel.Name name) =>
        Convert.ToString(name.RefersTo, CultureInfo.InvariantCulture) ?? string.Empty;

    private static string CellText(object? value) =>
        value switch
        {
            null => "null",
            string text => "string:" + text,
            bool flag => "bool:" + (flag ? "true" : "false"),
            _ => value.GetType().Name + ":" + Convert.ToString(value, CultureInfo.InvariantCulture),
        };

    private static double Round(double value) => Math.Round(value, 3, MidpointRounding.ToEven);
}
