using GanttCreator.Core;
using Moq;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// Contract tests for the shared table traversal and its D1 release policy.
/// </summary>
public sealed class ExcelTableAdapterBaseTests
{
    /// <summary>
    /// Supplies the traversal's seams from lists so no COM host is needed, and
    /// records every release the base asks for.
    /// </summary>
    private sealed class RecordingAdapter : ExcelTableAdapterBase
    {
        internal List<object> Sheets { get; } = [];

        internal Dictionary<object, List<Excel.ListObject>> Tables { get; } = [];

        internal List<object?> Released { get; } = [];

        internal override int GetSheetCount(Excel.Sheets sheets) => Sheets.Count;

        internal override object? GetSheetAt(Excel.Sheets sheets, int index) =>
            index >= 1 && index <= Sheets.Count ? Sheets[index - 1] : null;

        internal override int GetListObjectCount(Excel.ListObjects objects) =>
            Tables.TryGetValue(objects, out List<Excel.ListObject>? tables) ? tables.Count : 0;

        internal override Excel.ListObject? GetTableAt(Excel.ListObjects objects, int index) =>
            Tables.TryGetValue(objects, out List<Excel.ListObject>? tables)
            && index >= 1
            && index <= tables.Count
                ? tables[index - 1]
                : null;

        internal override void ReleaseAcquired(object? proxy) => Released.Add(proxy);
    }

    [Fact]
    public void Returned_table_and_sheet_are_not_released_and_skipped_proxies_are()
    {
        var skippedTable = new Mock<Excel.ListObject>();
        _ = skippedTable.SetupGet(table => table.Name).Returns("Notes");
        var matchingTable = new Mock<Excel.ListObject>();
        _ = matchingTable.SetupGet(table => table.Name).Returns("tblGanttData");
        var listObjects = new Mock<Excel.ListObjects>();
        var ganttSheet = new Mock<Excel.Worksheet>();
        _ = ganttSheet.SetupGet(sheet => sheet.ListObjects).Returns(listObjects.Object);

        object chartSheet = new();
        var adapter = new RecordingAdapter();
        adapter.Sheets.Add(chartSheet);
        adapter.Sheets.Add(ganttSheet.Object);
        adapter.Tables[listObjects.Object] = [skippedTable.Object, matchingTable.Object];

        bool found = adapter.TryLocateTable(
            new Mock<Excel.Sheets>().Object,
            out Excel.Worksheet? worksheet,
            out Excel.ListObject? table);

        Assert.True(found);
        Assert.Same(ganttSheet.Object, worksheet);
        Assert.Same(matchingTable.Object, table);
        Assert.Equal(3, adapter.Released.Count);
        Assert.Contains(chartSheet, adapter.Released);
        Assert.Contains(skippedTable.Object, adapter.Released);
        Assert.Contains(listObjects.Object, adapter.Released);
        Assert.DoesNotContain(matchingTable.Object, adapter.Released);
        Assert.DoesNotContain(ganttSheet.Object, adapter.Released);
    }

    [Fact]
    public void Missing_table_releases_the_skipped_proxies_and_the_non_owning_sheet()
    {
        var skippedTable = new Mock<Excel.ListObject>();
        _ = skippedTable.SetupGet(table => table.Name).Returns("Notes");
        var listObjects = new Mock<Excel.ListObjects>();
        var sheet = new Mock<Excel.Worksheet>();
        _ = sheet.SetupGet(candidate => candidate.ListObjects).Returns(listObjects.Object);

        var adapter = new RecordingAdapter();
        adapter.Sheets.Add(sheet.Object);
        adapter.Tables[listObjects.Object] = [skippedTable.Object];

        bool found = adapter.TryLocateTable(
            new Mock<Excel.Sheets>().Object,
            out Excel.Worksheet? worksheet,
            out Excel.ListObject? table);

        Assert.False(found);
        Assert.Null(worksheet);
        Assert.Null(table);
        Assert.Equal(3, adapter.Released.Count);
        Assert.Contains(skippedTable.Object, adapter.Released);
        Assert.Contains(listObjects.Object, adapter.Released);
        Assert.Contains(sheet.Object, adapter.Released);
    }

    [Fact]
    public void A_non_worksheet_entry_is_skipped_and_released()
    {
        object chartSheet = new();
        var adapter = new RecordingAdapter();
        adapter.Sheets.Add(chartSheet);

        bool found = adapter.TryLocateTable(
            new Mock<Excel.Sheets>().Object,
            out Excel.Worksheet? worksheet,
            out Excel.ListObject? table);

        Assert.False(found);
        Assert.Null(worksheet);
        Assert.Null(table);
        Assert.Same(chartSheet, Assert.Single(adapter.Released));
    }

    [Fact]
    public void Null_sheets_throws()
    {
        var adapter = new RecordingAdapter();

        ArgumentNullException thrown = Assert.Throws<ArgumentNullException>(() =>
        {
            adapter.TryLocateTable(null!, out _, out _);
        });

        Assert.Equal("sheets", thrown.ParamName);
    }

    [Fact]
    public void A_chart_selects_its_own_table_and_releases_the_other_chart_proxies()
    {
        (RecordingAdapter adapter, Mock<Excel.Sheets> sheets, Mock<Excel.Worksheet> first, Mock<Excel.Worksheet> second,
            Mock<Excel.ListObjects> firstTables, Mock<Excel.ListObjects> secondTables, Mock<Excel.ListObject> firstTable,
            Mock<Excel.ListObject> secondTable) = TwoChartGraph();

        var chartB = new GanttChartRef(GanttChartId.New(), "Gantt Data (2)", "tblGanttData_2");

        bool found = adapter.TryLocateTable(sheets.Object, chartB, out Excel.Worksheet? worksheet, out Excel.ListObject? table);

        Assert.True(found);
        Assert.Same(second.Object, worksheet);
        Assert.Same(secondTable.Object, table);
        Assert.Contains(adapter.Released, released => ReferenceEquals(released, firstTable.Object));
        Assert.Contains(adapter.Released, released => ReferenceEquals(released, firstTables.Object));
        Assert.Contains(adapter.Released, released => ReferenceEquals(released, first.Object));
        Assert.Contains(adapter.Released, released => ReferenceEquals(released, secondTables.Object));
        Assert.DoesNotContain(adapter.Released, released => ReferenceEquals(released, secondTable.Object));
        Assert.DoesNotContain(adapter.Released, released => ReferenceEquals(released, second.Object));
    }

    [Fact]
    public void A_missing_chart_refuses_instead_of_falling_back_to_the_first_table()
    {
        (RecordingAdapter adapter, Mock<Excel.Sheets> sheets, Mock<Excel.Worksheet> first, Mock<Excel.Worksheet> second,
            Mock<Excel.ListObjects> firstTables, Mock<Excel.ListObjects> secondTables, Mock<Excel.ListObject> firstTable,
            Mock<Excel.ListObject> secondTable) = TwoChartGraph();

        var absent = new GanttChartRef(GanttChartId.New(), "Gantt Data (3)", "tblGanttData_3");

        bool found = adapter.TryLocateTable(sheets.Object, absent, out Excel.Worksheet? worksheet, out Excel.ListObject? table);

        Assert.False(found);
        Assert.Null(worksheet);
        Assert.Null(table);
        Assert.Contains(adapter.Released, released => ReferenceEquals(released, firstTable.Object));
        Assert.Contains(adapter.Released, released => ReferenceEquals(released, secondTable.Object));
        Assert.Contains(adapter.Released, released => ReferenceEquals(released, first.Object));
        Assert.Contains(adapter.Released, released => ReferenceEquals(released, second.Object));
        Assert.Contains(adapter.Released, released => ReferenceEquals(released, firstTables.Object));
        Assert.Contains(adapter.Released, released => ReferenceEquals(released, secondTables.Object));
    }

    /// <summary>
    /// Two worksheets, each with its own contract table, wired through the release-recording seams.
    /// </summary>
    private static (RecordingAdapter Adapter, Mock<Excel.Sheets> Sheets, Mock<Excel.Worksheet> First,
        Mock<Excel.Worksheet> Second, Mock<Excel.ListObjects> FirstTables, Mock<Excel.ListObjects> SecondTables,
        Mock<Excel.ListObject> FirstTable, Mock<Excel.ListObject> SecondTable) TwoChartGraph()
    {
        var first = new Mock<Excel.Worksheet>();
        var second = new Mock<Excel.Worksheet>();
        _ = first.SetupGet(sheet => sheet.Name).Returns("Gantt Data");
        _ = second.SetupGet(sheet => sheet.Name).Returns("Gantt Data (2)");

        var firstTables = new Mock<Excel.ListObjects>();
        var secondTables = new Mock<Excel.ListObjects>();
        _ = first.SetupGet(sheet => sheet.ListObjects).Returns(firstTables.Object);
        _ = second.SetupGet(sheet => sheet.ListObjects).Returns(secondTables.Object);

        var firstTable = new Mock<Excel.ListObject>();
        var secondTable = new Mock<Excel.ListObject>();
        _ = firstTable.SetupGet(table => table.Name).Returns("tblGanttData");
        _ = secondTable.SetupGet(table => table.Name).Returns("tblGanttData_2");

        var sheets = new Mock<Excel.Sheets>();
        var adapter = new RecordingAdapter();
        adapter.Sheets.Add(first.Object);
        adapter.Sheets.Add(second.Object);
        adapter.Tables[firstTables.Object] = [firstTable.Object];
        adapter.Tables[secondTables.Object] = [secondTable.Object];
        return (adapter, sheets, first, second, firstTables, secondTables, firstTable, secondTable);
    }
}
