using GanttCreator.Core;
using Moq;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// The staging adapters target the chart they are given, never the workbook's first chart
/// (ADR-0078 D4).
/// </summary>
/// <remarks>
/// <para>
/// Owner report 2026-11-30 (operation <c>GC-20261130-220205-042-01</c>): Copy Editable taken from
/// chart 2 failed with <c>COMException 0x800A03EC</c> from <c>Shapes.AddShape</c>. The command
/// resolved chart 2 for the release window, the readers and the measurement, then constructed the
/// staging writer, grouper and copier with no chart at all: <see cref="StagingShapeAdapter"/>
/// hard-coded <c>chart: null</c>, so the staging shapes were created on chart 1's sheet while the
/// window had released chart 2's. Chart 1 was still protected by the chart lock, the ownership
/// guard waved the write through as the add-in's own, and the host refused the create with
/// "The specified value is out of range".
/// </para>
/// <para>
/// These facts pin the chart filter itself: a named chart resolves that chart's sheet, a chart
/// that is not in the workbook refuses rather than silently staging on the first chart, and no
/// chart keeps the historical first match that a one-chart workbook depends on.
/// </para>
/// </remarks>
public sealed class StagingShapeChartScopeTests
{
    private static readonly GanttChartRef _secondChart =
        new(GanttChartId.New(), "Chart two", "tblGanttData_2");

    [Fact]
    public void A_chart_targets_that_chart_s_sheet()
    {
        SheetGraph graph = new();
        Mock<Excel.Shapes> first = new();
        Mock<Excel.Shapes> second = new();
        graph.Add("Chart one", "tblGanttData", first.Object);
        graph.Add("Chart two", "tblGanttData_2", second.Object);

        ScopedGrouper grouper = new(graph, _secondChart);

        Assert.Same(second.Object, grouper.Resolve());
        Assert.Null(grouper.Refusal);
    }

    [Fact]
    public void A_chart_with_no_matching_sheet_refuses_instead_of_staging_on_the_first_chart()
    {
        SheetGraph graph = new();
        Mock<Excel.Shapes> first = new();
        graph.Add("Chart one", "tblGanttData", first.Object);

        ScopedGrouper grouper = new(
            graph,
            new GanttChartRef(GanttChartId.New(), "Chart three", "tblGanttData_3"));

        Assert.Null(grouper.Resolve());
        Assert.Equal(ShapeWriteRefusal.WorksheetMissing, grouper.Refusal);
    }

    [Fact]
    public void No_chart_keeps_the_historical_first_match()
    {
        SheetGraph graph = new();
        Mock<Excel.Shapes> first = new();
        Mock<Excel.Shapes> second = new();
        graph.Add("Chart one", "tblGanttData", first.Object);
        graph.Add("Chart two", "tblGanttData_2", second.Object);

        ScopedGrouper grouper = new(graph, chart: null);

        Assert.Same(first.Object, grouper.Resolve());
    }

    /// <summary>The two sheet properties the shared walk reads for each modelled sheet.</summary>
    private sealed record SheetRow(
        Excel.Worksheet Sheet,
        Excel.ListObjects Objects,
        Excel.Shapes Shapes);

    /// <summary>
    /// A workbook of chart sheets, each carrying one contract table, modelled through the host
    /// seams the shared walk uses.
    /// </summary>
    private sealed class SheetGraph
    {
        private readonly Dictionary<Excel.ListObjects, Excel.ListObject> _tables = [];

        public Mock<Excel.Application> Application { get; } = new();

        public Mock<Excel.Workbook> Workbook { get; } = new();

        public Mock<Excel.Sheets> Sheets { get; } = new();

        public List<SheetRow> Rows { get; } = [];

        public void Add(string sheetName, string tableName, Excel.Shapes shapes)
        {
            Mock<Excel.ListObject> table = new();
            _ = table.SetupGet(candidate => candidate.Name).Returns(tableName);

            Mock<Excel.ListObjects> objects = new();
            _tables[objects.Object] = table.Object;

            // A live sheet is an Excel.Worksheet, and the shared walk skips an entry that is
            // only a _Worksheet, so the model must be the derived interface.
            Mock<Excel.Worksheet> sheet = new();
            _ = sheet.SetupGet(candidate => candidate.Name).Returns(sheetName);
            _ = sheet.SetupGet(candidate => candidate.ListObjects).Returns(objects.Object);

            Rows.Add(new SheetRow(sheet.Object, objects.Object, shapes));
        }

        public Excel.ListObject? TableAt(Excel.ListObjects objects) =>
            _tables.TryGetValue(objects, out Excel.ListObject? table) ? table : null;
    }

    /// <summary>
    /// A real grouper — the production base class, so the chart argument's forwarding is what is
    /// under test — whose only host interaction is the modelled sheet graph.
    /// </summary>
    private sealed class ScopedGrouper(SheetGraph graph, GanttChartRef? chart)
        : ExcelShapeGrouper(
            graph.Application.Object,
            StagingSchemeFixtures.ClearGuard().Object,
            chart)
    {
        public ShapeWriteRefusal? Refusal { get; private set; }

        public Excel.Shapes? Resolve()
        {
            Excel.Shapes? shapes = ResolveShapes(out ShapeWriteRefusal? refusal);
            Refusal = refusal;
            return shapes;
        }

        internal override Excel.Workbook? GetActiveWorkbook(Excel.Application application) =>
            graph.Workbook.Object;

        internal override Excel.Sheets? GetSheets(Excel.Workbook workbook) =>
            graph.Sheets.Object;

        internal override int GetSheetCount(Excel.Sheets sheets) => graph.Rows.Count;

        internal override Excel._Worksheet? GetSheetAt(Excel.Sheets sheets, int index) =>
            index >= 1 && index <= graph.Rows.Count ? graph.Rows[index - 1].Sheet : null;

        internal override int GetListObjectCount(Excel.ListObjects objects) => 1;

        internal override Excel.ListObject? GetListObjectAt(Excel.ListObjects objects, int index) =>
            index == 1 ? graph.TableAt(objects) : null;

        internal override Excel.Shapes? GetShapes(Excel._Worksheet sheet) =>
            graph.Rows
                .FirstOrDefault(row => ReferenceEquals(row.Sheet, sheet))
                ?.Shapes;
    }
}
