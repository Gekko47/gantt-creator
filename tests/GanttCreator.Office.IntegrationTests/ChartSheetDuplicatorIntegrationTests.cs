using Excel = Microsoft.Office.Interop.Excel;
using GanttCreator.Core;
using Xunit.Abstractions;

namespace GanttCreator.Office.IntegrationTests;

/// <summary>Live-Excel acceptance tests for duplicating a chart sheet (ADR-0078 D3).</summary>
public class ChartSheetDuplicatorIntegrationTests(ITestOutputHelper output)
{
    private readonly ITestOutputHelper _output = output;

    private static string XllPath => OfficeFixtureTests.ResolvePackedXllPath();

    /// <summary>
    /// A protected chart's copy is released before the duplicate returns, so the new chart's first
    /// refresh can move its shapes (owner report 2026-11-29: Duplicate created an error).
    /// </summary>
    /// <remarks>
    /// The source is protected with the add-in's own no-password protection while a blank sheet is
    /// active, which is the state a real workbook reaches between refreshes. Excel copies that
    /// protection with the sheet; the adapter must release the copy because the copy would otherwise
    /// refuse <c>Shape.Left</c> with "The specified value is out of range" on every shape. The
    /// assertion on a real shape write is the load-bearing one: an unprotected flag alone would not
    /// prove the host accepts the write the refresh performs.
    /// </remarks>
    [Trait("Category", "OfficeIntegration")]
    [Fact]
    public async Task A_protected_charts_copy_is_unprotected_and_accepts_shape_writes()
    {
        OfficeFixture fixture = new();
        try
        {
            await fixture.InitializeAsync().ConfigureAwait(true);
            Assert.True(fixture.RegisterXll(XllPath), $"Application.RegisterXLL returned false for '{XllPath}'.");

            Excel.Workbook workbook = fixture.CreateWorkbook();
            WorkbookInitialiseOutcome initialised = new ExcelWorkbookInitialiser(fixture.Excel).Initialise();
            Assert.True(initialised.Succeeded, $"Initialise refused: {initialised.Refusal}");

            Excel.Worksheet gantt = FindSheet(workbook, GanttWorkbookContract.GanttSheetLabel);
            Excel.Worksheet blank = (Excel.Worksheet)workbook.Worksheets.Add();
            blank.Activate();
            gantt.Protect();
            Assert.True(gantt.ProtectContents);

            ExcelGanttChartLocator locator = new(fixture.Excel);
            GanttChartRef? source = locator.FindChartForSheet(gantt.Name);
            Assert.NotNull(source);

            ChartDuplicateOutcome outcome = new ExcelChartSheetDuplicator(fixture.Excel).Duplicate(source);
            _output.WriteLine($"Duplicate outcome: succeeded={outcome.Succeeded} refusal={outcome.Refusal} sheet={outcome.Chart?.SheetName}");
            Assert.True(outcome.Succeeded);
            Assert.NotNull(outcome.Chart);

            Excel.Worksheet copy = FindSheet(workbook, outcome.Chart.SheetName);
            Assert.False(copy.ProtectContents);

            // The write the scheduled refresh performs on every copied shape (and on one it
            // creates). A protected copy rejects both; the released copy accepts them.
            Excel.Shape shape = copy.Shapes.AddShape(
                Microsoft.Office.Core.MsoAutoShapeType.msoShapeRectangle,
                10,
                10,
                20,
                10);
            shape.Left = 12;
            Assert.Equal(12, shape.Left, 1);

            // Plan §5 rule 4 / gap-register G7: the copy's sheet-scoped anchor must point at the
            // COPY's own anchor cell, or a refresh of the copy would resolve the source's origin.
            string? anchorRefersTo = null;
            Excel.Names names = copy.Names;
            for (int index = 1; index <= names.Count; index++)
            {
                Excel.Name candidate = names.Item(index);
                if (GanttWorkbookContract.IsPlotAnchorName(candidate.Name))
                {
                    anchorRefersTo = candidate.RefersTo;
                    break;
                }
            }

            Assert.Equal(
                GanttSheetLayout.BuildPlotAnchorRefersTo(copy.Name),
                anchorRefersTo?.Trim());
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
        }
    }

    /// <summary>
    /// Plan §5 rule 5, live: a duplicate's first write to _GanttCreatorConfig is its empty
    /// tblGanttChartSettings table, so the scoped override path exists before the user edits the
    /// copy. An absent table is valid; this proves the command's preparation step creates it.
    /// </summary>
    [Trait("Category", "OfficeIntegration")]
    [Fact]
    public async Task A_duplicate_prepares_the_copys_empty_settings_table()
    {
        OfficeFixture fixture = new();
        try
        {
            await fixture.InitializeAsync().ConfigureAwait(true);
            Assert.True(fixture.RegisterXll(XllPath), $"Application.RegisterXLL returned false for '{XllPath}'.");

            Excel.Workbook workbook = fixture.CreateWorkbook();
            WorkbookInitialiseOutcome initialised = new ExcelWorkbookInitialiser(fixture.Excel).Initialise();
            Assert.True(initialised.Succeeded, $"Initialise refused: {initialised.Refusal}");

            ExcelGanttChartLocator locator = new(fixture.Excel);
            GanttChartRef? source = locator.FindChartForSheet(GanttWorkbookContract.GanttSheetLabel);
            Assert.NotNull(source);

            ChartDuplicateOutcome outcome = new ExcelChartSheetDuplicator(fixture.Excel).Duplicate(source);
            _output.WriteLine($"Duplicate outcome: succeeded={outcome.Succeeded} refusal={outcome.Refusal} sheet={outcome.Chart?.SheetName}");
            Assert.True(outcome.Succeeded);
            Assert.NotNull(outcome.Chart);

            ConfigWriteOutcome prepared = new ExcelConfigCatalogueWriter(fixture.Excel)
                .WriteChartSettings(outcome.Chart.Id, new Dictionary<string, string?>());
            _output.WriteLine($"Prepare outcome: succeeded={prepared.Succeeded} refusal={prepared.Refusal}");
            Assert.True(prepared.Succeeded);

            Excel.Worksheet config = FindSheet(workbook, GanttWorkbookContract.ConfigSheetName);
            Excel.ListObject table = config.ListObjects
                .Cast<Excel.ListObject>()
                .Single(candidate => string.Equals(
                    candidate.Name,
                    GanttCatalogues.ChartSettingsTableName,
                    StringComparison.Ordinal));
            Assert.Null(table.DataBodyRange);
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
        }
    }

    private static Excel.Worksheet FindSheet(Excel.Workbook workbook, string name) =>
        workbook.Sheets
            .Cast<Excel.Worksheet>()
            .First(sheet => string.Equals(sheet.Name, name, StringComparison.OrdinalIgnoreCase));
}
