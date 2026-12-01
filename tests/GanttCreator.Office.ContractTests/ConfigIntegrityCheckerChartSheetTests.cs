using Excel = Microsoft.Office.Interop.Excel;
using GanttCreator.Core;
using GanttCreator.Core.ConfigIntegrity;
using GanttCreator.Office;
using Moq;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// The chart-sheet half of the integrity check (ADR-0078 D1): a sheet is a chart when it carries
/// its table and a sheet-scoped identity, not when it carries the standard label.
/// </summary>
/// <remarks>
/// Owner report 2026-11-30: Fix was refused on a second Gantt sheet. The checker asked
/// <c>IsGanttSheetLabel</c>, a duplicate is named <c>Gantt Data (2)</c>, so it reported
/// <c>DataTableOnUnexpectedSheet</c> — classified <c>Refuse</c> — and the command returned before the
/// repairer ran. The same gate also skipped the anchor and ownership checks on that sheet.
/// </remarks>
public sealed class ConfigIntegrityCheckerChartSheetTests
{
    private const string DuplicateSheetName = "Gantt Data (2)";
    private const string DuplicateTableName = "tblGanttData_2";

    /// <summary>
    /// A chart-named duplicate produces no "unexpected sheet" finding, and the checks that were
    /// previously skipped now run: the missing anchor is reported.
    /// </summary>
    [Fact]
    public void Check_treats_a_chart_identity_sheet_as_a_chart_not_as_damage()
    {
        GanttChartRef chart = new(GanttChartId.New(), DuplicateSheetName, DuplicateTableName);

        ConfigIntegrityCheckOutcome outcome = Check(chart);

        Assert.DoesNotContain(
            outcome.Findings,
            finding => finding.Kind == ConfigIntegrityFindingKind.DataTableOnUnexpectedSheet);

        // The anchor check is inside the chart gate, so its finding is the proof the gate opened.
        Assert.Contains(
            outcome.Findings,
            finding => finding.Kind == ConfigIntegrityFindingKind.PlotAnchorDisagreement);
    }

    /// <summary>
    /// The negative half: a table with no label and no identity still has no owning repair path, so
    /// it is still reported and still refused — the fix did not silence the finding for every sheet.
    /// </summary>
    [Fact]
    public void Check_still_reports_a_table_with_no_label_and_no_identity()
    {
        ConfigIntegrityCheckOutcome outcome = Check(chart: null);

        ConfigIntegrityFinding finding = Assert.Single(
            outcome.Findings,
            finding => finding.Kind == ConfigIntegrityFindingKind.DataTableOnUnexpectedSheet);

        Assert.Equal(DuplicateTableName, finding.TableName);
        Assert.Equal(ConfigRepairClassification.Refuse, ConfigIntegrityPlan.Classify(finding));
    }

    /// <summary>
    /// A duplicate whose sheet-scoped <c>ChartId</c> parses is a chart even when no chart is named,
    /// so the locator-free caller sees the same answer the command does.
    /// </summary>
    [Fact]
    public void Check_accepts_an_unnamed_sheet_by_its_stored_chart_identity()
    {
        ConfigIntegrityCheckOutcome outcome = Check(chart: null, identity: GanttChartId.New().Value);

        Assert.DoesNotContain(
            outcome.Findings,
            finding => finding.Kind == ConfigIntegrityFindingKind.DataTableOnUnexpectedSheet);
    }

    /// <summary>
    /// The retired rule, reproduced (plan §15.2 R1): a sheet named exactly "Gantt Data" is not the
    /// default chart when its table is a duplicate's. Before this gate the label alone admitted it,
    /// so the anchor check ran and a repair could write a sheet-scoped name on a sheet no chart owns.
    /// </summary>
    [Fact]
    public void Check_does_not_accept_a_bare_label_when_the_table_belongs_to_a_duplicate()
    {
        ConfigIntegrityCheckOutcome outcome = Check(
            chart: null,
            sheetName: GanttWorkbookContract.GanttSheetLabel);

        ConfigIntegrityFinding finding = Assert.Single(
            outcome.Findings,
            candidate => candidate.Kind == ConfigIntegrityFindingKind.DataTableOnUnexpectedSheet);

        Assert.Equal(DuplicateTableName, finding.TableName);
        Assert.Equal(ConfigRepairClassification.Refuse, ConfigIntegrityPlan.Classify(finding));
    }

    /// <summary>
    /// The other half of the same gate: the default label is still an identity on the table the
    /// contract reserves for the default chart, because ADR-0078 D2 gives the first chart no stored
    /// <c>ChartId</c>.
    /// </summary>
    [Fact]
    public void Check_accepts_the_default_label_on_the_contract_table()
    {
        ConfigIntegrityCheckOutcome outcome = Check(
            chart: null,
            sheetName: GanttWorkbookContract.GanttSheetLabel,
            tableName: GanttTableSchema.TableName);

        Assert.DoesNotContain(
            outcome.Findings,
            finding => finding.Kind == ConfigIntegrityFindingKind.DataTableOnUnexpectedSheet);

        // The anchor check is inside the chart gate, so its finding proves the gate opened.
        Assert.Contains(
            outcome.Findings,
            finding => finding.Kind == ConfigIntegrityFindingKind.PlotAnchorDisagreement);
    }

    private static ConfigIntegrityCheckOutcome Check(
        GanttChartRef? chart,
        string? identity = null,
        string sheetName = DuplicateSheetName,
        string tableName = DuplicateTableName)
    {
        Mock<Excel.Application> application = new();
        Mock<Excel.Workbook> workbook = new();
        Mock<Excel.Sheets> sheets = new();
        Mock<Excel.Worksheet> config = new();
        Mock<Excel.ListObjects> configObjects = new();
        Mock<Excel.Worksheet> gantt = new();
        Mock<Excel.ListObjects> ganttObjects = new();
        Mock<Excel.ListObject> table = new();
        Mock<Excel.Range> tableRange = new();
        Mock<Excel.ListColumns> tableColumns = new();
        Mock<Excel.Shapes> shapes = new();
        Mock<Excel.Names> names = new();
        Mock<Excel.Names> workbookNames = new();
        Mock<IConfigCatalogueReader> reader = new();
        Mock<IGanttTableReader> tableReader = new();
        Mock<IGanttChartLocator> locator = new();

        _ = application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        _ = workbook.SetupGet(w => w.Sheets).Returns(sheets.Object);
        _ = workbook.SetupGet(w => w.Names).Returns(workbookNames.Object);
        _ = workbookNames.SetupGet(n => n.Count).Returns(0);
        _ = sheets.SetupGet(s => s.Count).Returns(2);
        _ = sheets.SetupGet(s => s[1]).Returns(config.Object);
        _ = sheets.SetupGet(s => s[2]).Returns(gantt.Object);

        _ = config.SetupGet(s => s.Name).Returns(GanttWorkbookContract.ConfigSheetName);
        _ = config.SetupGet(s => s.Visible).Returns(Excel.XlSheetVisibility.xlSheetVeryHidden);
        _ = config.SetupGet(s => s.ListObjects).Returns(configObjects.Object);
        _ = configObjects.SetupGet(o => o.Count).Returns(0);

        _ = gantt.SetupGet(s => s.Name).Returns(sheetName);
        _ = gantt.SetupGet(s => s.ListObjects).Returns(ganttObjects.Object);
        _ = ganttObjects.SetupGet(o => o.Count).Returns(1);
        _ = ganttObjects.SetupGet(o => o[1]).Returns(table.Object);
        _ = gantt.SetupGet(s => s.Shapes).Returns(shapes.Object);
        _ = shapes.SetupGet(s => s.Count).Returns(0);
        _ = gantt.SetupGet(s => s.Names).Returns(names.Object);
        _ = names.SetupGet(n => n.Count).Returns(identity is null ? 0 : 1);
        if (identity is not null)
        {
            Mock<Excel.Name> chartIdName = new();
            _ = chartIdName.SetupGet(n => n.Name).Returns(GanttWorkbookContract.ChartIdDefinedName);
            _ = chartIdName.SetupGet(n => n.RefersTo).Returns("=\"" + identity + "\"");
            _ = names.Setup(n => n.Item(It.IsAny<object>())).Returns(chartIdName.Object);
        }

        _ = table.SetupGet(t => t.Name).Returns(tableName);
        _ = table.SetupGet(t => t.Range).Returns(tableRange.Object);
        _ = tableRange.SetupGet(r => r.Row).Returns(GanttSheetLayout.HeaderRowIndex);
        _ = tableRange.SetupGet(r => r.Column).Returns(GanttSheetLayout.TableOriginColumnIndex);
        _ = table.SetupGet(t => t.ListColumns).Returns(tableColumns.Object);
        _ = tableColumns.SetupGet(c => c.Count).Returns(0);

        _ = reader.Setup(r => r.Read()).Returns(
            ConfigReadOutcome.Ok(
                "wb",
                new Dictionary<string, string>(StringComparer.Ordinal),
                GanttStyleRegistry.Empty,
                new Dictionary<string, double>(StringComparer.Ordinal)));
        _ = tableReader.Setup(r => r.Read(It.IsAny<GanttChartRef?>())).Returns(GanttTableReadOutcome.Ok([]));

        // C1: a chart-scoped check reads through the chart overload, so the fixture stubs both.
        _ = tableReader.Setup(r => r.Read(It.IsAny<GanttChartRef?>())).Returns(GanttTableReadOutcome.Ok([]));
        _ = locator.Setup(l => l.FindAllCharts()).Returns(chart is null ? [] : [chart]);
        _ = locator.Setup(l => l.FindAmbiguousCopies()).Returns([]);

        return new ExcelConfigIntegrityChecker(
            application.Object,
            reader.Object,
            tableReader.Object,
            locator.Object,
            chart).Check();
    }
}
