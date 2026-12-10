using Excel = Microsoft.Office.Interop.Excel;
using GanttCreator.Core;
using GanttCreator.Core.ConfigIntegrity;
using GanttCreator.Office;
using Moq;

namespace GanttCreator.Office.ContractTests;

public sealed class ConfigIntegrityCheckerTests
{
    [Fact]
    public void Check_refuses_without_an_active_workbook()
    {
        var outcome = new ExcelConfigIntegrityChecker(null, new Mock<IConfigCatalogueReader>().Object).Check();

        Assert.Equal(ConfigIntegrityCheckRefusalReason.NoActiveWorkbook, outcome.Refusal);
        Assert.Empty(outcome.Findings);
    }

    [Fact]
    public void Check_reports_a_missing_configuration_sheet_without_mutation()
    {
        var application = new Mock<Excel.Application>();
        var workbook = new Mock<Excel.Workbook>();
        var sheets = new Mock<Excel.Sheets>();
        _ = application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        _ = workbook.SetupGet(w => w.Sheets).Returns(sheets.Object);
        _ = sheets.SetupGet(s => s.Count).Returns(0);

        ConfigIntegrityCheckOutcome outcome = new ExcelConfigIntegrityChecker(
            application.Object,
            new Mock<IConfigCatalogueReader>().Object).Check();

        Assert.Null(outcome.Refusal);
        Assert.Equal(ConfigIntegrityFindingKind.ConfigSheetMissing, Assert.Single(outcome.Findings).Kind);
    }

    [Fact]
    public void Check_refuses_an_unscoped_missing_catalogue_table()
    {
        var application = new Mock<Excel.Application>();
        var workbook = new Mock<Excel.Workbook>();
        var sheets = new Mock<Excel.Sheets>();
        var config = new Mock<Excel.Worksheet>();
        var configObjects = new Mock<Excel.ListObjects>();
        var reader = new Mock<IConfigCatalogueReader>();
        var tableReader = new Mock<IGanttTableReader>();
        _ = application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        _ = workbook.SetupGet(w => w.Sheets).Returns(sheets.Object);
        _ = sheets.SetupGet(s => s.Count).Returns(1);
        _ = sheets.SetupGet(s => s[1]).Returns(config.Object);
        _ = config.SetupGet(s => s.Name).Returns(GanttWorkbookContract.ConfigSheetName);
        _ = config.SetupGet(s => s.Visible).Returns(Excel.XlSheetVisibility.xlSheetVeryHidden);
        _ = config.SetupGet(s => s.ListObjects).Returns(configObjects.Object);
        _ = configObjects.SetupGet(o => o.Count).Returns(0);
        _ = reader.Setup(r => r.Read()).Returns(ConfigReadOutcome.Refused(ConfigReadRefusalReason.TableMissing));
        _ = tableReader.Setup(r => r.Read(It.IsAny<GanttChartRef?>())).Returns(GanttTableReadOutcome.Ok([]));

        ConfigIntegrityCheckOutcome outcome = new ExcelConfigIntegrityChecker(
            application.Object,
            reader.Object,
            tableReader.Object).Check();

        ConfigIntegrityFinding finding = Assert.Single(outcome.Findings);
        Assert.Equal(ConfigIntegrityFindingKind.CatalogueTableMissing, finding.Kind);
        Assert.Null(finding.TableName);
        Assert.Equal(ConfigRepairClassification.Refuse, ConfigIntegrityPlan.Classify(finding));
    }

    /// <summary>
    /// The R9.3 defect: the reader knows which table it refused, but the outcome
    /// used to drop it, so a missing code-owned metrics table was classified
    /// <c>Refuse</c> and Fix could never repair it. Attribution restores the
    /// auto-repair arm the classifier already defines for that table.
    /// </summary>
    [Fact]
    public void Check_auto_repairs_a_missing_metrics_table_attributed_by_the_reader()
    {
        ConfigIntegrityCheckOutcome outcome = CheckWithCatalogue(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.TableMissing, GanttCatalogues.MetricsTableName));

        ConfigIntegrityFinding finding = Assert.Single(outcome.Findings);
        Assert.Equal(ConfigIntegrityFindingKind.CatalogueTableMissing, finding.Kind);
        Assert.Equal(GanttCatalogues.MetricsTableName, finding.TableName);
        Assert.Equal(ConfigRepairClassification.AutoRepair, ConfigIntegrityPlan.Classify(finding));
    }

    /// <summary>
    /// The confirmation half: a corrupt styles table is user-editable, so the
    /// attributed finding must stay confirmation-required rather than becoming
    /// auto-repairable.
    /// </summary>
    [Fact]
    public void Check_confirms_a_corrupt_styles_table_attributed_by_the_reader()
    {
        ConfigIntegrityCheckOutcome outcome = CheckWithCatalogue(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.HeaderMismatch, GanttCatalogues.StylesTableName));

        ConfigIntegrityFinding finding = Assert.Single(outcome.Findings);
        Assert.Equal(ConfigIntegrityFindingKind.CatalogueTableCorrupt, finding.Kind);
        Assert.Equal(GanttCatalogues.StylesTableName, finding.TableName);
        Assert.Equal(ConfigRepairClassification.ConfirmRequired, ConfigIntegrityPlan.Classify(finding));
    }

    /// <summary>
    /// Attribution must not silently tighten policy: a corrupt settings table was
    /// confirmation-required while the finding was unattributed, and it stays
    /// confirmation-required now that the finding names the table.
    /// </summary>
    [Fact]
    public void Check_confirms_a_corrupt_settings_table_attributed_by_the_reader()
    {
        ConfigIntegrityCheckOutcome outcome = CheckWithCatalogue(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.RowCountMismatch, GanttCatalogues.SettingsTableName));

        ConfigIntegrityFinding finding = Assert.Single(outcome.Findings);
        Assert.Equal(ConfigIntegrityFindingKind.CatalogueTableCorrupt, finding.Kind);
        Assert.Equal(GanttCatalogues.SettingsTableName, finding.TableName);
        Assert.Equal(ConfigRepairClassification.ConfirmRequired, ConfigIntegrityPlan.Classify(finding));
    }

    [Fact]
    public void Check_reports_wrong_visibility_and_catalogue_drift()
    {
        var application = new Mock<Excel.Application>();
        var workbook = new Mock<Excel.Workbook>();
        var sheets = new Mock<Excel.Sheets>();
        var config = new Mock<Excel.Worksheet>();
        var configObjects = new Mock<Excel.ListObjects>();
        var reader = new Mock<IConfigCatalogueReader>();
        _ = application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        _ = workbook.SetupGet(w => w.Sheets).Returns(sheets.Object);
        _ = sheets.SetupGet(s => s.Count).Returns(1);
        _ = sheets.SetupGet(s => s[1]).Returns(config.Object);
        _ = config.SetupGet(s => s.Name).Returns(GanttWorkbookContract.ConfigSheetName);
        _ = config.SetupGet(s => s.Visible).Returns(Excel.XlSheetVisibility.xlSheetVisible);
        _ = config.SetupGet(s => s.ListObjects).Returns(configObjects.Object);
        _ = configObjects.SetupGet(o => o.Count).Returns(0);
        _ = reader.Setup(r => r.Read()).Returns(ConfigReadOutcome.Refused(ConfigReadRefusalReason.CatalogueHashMismatch));

        var tableReader = new Mock<IGanttTableReader>();
        _ = tableReader.Setup(r => r.Read(It.IsAny<GanttChartRef?>())).Returns(GanttTableReadOutcome.Refused(GanttTableReadRefusalReason.TableMissing));
        ConfigIntegrityCheckOutcome outcome = new ExcelConfigIntegrityChecker(application.Object, reader.Object, tableReader.Object).Check();

        Assert.Equal(
            [
                ConfigIntegrityFindingKind.WrongVisibility,
                ConfigIntegrityFindingKind.CatalogueHashMismatch,
            ],
            outcome.Findings.Select(finding => finding.Kind));
    }

    /// <summary>
    /// ADR-0073: when the catalogue read refuses a row count but the stored version
    /// and settings keys are a one-step prefix, the checker reports an automatic
    /// additive upgrade rather than a generic hash mismatch.
    /// </summary>
    [Fact]
    public void Check_reports_an_additive_schema_upgrade_before_the_generic_mismatch()
    {
        var application = new Mock<Excel.Application>();
        var workbook = new Mock<Excel.Workbook>();
        var sheets = new Mock<Excel.Sheets>();
        var config = new Mock<Excel.Worksheet>();
        var configObjects = new Mock<Excel.ListObjects>();
        var reader = new Mock<IConfigCatalogueReader>();
        var tableReader = new Mock<IGanttTableReader>();
        _ = application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        _ = workbook.SetupGet(w => w.Sheets).Returns(sheets.Object);
        _ = sheets.SetupGet(s => s.Count).Returns(1);
        _ = sheets.SetupGet(s => s[1]).Returns(config.Object);
        _ = config.SetupGet(s => s.Name).Returns(GanttWorkbookContract.ConfigSheetName);
        _ = config.SetupGet(s => s.Visible).Returns(Excel.XlSheetVisibility.xlSheetVeryHidden);
        _ = config.SetupGet(s => s.ListObjects).Returns(configObjects.Object);
        _ = configObjects.SetupGet(o => o.Count).Returns(0);
        _ = reader.Setup(r => r.Read()).Returns(ConfigReadOutcome.Refused(ConfigReadRefusalReason.RowCountMismatch));

        string[] prefix =
        [
            .. GanttCatalogues.Settings
                .Select(setting => setting.Key)
                .Take(GanttCatalogues.Settings.Count - 2),
        ];
        _ = reader.Setup(r => r.ObserveSchema()).Returns(
            new ConfigSchemaObservation(GanttSchemaVersion.CurrentSchemaVersion - 1, prefix));
        _ = tableReader.Setup(r => r.Read(It.IsAny<GanttChartRef?>())).Returns(
            GanttTableReadOutcome.Refused(GanttTableReadRefusalReason.TableMissing));

        ConfigIntegrityCheckOutcome outcome = new ExcelConfigIntegrityChecker(
            application.Object,
            reader.Object,
            tableReader.Object).Check();

        ConfigIntegrityFinding finding = Assert.Single(outcome.Findings);
        Assert.Equal(ConfigIntegrityFindingKind.SchemaVersionOlderAdditive, finding.Kind);
        Assert.Equal(ConfigRepairClassification.AutoRepair, ConfigIntegrityPlan.Classify(finding));
    }

    [Fact]
    public void Check_names_a_table_only_schema_change_without_counting_zero_rows()
    {
        var application = new Mock<Excel.Application>();
        var workbook = new Mock<Excel.Workbook>();
        var sheets = new Mock<Excel.Sheets>();
        var config = new Mock<Excel.Worksheet>();
        var configObjects = new Mock<Excel.ListObjects>();
        var reader = new Mock<IConfigCatalogueReader>();
        var tableReader = new Mock<IGanttTableReader>();
        _ = application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        _ = workbook.SetupGet(w => w.Sheets).Returns(sheets.Object);
        _ = sheets.SetupGet(s => s.Count).Returns(1);
        _ = sheets.SetupGet(s => s[1]).Returns(config.Object);
        _ = config.SetupGet(s => s.Name).Returns(GanttWorkbookContract.ConfigSheetName);
        _ = config.SetupGet(s => s.Visible).Returns(Excel.XlSheetVisibility.xlSheetVeryHidden);
        _ = config.SetupGet(s => s.ListObjects).Returns(configObjects.Object);
        _ = configObjects.SetupGet(o => o.Count).Returns(0);
        _ = reader.Setup(r => r.Read()).Returns(ConfigReadOutcome.Refused(ConfigReadRefusalReason.CatalogueHashMismatch));
        // Every approved key is present: the one-step bump adds a table, not a row.
        _ = reader.Setup(r => r.ObserveSchema()).Returns(
            new ConfigSchemaObservation(
                GanttSchemaVersion.CurrentSchemaVersion - 1,
                [.. GanttCatalogues.Settings.Select(setting => setting.Key)]));
        _ = tableReader.Setup(r => r.Read(It.IsAny<GanttChartRef?>())).Returns(
            GanttTableReadOutcome.Refused(GanttTableReadRefusalReason.TableMissing));

        ConfigIntegrityCheckOutcome outcome = new ExcelConfigIntegrityChecker(
            application.Object,
            reader.Object,
            tableReader.Object).Check();

        ConfigIntegrityFinding finding = Assert.Single(outcome.Findings);
        Assert.Equal(ConfigIntegrityFindingKind.SchemaVersionOlderAdditive, finding.Kind);
        Assert.Contains("table-only", finding.Detail, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("0 settings row", finding.Detail, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// ADR-0078 D9: a worksheet that kept another chart's identity is reported as a native copy,
    /// with the repair that gives it its own identity, and is classified for confirmation.
    /// </summary>
    [Fact]
    public void Check_reports_a_native_copied_chart_identity()
    {
        GanttChartId shared = GanttChartId.New();
        ConfigIntegrityCheckOutcome outcome = CheckWithChartSettings(
            [],
            [new GanttChartRef(shared, "Gantt", "tblGanttData")],
            [new GanttChartAmbiguousCopy("Gantt (2)", "tblGanttData8", shared)]);

        ConfigIntegrityFinding finding = Assert.Single(outcome.Findings);
        Assert.Equal(ConfigIntegrityFindingKind.ChartIdAmbiguous, finding.Kind);
        Assert.Equal("tblGanttData8", finding.TableName);
        Assert.Contains("Gantt (2)", finding.Detail, StringComparison.Ordinal);
        Assert.Equal(ConfigRepairClassification.ConfirmRequired, ConfigIntegrityPlan.Classify(finding));
    }

    /// <summary>
    /// ADR-0078 D11: settings rows whose chart no sheet carries are reported, one finding per
    /// orphan id, and classified for confirmation so nothing is pruned silently.
    /// </summary>
    [Fact]
    public void Check_reports_settings_for_a_chart_no_sheet_carries()
    {
        GanttChartId orphan = GanttChartId.New();
        ConfigIntegrityCheckOutcome outcome = CheckWithChartSettings(
            [orphan],
            [new GanttChartRef(GanttChartId.New(), "Gantt 2", "tblGanttData_2")]);

        ConfigIntegrityFinding finding = Assert.Single(outcome.Findings);
        Assert.Equal(ConfigIntegrityFindingKind.OrphanChartSettings, finding.Kind);
        Assert.Contains(orphan.Value, finding.Detail, StringComparison.Ordinal);
        Assert.Equal(ConfigRepairClassification.ConfirmRequired, ConfigIntegrityPlan.Classify(finding));
    }

    /// <summary>
    /// The negative half: a settings id a live chart carries is not reported, so a healthy
    /// two-chart workbook raises no finding.
    /// </summary>
    [Fact]
    public void Check_reports_no_orphan_when_every_settings_chart_exists()
    {
        GanttChartId live = GanttChartId.New();
        ConfigIntegrityCheckOutcome outcome = CheckWithChartSettings(
            [live],
            [new GanttChartRef(live, "Gantt 2", "tblGanttData_2")]);

        Assert.Empty(outcome.Findings);
    }

    private static ConfigIntegrityCheckOutcome CheckWithCatalogue(ConfigReadOutcome catalogue)
    {
        var application = new Mock<Excel.Application>();
        var workbook = new Mock<Excel.Workbook>();
        var sheets = new Mock<Excel.Sheets>();
        var config = new Mock<Excel.Worksheet>();
        var configObjects = new Mock<Excel.ListObjects>();
        var reader = new Mock<IConfigCatalogueReader>();
        var tableReader = new Mock<IGanttTableReader>();
        _ = application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        _ = workbook.SetupGet(w => w.Sheets).Returns(sheets.Object);
        _ = sheets.SetupGet(s => s.Count).Returns(1);
        _ = sheets.SetupGet(s => s[1]).Returns(config.Object);
        _ = config.SetupGet(s => s.Name).Returns(GanttWorkbookContract.ConfigSheetName);
        _ = config.SetupGet(s => s.Visible).Returns(Excel.XlSheetVisibility.xlSheetVeryHidden);
        _ = config.SetupGet(s => s.ListObjects).Returns(configObjects.Object);
        _ = configObjects.SetupGet(o => o.Count).Returns(0);
        _ = reader.Setup(r => r.Read()).Returns(catalogue);
        _ = tableReader.Setup(r => r.Read(It.IsAny<GanttChartRef?>())).Returns(GanttTableReadOutcome.Ok([]));

        return new ExcelConfigIntegrityChecker(
            application.Object,
            reader.Object,
            tableReader.Object).Check();
    }

    private static ConfigIntegrityCheckOutcome CheckWithChartSettings(
        IReadOnlyList<GanttChartId> settingsCharts,
        IReadOnlyList<GanttChartRef> charts,
        IReadOnlyList<GanttChartAmbiguousCopy>? ambiguousCopies = null)
    {
        var application = new Mock<Excel.Application>();
        var workbook = new Mock<Excel.Workbook>();
        var sheets = new Mock<Excel.Sheets>();
        var config = new Mock<Excel.Worksheet>();
        var configObjects = new Mock<Excel.ListObjects>();
        var reader = new Mock<IConfigCatalogueReader>();
        var tableReader = new Mock<IGanttTableReader>();
        var locator = new Mock<IGanttChartLocator>();
        _ = application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        _ = workbook.SetupGet(w => w.Sheets).Returns(sheets.Object);
        _ = sheets.SetupGet(s => s.Count).Returns(1);
        _ = sheets.SetupGet(s => s[1]).Returns(config.Object);
        _ = config.SetupGet(s => s.Name).Returns(GanttWorkbookContract.ConfigSheetName);
        _ = config.SetupGet(s => s.Visible).Returns(Excel.XlSheetVisibility.xlSheetVeryHidden);
        _ = config.SetupGet(s => s.ListObjects).Returns(configObjects.Object);
        _ = configObjects.SetupGet(o => o.Count).Returns(0);

        Dictionary<GanttChartId, IReadOnlyDictionary<string, string>> overrides = [];
        foreach (GanttChartId id in settingsCharts)
        {
            overrides[id] = new Dictionary<string, string>(StringComparer.Ordinal);
        }

        _ = reader.Setup(r => r.Read()).Returns(
            ConfigReadOutcome.Ok(
                "wb",
                new Dictionary<string, string>(StringComparer.Ordinal),
                GanttStyleRegistry.Empty,
                new Dictionary<string, double>(StringComparer.Ordinal))
            with
            { ChartSettings = overrides });
        _ = tableReader.Setup(r => r.Read(It.IsAny<GanttChartRef?>())).Returns(GanttTableReadOutcome.Ok([]));
        _ = locator.Setup(l => l.FindAllCharts()).Returns(charts);
        _ = locator.Setup(l => l.FindAmbiguousCopies()).Returns(ambiguousCopies ?? []);

        return new ExcelConfigIntegrityChecker(
            application.Object,
            reader.Object,
            tableReader.Object,
            locator.Object).Check();
    }
}
