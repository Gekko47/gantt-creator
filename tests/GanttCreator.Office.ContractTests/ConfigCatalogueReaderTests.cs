using Excel = Microsoft.Office.Interop.Excel;
using GanttCreator.Core;
using Moq;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// Contract tests for <see cref="ExcelConfigCatalogueReader"/>. They need no
/// live Office: the configuration worksheet is the
/// <see cref="ConfigSheetFake"/> graph, and every damaged-catalogue fixture
/// refuses with the exact typed reason (AGENTS.md validator rule). The
/// round-trip test runs the real writer then the real reader through the
/// seams and proves the outcome equals the code-owned Core catalogue.
/// </summary>
public class ConfigCatalogueReaderTests
{
    [Fact]
    public void Read_refuses_a_malformed_chart_chrome_colour()
    {
        // R5.6a: a chart-chrome colour is refused rather than substituted, so
        // the chart never renders a colour the workbook did not ask for.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        ConfigSheetFake.TableFake settings = Assert.Single(
            fake.Tables, t => t.CurrentName == GanttCatalogues.SettingsTableName);
        int index = settings.Body.ToList().FindIndex(
            row => (string?)row[0] == "ChartBackgroundColour");
        settings.Body[index][1] = "not-a-colour";

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.BadColourFormat, GanttCatalogues.SettingsTableName),
            outcome);
    }

    [Fact]
    public void Read_refuses_when_the_milestone_size_column_drifts()
    {
        // Regression: the tblGanttStyles numeric columns are not contiguous
        // (MilestoneSizePt is column 10, after TextColour at 7). A contiguous
        // 5..9 mapping compared TextColour against StandardOutlinePt and
        // never read MilestoneSizePt, so every style row reported
        // CatalogueMismatch and this column's drift went undetected.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        fake.Tables[1].Body[2][10] = 99.0;

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.CatalogueMismatch, GanttCatalogues.StylesTableName),
            outcome);
    }

    [Fact]
    public void Read_refuses_when_the_standard_outline_column_drifts()
    {
        // The same mapping, for the StandardOutlinePt column (8).
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        fake.Tables[1].Body[2][8] = 99.0;

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.CatalogueMismatch, GanttCatalogues.StylesTableName),
            outcome);
    }

    [Fact]
    public void Read_accepts_an_edited_delineator_line_type_as_a_theme_edit()
    {
        // The delineator's line type is a user-editable property of its style
        // (R5.6c D1), so Read() must accept a dash that differs from the
        // code-owned preset and project it into the definition.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();

        int delineatorRow = IndexOfStyleRow(fake, "DefaultDelineator");
        fake.Tables[1].Body[delineatorRow][14] = "Dash";

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.True(outcome.Succeeded);
        Assert.True(outcome.Styles.TryGet("DefaultDelineator", out GanttStyleDefinition? definition));
        Assert.Equal(GanttStrokeDash.Dash, definition!.StrokeDash);
    }

    [Fact]
    public void Read_refuses_when_the_delineator_line_type_is_not_a_defined_type()
    {
        // A dash the reader cannot parse is a refusal, not a silent fallback
        // to the preset: the renderer would then draw a line type the
        // workbook never agreed to.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();

        int delineatorRow = IndexOfStyleRow(fake, "DefaultDelineator");
        fake.Tables[1].Body[delineatorRow][14] = "Squiggle";

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.CatalogueMismatch, GanttCatalogues.StylesTableName),
            outcome);
    }

    [Fact]
    public void Read_refuses_when_a_code_owned_line_type_drifts()
    {
        // Every other built-in style's dash is code-owned: the reader still
        // compares that column exactly against the preset, so a hand-edited
        // value is catalogue drift.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();

        int activityRow = IndexOfStyleRow(fake, "AsPlannedActivity");
        fake.Tables[1].Body[activityRow][14] = "Dash";

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.CatalogueMismatch, GanttCatalogues.StylesTableName),
            outcome);
    }

    /// <summary>
    /// A number or a boolean typed into a TEXT catalogue cell is drift, not a crash.
    /// </summary>
    /// <remarks>
    /// <para>
    /// <b>Why these arms matter even though the columns are textual.</b> The catalogue's
    /// text columns are compared with <c>CellMatches</c>, whose switch has arms for
    /// <c>double</c>, <c>bool</c> and an <c>IFormattable</c> fallback. Only the string and
    /// null arms were covered, because the writer always stores text there. A user can
    /// still type <c>TRUE</c> or a number into those cells by hand, and the reader's job
    /// is to report that as catalogue drift so the remedy (Repair configuration) is
    /// offered — not to throw out of <c>Convert</c> or to accept the row because the
    /// value was "close".
    /// </para>
    /// <para>
    /// The three cases are the three non-text arms: a boolean, an invariant-formatted
    /// double, and an integer that falls through to <c>Convert.ToString</c>. The
    /// unmodified round trip in this file is the positive control.
    /// </para>
    /// </remarks>
    [Theory]
    [InlineData(true)]
    [InlineData(12.5)]
    [InlineData(7)]
    [InlineData(null)]
    public void Read_refuses_when_a_text_catalogue_cell_holds_a_non_text_value(object? cellValue)
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();

        int row = IndexOfStyleRow(fake, "AsPlannedActivity");
        fake.Tables[1].Body[row][1] = cellValue;

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.CatalogueMismatch, GanttCatalogues.StylesTableName),
            outcome);
    }

    /// <summary>
    /// ADR-0073's narrow path: a one-step settings-only bump is the only state
    /// that may be repaired without a full rewrite, and one narrow repair must
    /// leave the workbook readable.
    /// </summary>
    [Fact]
    public void A_table_only_schema_bump_upgrades_without_creating_the_override_table()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        fake.Tables[4].Body[0][1] = (GanttSchemaVersion.CurrentSchemaVersion - 1)
            .ToString(System.Globalization.CultureInfo.InvariantCulture);

        ConfigSchemaObservation? observation = ConfigGraph.BuildReader(fake).ObserveSchema();
        Assert.NotNull(observation);
        Assert.Equal(GanttCatalogues.Settings.Count, observation!.SettingsKeys.Count);

        Assert.True(ConfigGraph.BuildWriter(fake).UpgradeAdditiveSchema().Succeeded);

        Assert.DoesNotContain(
            fake.Tables,
            table => table.CurrentName == GanttCatalogues.ChartSettingsTableName);
        Assert.True(ConfigGraph.BuildReader(fake).Read().Succeeded);
    }

    [Fact]
    public void One_additive_repair_leaves_a_settings_only_bump_readable()
    {
        ConfigSheetFake fake = WrittenSheet();
        MakeOneSchemaStepOlder(fake);

        ConfigSchemaObservation? observation = ConfigGraph.BuildReader(fake).ObserveSchema();
        Assert.NotNull(observation);
        Assert.Equal(GanttCatalogues.Settings.Count - 2, observation!.SettingsKeys.Count);

        ConfigWriteOutcome repair = ConfigGraph.BuildWriter(fake).UpgradeAdditiveSchema();

        Assert.True(repair.Succeeded);
        Assert.True(ConfigGraph.BuildReader(fake).Read().Succeeded);
    }

    /// <summary>
    /// Regression (live repair loop 2026-11-27): a row-count refusal is not
    /// provably additive merely because the stored version is one step behind.
    /// </summary>
    /// <remarks>
    /// A styles table short of a built-in preset refuses with the same
    /// <c>RowCountMismatch</c> as a short settings table, but the narrow write
    /// rewrites only settings and config, so the styles fault survives it and the
    /// next Refresh refuses verbatim. The owner needed two Fixes for exactly that
    /// reason. The observation must therefore prove that no other table can be the
    /// fault, which this fact pins by returning <see langword="null"/> and so
    /// leaving Fix on the confirm-required structural path.
    /// </remarks>
    [Fact]
    public void ObserveSchema_refuses_a_short_styles_table_as_non_additive()
    {
        ConfigSheetFake fake = WrittenSheet();
        MakeOneSchemaStepOlder(fake);
        ConfigSheetFake.TableFake styles = Table(fake, GanttCatalogues.StylesTableName);
        styles.Body.RemoveAt(styles.Body.Count - 1);

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.RowCountMismatch, GanttCatalogues.StylesTableName),
            ConfigGraph.BuildReader(fake).Read());
        Assert.Null(ConfigGraph.BuildReader(fake).ObserveSchema());
    }

    /// <summary>
    /// The one-Fix guarantee: the structural rewrite repairs the table that
    /// actually refused, in one pass.
    /// </summary>
    [Fact]
    public void One_structural_repair_leaves_a_short_styles_table_readable()
    {
        ConfigSheetFake fake = WrittenSheet();
        MakeOneSchemaStepOlder(fake);
        ConfigSheetFake.TableFake styles = Table(fake, GanttCatalogues.StylesTableName);
        styles.Body.RemoveAt(styles.Body.Count - 1);

        ConfigWriteOutcome repair = ConfigGraph.BuildWriter(fake).Write();

        Assert.True(repair.Succeeded);
        Assert.True(ConfigGraph.BuildReader(fake).Read().Succeeded);
    }

    /// <summary>
    /// The refusal record names the table and the counts, which is the evidence
    /// the 2026-11-27 loop could not produce from the log.
    /// </summary>
    [Fact]
    public void Read_records_the_refusing_table_and_its_counts()
    {
        ConfigSheetFake fake = WrittenSheet();
        ConfigSheetFake.TableFake styles = Table(fake, GanttCatalogues.StylesTableName);
        styles.Body.RemoveAt(styles.Body.Count - 1);
        List<string> trace = [];

        _ = ConfigGraph.BuildReader(fake, trace.Add).Read();

        string record = Assert.Single(trace);
        Assert.Contains("table=" + GanttCatalogues.StylesTableName, record, StringComparison.Ordinal);
        Assert.Contains(
            "rows=" + (GanttCatalogues.StylePresets.Count - 1).ToString(System.Globalization.CultureInfo.InvariantCulture),
            record,
            StringComparison.Ordinal);
        Assert.Contains(
            "expected=" + GanttCatalogues.StylePresets.Count.ToString(System.Globalization.CultureInfo.InvariantCulture),
            record,
            StringComparison.Ordinal);
    }

    private static ConfigSheetFake WrittenSheet()
    {
        var fake = new ConfigSheetFake();
        Assert.True(ConfigGraph.BuildWriter(fake).Write().Succeeded);
        return fake;
    }

    private static ConfigSheetFake.TableFake Table(ConfigSheetFake fake, string tableName) =>
        Assert.Single(fake.Tables, table => string.Equals(table.CurrentName, tableName, StringComparison.Ordinal));

    /// <summary>
    /// Turns the written workbook into the one state ADR-0073 can repair
    /// narrowly: the version one step behind and the two appended settings rows
    /// absent, so the stored keys are an exact prefix of the catalogue.
    /// </summary>
    private static void MakeOneSchemaStepOlder(ConfigSheetFake fake)
    {
        ConfigSheetFake.TableFake settings = Table(fake, GanttCatalogues.SettingsTableName);
        settings.Body.RemoveRange(GanttCatalogues.Settings.Count - 2, 2);

        ConfigSheetFake.TableFake config = Table(fake, GanttCatalogues.ConfigTableName);
        int versionRow = config.Body.FindIndex(
            row => string.Equals((string?)row[0], GanttCatalogues.ConfigSchemaVersionKey, StringComparison.Ordinal));
        config.Body[versionRow][1] = (GanttSchemaVersion.CurrentSchemaVersion - 1)
            .ToString(System.Globalization.CultureInfo.InvariantCulture);
    }

    /// <summary>
    /// Returns the index of a built-in style's row in the written styles
    /// table.
    /// </summary>
    private static int IndexOfStyleRow(ConfigSheetFake fake, string styleKey)
    {
        for (int index = 0; index < fake.Tables[1].Body.Count; index++)
        {
            if (fake.Tables[1].Body[index][0]?.ToString() == styleKey)
            {
                return index;
            }
        }

        throw new InvalidOperationException($"Style '{styleKey}' not found in the styles table.");
    }

    [Fact]
    public void Read_refuses_when_a_style_colour_is_lowercase_hex()
    {
        // Case sensitivity of the #RRGGBB contract: "#ff0000" has the right
        // shape but not the required uppercase form.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        fake.Tables[1].Body[0][2] = "#ff0000";

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.BadColourFormat, GanttCatalogues.StylesTableName),
            outcome);
    }

    [Fact]
    public void Read_accepts_a_valid_but_different_colour_as_theme_edit()
    {
        // Theme editing (R5.6) writes user-edited colours at style columns 2
        // (FillColour) and 3 (StrokeColour). Read() must accept valid hex
        // colours that differ from the preset; they are theme edits, not
        // catalogue drift. The format check still rejects malformed colours.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        fake.Tables[1].Body[0][2] = "#123456";

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.True(outcome.Succeeded);
    }

    [Fact]
    public void Read_round_trips_a_writer_payload_to_the_code_owned_catalogues()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.True(outcome.Succeeded);
        Assert.True(Guid.TryParse(outcome.WorkbookId, out _));
        Assert.Equal(GanttCatalogues.Settings.Count, outcome.Settings.Count);
        foreach (GanttSettingDefinition setting in GanttCatalogues.Settings)
        {
            Assert.Equal(setting.DefaultValue, outcome.Settings[setting.Key]);
        }
    }

    /// <summary>
    /// Themed metric DefaultValues written by WriteTheme are projected into
    /// ConfigReadOutcome.Metrics on the next Read(), so the dialog can show
    /// the user's actual theme values rather than code-owned defaults.
    /// </summary>
    [Fact]
    public void Read_projects_themed_metric_defaults_into_outcome_metrics()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();

        // Change MajorBoundaryPt's DefaultValue from its catalogue default.
        // (`GridLinePt` is retired with the plot grid; this test needs any surviving editable
        // metric, and `MajorBoundaryPt` is the one that now carries the chart's border weight.)
        var index = GanttCatalogues.Metrics.ToList()
            .FindIndex(metric => metric.Name == "MajorBoundaryPt");
        Assert.True(index >= 0, "MajorBoundaryPt must be present to project its DefaultValue.");
        fake.Tables[2].Body[index][1] = 3.0;

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.True(outcome.Succeeded);
        Assert.True(outcome.Metrics.TryGetValue("MajorBoundaryPt", out var themedValue));
        Assert.Equal(3.0, themedValue);

        // Non-edited metrics still report their catalogue defaults.
        Assert.Equal(
            GanttCatalogues.MetricDefault("DelineatorLinePt"),
            outcome.Metrics["DelineatorLinePt"]);
    }

    [Fact]
    public void Read_reports_no_active_workbook_without_an_application_object() =>
        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.NoActiveWorkbook),
            new ExcelConfigCatalogueReader(null).Read());

    [Fact]
    public void Read_degrades_to_no_active_workbook_for_a_foreign_object() =>
        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.NoActiveWorkbook),
            new ExcelConfigCatalogueReader("not an Excel application").Read());

    [Fact]
    public void Read_reports_no_active_workbook_when_excel_has_no_active_workbook()
    {
        var application = new Mock<Excel.Application>();
        _ = application.SetupGet(a => a.ActiveWorkbook).Returns((Excel.Workbook)null!);

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.NoActiveWorkbook),
            new ExcelConfigCatalogueReader(application.Object).Read());
    }

    [Fact]
    public void Read_refuses_when_the_configuration_sheet_is_missing()
    {
        var application = new Mock<Excel.Application>();
        var workbook = new Mock<Excel.Workbook>();
        var sheets = new Mock<Excel.Sheets>();
        _ = application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        _ = workbook.SetupGet(w => w.Sheets).Returns(sheets.Object);
        _ = sheets.SetupGet(s => s.Count).Returns(0);

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.ConfigSheetMissing),
            new ExcelConfigCatalogueReader(application.Object).Read());
    }

    [Fact]
    public void Read_refuses_when_a_catalogue_table_is_missing()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        fake.Tables.RemoveAt(2);

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.TableMissing, GanttCatalogues.MetricsTableName),
            outcome);
    }

    [Fact]
    public void Read_refuses_when_a_header_is_renamed()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        fake.Tables[0].Headers[1] = "TypeNameRenamed";

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.HeaderMismatch, GanttCatalogues.TypesTableName),
            outcome);
    }

    [Fact]
    public void Read_refuses_when_a_catalogue_table_has_an_extra_row()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        fake.Tables[2].Body.Insert(0, new object?[] { "SmuggledMetric", 1.0, 0.0, 2.0 });

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.RowCountMismatch, GanttCatalogues.MetricsTableName),
            outcome);
    }

    [Fact]
    public void Read_refuses_when_the_settings_table_is_missing_the_date_display_format_row()
    {
        // Positive test for the R2.7d consequence recorded in ADR-0016 D7: a
        // workbook written before the DateDisplayFormat contract has one fewer
        // settings row than the approved key set, and the reader refuses it
        // rather than inferring a date format. The existing extra-row test does
        // not cover this direction.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        var index = GanttCatalogues.Settings.ToList()
            .FindIndex(setting => setting.Key == "DateDisplayFormat");
        Assert.True(index >= 0, "DateDisplayFormat must be a code-owned setting key.");
        fake.Tables[3].Body.RemoveAt(index);

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.RowCountMismatch, GanttCatalogues.SettingsTableName),
            outcome);
    }

    [Fact]
    public void Read_refuses_when_a_type_row_drifts_from_the_code_owned_catalogue()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        fake.Tables[0].Body[3][1] = "Renamed Display Name";

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.CatalogueMismatch, GanttCatalogues.TypesTableName),
            outcome);
    }

    [Fact]
    public void Read_refuses_when_a_metric_value_leaves_its_range()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        // R4.7C renamed LaneHeightPt to GanttRowHeightPt (ADR-0026 D1). This test named
        // the token literally, so the rename made FindIndex return -1 and the
        // assignment wrote out of range instead of corrupting a metric — a failure
        // that reads as an index bug rather than a stale token name.
        var index = GanttCatalogues.Metrics.ToList()
            .FindIndex(metric => metric.Name == "GanttRowHeightPt");
        Assert.True(index >= 0, "GanttRowHeightPt must be present to exercise its range check.");
        fake.Tables[2].Body[index][1] = 999.0;

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.ValueOutOfRange, GanttCatalogues.MetricsTableName),
            outcome);
    }

    [Fact]
    public void Read_refuses_when_a_style_colour_is_not_uppercase_rrggbb()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        fake.Tables[1].Body[0][2] = "red";

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.BadColourFormat, GanttCatalogues.StylesTableName),
            outcome);
    }

    [Fact]
    public void Read_refuses_when_the_stored_hash_is_stale()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        fake.Tables[4].Body[1][1] = new string('0', 64);

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.CatalogueHashMismatch, GanttCatalogues.ConfigTableName),
            outcome);
    }

    [Fact]
    public void Read_refuses_duplicate_config_metadata_keys()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        fake.Tables[4].Body[1] = [GanttCatalogues.ConfigSchemaVersionKey, fake.Tables[4].Body[1][1]];

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.CatalogueMismatch, GanttCatalogues.ConfigTableName),
            outcome);
    }

    [Fact]
    public void Read_refuses_missing_config_metadata_keys()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        fake.Tables[4].Body.RemoveAt(3);

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.RowCountMismatch, GanttCatalogues.ConfigTableName),
            outcome);
    }

    [Fact]
    public void Read_refuses_unexpected_config_metadata_keys()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        fake.Tables[4].Body[3] = ["Unexpected", "value"];

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.CatalogueMismatch, GanttCatalogues.ConfigTableName),
            outcome);
    }

    [Fact]
    public void Read_refuses_a_boolean_setting_is_not_true_or_false()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        var index = GanttCatalogues.Settings.ToList().FindIndex(setting => setting.Key == "ShowTitle");
        fake.Tables[3].Body[index][1] = "yes";

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.ValueOutOfRange, GanttCatalogues.SettingsTableName),
            outcome);
    }

    [Fact]
    public void Read_reports_no_chart_overrides_when_the_optional_table_is_absent()
    {
        // The version-31 shape: no tblGanttChartSettings, and every chart resolves to the
        // global rows unchanged.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        GanttChartId chart = GanttChartId.New();

        ConfigReadOutcome outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.True(outcome.Succeeded);
        Assert.Empty(outcome.ChartSettings);
        Assert.Same(outcome.Settings, outcome.SettingsFor(chart));
    }

    [Fact]
    public void Read_resolves_a_chart_override_over_the_global_value()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        GanttChartId chart = GanttChartId.New();
        GanttChartId other = GanttChartId.New();

        ConfigWriteOutcome write = ConfigGraph.BuildWriter(fake).WriteChartSettings(
            chart,
            new Dictionary<string, string?> { ["ChartTitle"] = "Chart B" });
        Assert.Equal(ConfigWriteOutcome.Ok(), write);

        ConfigReadOutcome read = ConfigGraph.BuildReader(fake).Read();

        Assert.True(read.Succeeded);
        Assert.Equal("Chart B", read.SettingsFor(chart)["ChartTitle"]);
        Assert.Same(read.Settings, read.SettingsFor(other));
    }

    [Fact]
    public void WriteChartSettings_preserves_another_charts_rows_and_clears_a_key()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        GanttChartId first = GanttChartId.New();
        GanttChartId second = GanttChartId.New();
        ExcelConfigCatalogueWriter writer = ConfigGraph.BuildWriter(fake);
        Assert.True(writer.WriteChartSettings(
            first,
            new Dictionary<string, string?> { ["ChartTitle"] = "First" }).Succeeded);
        Assert.True(writer.WriteChartSettings(
            second,
            new Dictionary<string, string?> { ["ChartTitle"] = "Second" }).Succeeded);

        ConfigReadOutcome read = ConfigGraph.BuildReader(fake).Read();
        Assert.Equal("First", read.SettingsFor(first)["ChartTitle"]);
        Assert.Equal("Second", read.SettingsFor(second)["ChartTitle"]);

        // Clearing the override returns the chart to the global value.
        Assert.True(writer.WriteChartSettings(
            first,
            new Dictionary<string, string?> { ["ChartTitle"] = null }).Succeeded);
        ConfigReadOutcome afterClear = ConfigGraph.BuildReader(fake).Read();
        Assert.Same(afterClear.Settings, afterClear.SettingsFor(first));
        Assert.Equal("Second", afterClear.SettingsFor(second)["ChartTitle"]);
    }

    /// <summary>
    /// R11.3f: the same ribbon edit shape as the default chart. A plot-date commit writes four
    /// keys and a size commit eight, and before this the second one replaced the first, so a size
    /// change dropped the user's explicit plot dates and shortened the table (which then forced
    /// the delete-and-recreate path and refocused the ribbon).
    /// </summary>
    [Fact]
    public void WriteChartSettings_keeps_the_keys_a_later_write_does_not_name()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        GanttChartId chart = GanttChartId.New();
        ExcelConfigCatalogueWriter writer = ConfigGraph.BuildWriter(fake);

        Assert.True(writer.WriteChartSettings(
            chart,
            new Dictionary<string, string?>
            {
                ["PlotStartMode"] = "Explicit",
                ["PlotStartDate"] = "10/01/2025",
            }).Succeeded);
        Assert.True(writer.WriteChartSettings(
            chart,
            new Dictionary<string, string?> { ["TimeScale"] = "Week" }).Succeeded);

        ConfigReadOutcome read = ConfigGraph.BuildReader(fake).Read();
        Assert.True(read.Succeeded);
        Assert.Equal("Explicit", read.SettingsFor(chart)["PlotStartMode"]);
        Assert.Equal("10/01/2025", read.SettingsFor(chart)["PlotStartDate"]);
        Assert.Equal("Week", read.SettingsFor(chart)["TimeScale"]);
    }

    /// <summary>
    /// R11.3f: a write that adds a key grows the live table instead of deleting and re-adding it,
    /// because the delete is what perturbs the host's selection context and refocuses the ribbon
    /// on every plot-date or size edit (ADR-0007 D4a).
    /// </summary>
    [Fact]
    public void WriteChartSettings_grows_the_table_in_place_instead_of_recreating_it()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        GanttChartId chart = GanttChartId.New();
        ExcelConfigCatalogueWriter writer = ConfigGraph.BuildWriter(fake);
        Assert.True(writer.WriteChartSettings(
            chart,
            new Dictionary<string, string?> { ["TimeScale"] = "Week" }).Succeeded);
        ConfigSheetFake.TableFake table = Assert.Single(
            fake.Tables,
            candidate => candidate.CurrentName == GanttCatalogues.ChartSettingsTableName);
        int addsSoFar = fake.AddCallCount;

        Assert.True(writer.WriteChartSettings(
            chart,
            new Dictionary<string, string?> { ["ChartTitle"] = "Sheet two" }).Succeeded);

        Assert.Equal(addsSoFar, fake.AddCallCount);
        Assert.Contains(table, fake.Tables);
        _ = Assert.Single(table.Resizes);
        Assert.Equal(2, table.Body.Count);
        ConfigReadOutcome read = ConfigGraph.BuildReader(fake).Read();
        Assert.True(read.Succeeded);
        Assert.Equal("Week", read.SettingsFor(chart)["TimeScale"]);
        Assert.Equal("Sheet two", read.SettingsFor(chart)["ChartTitle"]);
    }

    /// <summary>
    /// The pruner's and the duplicate preparation's shape: an empty map means "this chart has no
    /// overrides", so it removes every row the chart owns and leaves other charts alone.
    /// </summary>
    [Fact]
    public void WriteChartSettings_with_an_empty_map_removes_that_charts_rows()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        GanttChartId chart = GanttChartId.New();
        GanttChartId other = GanttChartId.New();
        ExcelConfigCatalogueWriter writer = ConfigGraph.BuildWriter(fake);
        Assert.True(writer.WriteChartSettings(
            chart,
            new Dictionary<string, string?>
            {
                ["TimeScale"] = "Week",
                ["ChartTitle"] = "Sheet two",
            }).Succeeded);
        Assert.True(writer.WriteChartSettings(
            other,
            new Dictionary<string, string?> { ["ChartTitle"] = "Sheet three" }).Succeeded);

        Assert.True(writer.WriteChartSettings(chart, new Dictionary<string, string?>()).Succeeded);

        ConfigReadOutcome read = ConfigGraph.BuildReader(fake).Read();
        Assert.True(read.Succeeded);
        Assert.Same(read.Settings, read.SettingsFor(chart));
        Assert.Equal("Sheet three", read.SettingsFor(other)["ChartTitle"]);
    }

    [Fact]
    public void WriteChartSettings_refuses_the_default_chart()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();

        ConfigWriteOutcome outcome = ConfigGraph.BuildWriter(fake).WriteChartSettings(
            GanttChartId.Default,
            new Dictionary<string, string?> { ["ChartTitle"] = "Not allowed" });

        Assert.Equal(
            ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.DefaultChartUsesGlobals),
            outcome);
        Assert.True(ConfigGraph.BuildReader(fake).Read().Succeeded);
    }

    [Fact]
    public void Read_refuses_a_chart_override_row_for_the_default_chart()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        ExcelConfigCatalogueWriter writer = ConfigGraph.BuildWriter(fake);
        Assert.True(writer.WriteChartSettings(
            GanttChartId.New(),
            new Dictionary<string, string?> { ["ChartTitle"] = "Chart B" }).Succeeded);
        ConfigSheetFake.TableFake table = Assert.Single(
            fake.Tables,
            candidate => candidate.CurrentName == GanttCatalogues.ChartSettingsTableName);
        table.Body[0][0] = GanttChartId.DefaultValue;

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.CatalogueMismatch, GanttCatalogues.ChartSettingsTableName),
            ConfigGraph.BuildReader(fake).Read());
    }

    [Fact]
    public void Read_refuses_a_duplicate_chart_override_key()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        ExcelConfigCatalogueWriter writer = ConfigGraph.BuildWriter(fake);
        Assert.True(writer.WriteChartSettings(
            GanttChartId.New(),
            new Dictionary<string, string?> { ["ChartTitle"] = "Chart B" }).Succeeded);
        ConfigSheetFake.TableFake table = Assert.Single(
            fake.Tables,
            candidate => candidate.CurrentName == GanttCatalogues.ChartSettingsTableName);
        table.Body.Add([.. table.Body[0]]);

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.CatalogueMismatch, GanttCatalogues.ChartSettingsTableName),
            ConfigGraph.BuildReader(fake).Read());
    }

    [Fact]
    public void Read_refuses_an_unknown_chart_override_key()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        ExcelConfigCatalogueWriter writer = ConfigGraph.BuildWriter(fake);
        Assert.True(writer.WriteChartSettings(
            GanttChartId.New(),
            new Dictionary<string, string?> { ["ChartTitle"] = "Chart B" }).Succeeded);
        ConfigSheetFake.TableFake table = Assert.Single(
            fake.Tables,
            candidate => candidate.CurrentName == GanttCatalogues.ChartSettingsTableName);
        table.Body[0][1] = "NotASetting";

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.CatalogueMismatch, GanttCatalogues.ChartSettingsTableName),
            ConfigGraph.BuildReader(fake).Read());
    }

    [Fact]
    public void Read_refuses_a_chart_override_value_that_leaves_its_range()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        ExcelConfigCatalogueWriter writer = ConfigGraph.BuildWriter(fake);
        Assert.True(writer.WriteChartSettings(
            GanttChartId.New(),
            new Dictionary<string, string?> { ["TimeScale"] = "Week" }).Succeeded);
        ConfigSheetFake.TableFake table = Assert.Single(
            fake.Tables,
            candidate => candidate.CurrentName == GanttCatalogues.ChartSettingsTableName);
        table.Body[0][2] = "Day";

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.ValueOutOfRange, GanttCatalogues.ChartSettingsTableName),
            ConfigGraph.BuildReader(fake).Read());
    }

    [Fact]
    public void Read_refuses_an_unknown_duration_mode()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        int index = GanttCatalogues.Settings.ToList()
            .FindIndex(setting => setting.Key == GanttDurationModes.SettingKey);
        Assert.True(index >= 0, "DurationMode must be in the settings catalogue.");
        fake.Tables[3].Body[index][1] = "Working";

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.ValueOutOfRange, GanttCatalogues.SettingsTableName),
            ConfigGraph.BuildReader(fake).Read());
    }

    [Fact]
    public void Read_refuses_an_unknown_working_week_day()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        int index = GanttCatalogues.Settings.ToList()
            .FindIndex(setting => setting.Key == WorkingCalendarSettings.WorkingDaysKey);
        Assert.True(index >= 0, "WorkingDays must be in the settings catalogue.");
        fake.Tables[3].Body[index][1] = "Mon,Funday";

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.ValueOutOfRange, GanttCatalogues.SettingsTableName),
            ConfigGraph.BuildReader(fake).Read());
    }

    [Fact]
    public void Read_refuses_a_holiday_that_is_not_an_iso_date()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        int index = GanttCatalogues.Settings.ToList()
            .FindIndex(setting => setting.Key == WorkingCalendarSettings.WorkingHolidaysKey);
        Assert.True(index >= 0, "WorkingHolidays must be in the settings catalogue.");
        fake.Tables[3].Body[index][1] = "25/12/2026";

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.ValueOutOfRange, GanttCatalogues.SettingsTableName),
            ConfigGraph.BuildReader(fake).Read());
    }

    [Theory]
    [InlineData("WorkingDays", "Mon,Tue")]
    [InlineData("WorkingHolidays", "2026-12-25")]
    public void Read_refuses_a_per_chart_working_calendar_override(string key, string value)
    {
        // One calendar is shared by every chart sheet, so the chart-settings table may
        // never carry the week or the holiday list.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        ExcelConfigCatalogueWriter writer = ConfigGraph.BuildWriter(fake);
        Assert.True(writer.WriteChartSettings(
            GanttChartId.New(),
            new Dictionary<string, string?> { ["ChartTitle"] = "Chart B" }).Succeeded);
        ConfigSheetFake.TableFake table = Assert.Single(
            fake.Tables,
            candidate => candidate.CurrentName == GanttCatalogues.ChartSettingsTableName);
        table.Body[0][1] = key;
        table.Body[0][2] = value;

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.CatalogueMismatch, GanttCatalogues.ChartSettingsTableName),
            ConfigGraph.BuildReader(fake).Read());
    }

    [Fact]
    public void Read_accepts_a_per_chart_duration_mode_override()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        ExcelConfigCatalogueWriter writer = ConfigGraph.BuildWriter(fake);
        Assert.True(writer.WriteChartSettings(
            GanttChartId.New(),
            new Dictionary<string, string?> { ["ChartTitle"] = "Chart B" }).Succeeded);
        ConfigSheetFake.TableFake table = Assert.Single(
            fake.Tables,
            candidate => candidate.CurrentName == GanttCatalogues.ChartSettingsTableName);
        table.Body[0][1] = GanttDurationModes.SettingKey;
        table.Body[0][2] = nameof(GanttDurationMode.WorkingDays);

        Assert.True(ConfigGraph.BuildReader(fake).Read().Succeeded);
    }

    [Theory]
    [InlineData("Month", "MM")]
    [InlineData("Month", "MMM")]
    [InlineData("Quarter", "Quarter")]
    [InlineData("Week", "Week")]
    public void Read_accepts_each_supported_scale_and_period_format_pair(string scale, string format)
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        var scaleIndex = GanttCatalogues.Settings.ToList().FindIndex(setting => setting.Key == "TimeScale");
        var formatIndex = GanttCatalogues.Settings.ToList().FindIndex(setting => setting.Key == "PeriodLabelFormat");
        fake.Tables[3].Body[scaleIndex][1] = scale;
        fake.Tables[3].Body[formatIndex][1] = format;

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.True(outcome.Succeeded);
        Assert.Equal(scale, outcome.Settings["TimeScale"]);
        Assert.Equal(format, outcome.Settings["PeriodLabelFormat"]);
    }

    [Fact]
    public void Read_refuses_a_blank_chart_title()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        var index = GanttCatalogues.Settings.ToList().FindIndex(setting => setting.Key == "ChartTitle");
        fake.Tables[3].Body[index][1] = "   ";

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.ValueOutOfRange, GanttCatalogues.SettingsTableName),
            outcome);
    }

    [Theory]
    [InlineData("TimeScale", "Day")]
    [InlineData("PeriodLabelFormat", "MMM ")]
    [InlineData("PlotStartMode", "Automatic")]
    [InlineData("PlotFinishMode", "automatic")]
    public void Read_refuses_unknown_chart_settings(string key, string value)
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        var index = GanttCatalogues.Settings.ToList().FindIndex(setting => setting.Key == key);
        fake.Tables[3].Body[index][1] = value;

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.ValueOutOfRange, GanttCatalogues.SettingsTableName),
            outcome);
    }

    /// <summary>
    /// The explicit plot-date keys survive a write/read round trip: a stored
    /// explicit date is workbook state, not in-memory state.
    /// </summary>
    [Fact]
    public void Read_returns_the_stored_explicit_plot_dates()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        var startIndex = GanttCatalogues.Settings.ToList().FindIndex(setting => setting.Key == "PlotStartDate");
        var finishIndex = GanttCatalogues.Settings.ToList().FindIndex(setting => setting.Key == "PlotFinishDate");
        fake.Tables[3].Body[startIndex][1] = "2024-02-01";
        fake.Tables[3].Body[finishIndex][1] = "2024-04-30";

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.True(outcome.Succeeded);
        Assert.Equal("2024-02-01", outcome.Settings["PlotStartDate"]);
        Assert.Equal("2024-04-30", outcome.Settings["PlotFinishDate"]);
    }

    [Fact]
    public void Read_refuses_an_incompatible_scale_and_period_format()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        var index = GanttCatalogues.Settings.ToList().FindIndex(setting => setting.Key == "PeriodLabelFormat");
        fake.Tables[3].Body[index][1] = "Quarter";

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.ValueOutOfRange, GanttCatalogues.SettingsTableName),
            outcome);
    }

    [Fact]
    public void Read_refuses_an_unknown_margin_preset()
    {
        // R5.2: the Margin key is a closed preset set. A stored value that is not
        // an exact member name is refused rather than coerced to the default.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        var index = GanttCatalogues.Settings.ToList().FindIndex(setting => setting.Key == "Margin");
        fake.Tables[3].Body[index][1] = "Medium";

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.ValueOutOfRange, GanttCatalogues.SettingsTableName),
            outcome);
    }

    [Fact]
    public void Read_refuses_a_margin_cm_below_the_permitted_band()
    {
        // The custom margin is clamped at render time, but a stored value that is
        // negative is workbook drift and is refused on read so the workbook is
        // repaired rather than silently rendered with a negative margin.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        var index = GanttCatalogues.Settings.ToList().FindIndex(setting => setting.Key == "MarginCm");
        fake.Tables[3].Body[index][1] = -1.0;

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.ValueOutOfRange, GanttCatalogues.SettingsTableName),
            outcome);
    }

    [Fact]
    public void Read_refuses_a_margin_cm_above_the_permitted_band()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        var index = GanttCatalogues.Settings.ToList().FindIndex(setting => setting.Key == "MarginCm");
        fake.Tables[3].Body[index][1] = 99.0;

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.ValueOutOfRange, GanttCatalogues.SettingsTableName),
            outcome);
    }

    [Fact]
    public void Read_refuses_a_non_finite_margin_cm()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        var index = GanttCatalogues.Settings.ToList().FindIndex(setting => setting.Key == "MarginCm");
        fake.Tables[3].Body[index][1] = double.PositiveInfinity;

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.ValueOutOfRange, GanttCatalogues.SettingsTableName),
            outcome);
    }

    [Fact]
    public void Read_round_trips_the_custom_margin_preset_and_cm_value()
    {
        // Workbook state, not in-memory state: a stored Custom margin and its
        // centimetre value survive a write/read round trip unchanged.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        var marginIndex = GanttCatalogues.Settings.ToList().FindIndex(setting => setting.Key == "Margin");
        var cmIndex = GanttCatalogues.Settings.ToList().FindIndex(setting => setting.Key == "MarginCm");
        fake.Tables[3].Body[marginIndex][1] = "Custom";
        fake.Tables[3].Body[cmIndex][1] = 2.5;

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.True(outcome.Succeeded);
        Assert.Equal("Custom", outcome.Settings["Margin"]);
        Assert.Equal("2.5", outcome.Settings["MarginCm"]);
    }

    [Fact]
    public void Read_returns_the_present_setting_values_not_just_the_defaults()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        var index = GanttCatalogues.Settings.ToList().FindIndex(setting => setting.Key == "LegendPosition");
        fake.Tables[3].Body[index][1] = "Bottom";

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.True(outcome.Succeeded);
        Assert.Equal("Bottom", outcome.Settings["LegendPosition"]);
    }

    [Fact]
    public void Read_iterates_one_based_body_matrices_like_live_excel()
    {
        // Live DataBodyRange.Value2 is a one-based SAFEARRAY: the R2.7 live
        // office gate crashed on matrix[0, ...] inside a 0-based-only read
        // loop, while ExcelGanttTableReader's contract fake already pins
        // Array.CreateInstance(..., [1, 1]) for the same shape. This pins
        // both halves — the config fake serves one-based matrices and the
        // reader converts them — so the bug stays a contract-test failure.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        var served = Assert.IsType<object[,]>(fake.Tables[0].BodyMock.Object.Value2);
        Assert.Equal(1, served.GetLowerBound(0));
        Assert.Equal(1, served.GetLowerBound(1));

        Assert.True(ConfigGraph.BuildReader(fake).Read().Succeeded);
    }

    [Fact]
    public void Read_accepts_live_coerced_boolean_setting_cells()
    {
        // Live probe (2026-09-22, Microsoft 365 x64): Value2 coerces the
        // string "TRUE" on write and reads back a Boolean, whose invariant
        // text is "True" — not "TRUE". The R2.7a office gate refused with
        // ValueOutOfRange until ToText normalised bool cells to the ADR-0007
        // D3 canonical "TRUE"/"FALSE" (the shape CellMatches already
        // handles). Contract fakes keep raw strings, so only an injected
        // Boolean fixture exercises the live cell shape.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        var settings = GanttCatalogues.Settings.ToList();
        fake.Tables[3].Body[settings.FindIndex(s => s.Key == "ShowTitle")][1] = true;
        fake.Tables[3].Body[settings.FindIndex(s => s.Key == "ExportIncludeLegend")][1] = false;

        var outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.True(outcome.Succeeded);
        Assert.Equal("TRUE", outcome.Settings["ShowTitle"]);
        Assert.Equal("FALSE", outcome.Settings["ExportIncludeLegend"]);
    }
    [Fact]
    public void Read_accepts_a_user_style_with_explicit_valid_capabilities()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        fake.Tables[1].Body.Add(UserStyleRow());

        Assert.True(ConfigGraph.BuildReader(fake).Read().Succeeded);
    }

    [Theory]
    [InlineData("Sideways", "Auto", "Fill")]
    [InlineData("Auto", "", "Fill")]
    [InlineData("Auto", "Sideways", "Fill")]
    [InlineData("Auto", "Auto Auto", "Fill")]
    [InlineData("Inside", "Auto", "Fill")]
    [InlineData("Auto", "Auto", "16")]
    public void Read_refuses_when_a_user_style_capability_is_invalid(
        string defaultPosition,
        string allowedPositions,
        string colourCapability)
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        object?[] userStyle = UserStyleRow();
        userStyle[11] = defaultPosition;
        userStyle[12] = allowedPositions;
        userStyle[13] = colourCapability;
        fake.Tables[1].Body.Add(userStyle);

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.ValueOutOfRange, GanttCatalogues.StylesTableName),
            ConfigGraph.BuildReader(fake).Read());
    }

    private static object?[] UserStyleRow() =>
    [
        "UserStyle",
        "User Style",
        "#112233",
        "#445566",
        "None",
        4.0,
        0.5,
        "#FFFFFF",
        0.75,
        8.0,
        0.0,
        "Inside",
        "Auto Inside",
        "Fill, Stroke",
        "Solid",
        "#FFFFFF",
    ];

    [Fact]
    public void Read_projects_a_user_style_as_renderable_formatting()
    {
        // R2.7c: a user row that validates must reach the registry with resolved
        // formatting, not capabilities only, or the resolver refuses it later.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        fake.Tables[1].Body.Add(UserStyleRow());

        ConfigReadOutcome outcome = ConfigGraph.BuildReader(fake).Read();

        Assert.True(outcome.Succeeded);
        Assert.True(outcome.Styles.TryGet("UserStyle", out GanttStyleDefinition? style));
        Assert.True(style!.HasFormatting);
        Assert.Equal("#112233", style.FillColour);
        Assert.Equal("#445566", style.StrokeColour);
        Assert.Equal("#FFFFFF", style.TextColour);
        Assert.Equal(GanttLabelPosition.Inside, style.DefaultLabelPosition);
        Assert.Equal(8, style.ActivityHeightPt);
    }

    [Theory]
    [InlineData(2, "#ff0000")]
    [InlineData(3, "112233")]
    [InlineData(7, "#GGGGGG")]
    [InlineData(2, "#11223344")]
    [InlineData(3, " #112233")]
    [InlineData(7, "#112233 ")]
    public void Read_refuses_a_user_style_with_a_malformed_resolved_colour(int column, string value)
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        object?[] userStyle = UserStyleRow();
        userStyle[column] = value;
        fake.Tables[1].Body.Add(userStyle);

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.ValueOutOfRange, GanttCatalogues.StylesTableName),
            ConfigGraph.BuildReader(fake).Read());
    }

    [Theory]
    [InlineData(5)]
    [InlineData(6)]
    [InlineData(8)]
    [InlineData(9)]
    [InlineData(10)]
    public void Read_refuses_a_user_style_with_a_negative_metric(int column)
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        object?[] userStyle = UserStyleRow();
        userStyle[column] = -1.0;
        fake.Tables[1].Body.Add(userStyle);

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.ValueOutOfRange, GanttCatalogues.StylesTableName),
            ConfigGraph.BuildReader(fake).Read());
    }

    [Fact]
    public void Read_refuses_a_user_style_with_a_non_numeric_metric()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        object?[] userStyle = UserStyleRow();
        userStyle[9] = "tall";
        fake.Tables[1].Body.Add(userStyle);

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.ValueOutOfRange, GanttCatalogues.StylesTableName),
            ConfigGraph.BuildReader(fake).Read());
    }

    [Fact]
    public void Read_refuses_a_user_style_with_an_undefined_hatch_pattern()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        object?[] userStyle = UserStyleRow();
        userStyle[4] = "Diagonalish";
        fake.Tables[1].Body.Add(userStyle);

        Assert.Equal(
            ConfigReadOutcome.Refused(ConfigReadRefusalReason.ValueOutOfRange, GanttCatalogues.StylesTableName),
            ConfigGraph.BuildReader(fake).Read());
    }
}
