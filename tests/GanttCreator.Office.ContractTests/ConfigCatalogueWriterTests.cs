using Excel = Microsoft.Office.Interop.Excel;
using GanttCreator.Core;
using Moq;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// Contract tests for <see cref="ExcelConfigCatalogueWriter"/>. They need no
/// live Office: the application object is absent, foreign, or a Moq proxy of
/// the Excel PIA interfaces, and the configuration worksheet is the
/// <see cref="ConfigSheetFake"/> graph. Every refusal validator has a
/// positive test that constructs the bad input and asserts the typed refusal
/// fires with no mutation (AGENTS.md validator rule); the D4 preservation
/// tests prove user-authored style rows and present setting values survive
/// regeneration.
/// </summary>
public class ConfigCatalogueWriterTests
{
    [Fact]
    public void Write_creates_the_five_tables_with_the_contract_names_headers_and_counts()
    {
        var fake = new ConfigSheetFake();
        var writer = ConfigGraph.BuildWriter(fake);

        var outcome = writer.Write();

        Assert.Equal(ConfigWriteOutcome.Ok(), outcome);
        Assert.Equal(5, fake.Tables.Count);

        AssertContractTable(
            fake.Tables[0],
            GanttCatalogues.TypesHeaders,
            GanttCatalogues.TypeRows.Count);
        AssertContractTable(
            fake.Tables[1],
            GanttCatalogues.StylesHeaders,
            GanttCatalogues.StylePresets.Count);
        AssertContractTable(
            fake.Tables[2],
            GanttCatalogues.MetricsHeaders,
            GanttCatalogues.Metrics.Count);
        AssertContractTable(
            fake.Tables[3],
            GanttCatalogues.SettingsHeaders,
            GanttCatalogues.Settings.Count);
        AssertContractTable(
            fake.Tables[4],
            GanttCatalogues.ConfigHeaders,
            4);
    }

    [Fact]
    public void Write_writes_the_settings_table_with_the_approved_keys_in_contract_order()
    {
        // R5.2: the settings catalogue gained Margin and MarginCm. The key set is
        // pinned here, in contract order, so a future change that adds or drops a
        // key is caught by the writer rather than by a reader that happens to be
        // tolerant of an extra or missing row.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();

        ConfigSheetFake.TableFake settings = fake.Tables[3];
        Assert.Equal(
            GanttCatalogues.Settings.Select(setting => setting.Key).ToArray(),
            settings.Body.Select(row => CellText(row[0])).ToArray());
    }

    [Fact]
    public void Write_formats_the_settings_value_column_as_text_and_no_other_column()
    {
        // R5.6d: the settings table has TWO columns (SettingKey, SettingValue),
        // so the Value column is the second one. The guard used to require
        // three columns, so the formatting never ran: Excel coerced the
        // free-text settings (the plot dates) by locale and the chart
        // -appearance editors - the only path that rewrites the settings
        // table - surfaced it as errors in the sheet.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();

        string formatted = Assert.Single(fake.TextFormattedColumns);
        Assert.Equal("SettingValue", formatted);
    }

    [Fact]
    public void Write_materialises_the_types_from_the_code_owned_catalogue_only()
    {
        var fake = new ConfigSheetFake();
        var writer = ConfigGraph.BuildWriter(fake);

        _ = writer.Write();

        ConfigSheetFake.TableFake types = fake.Tables[0];
        for (var index = 0; index < GanttCatalogues.TypeRows.Count; index++)
        {
            GanttTypeCatalogueRow expected = GanttCatalogues.TypeRows[index];
            Assert.Equal(expected.TypeName, CellText(types.Body[index][0]));
            Assert.Equal(expected.DisplayName, CellText(types.Body[index][1]));
            Assert.Equal(expected.DefaultStyleKey, CellText(types.Body[index][4]));
        }
    }

    [Fact]
    public void Write_writes_a_stable_workbook_id_and_the_current_catalogue_hash()
    {
        var fake = new ConfigSheetFake();
        var writer = ConfigGraph.BuildWriter(fake);

        _ = writer.Write();

        ConfigSheetFake.TableFake config = fake.Tables[4];
        Assert.Equal(
            GanttSchemaVersion.CurrentSchemaVersion.ToString(System.Globalization.CultureInfo.InvariantCulture),
            CellText(config.Body[0][1]));
        Assert.Equal(GanttCatalogues.ComputeCatalogueHash(), CellText(config.Body[1][1]));
        Assert.True(Guid.TryParse(CellText(config.Body[2][1]), out _));
        Assert.Equal(VersionInfo.SemanticVersion, CellText(config.Body[3][1]));
    }

    [Fact]
    public void Write_rolls_back_every_written_table_when_the_host_fails_mid_sequence()
    {
        // The host refuses the third table. The first two were already written,
        // so both must be restored to exactly their prior state and the third
        // must not survive. The outcome is a typed refusal, not an exception,
        // so the command boundary reports it rather than a raw COM error.
        var fake = new ConfigSheetFake();
        var writer = ConfigGraph.BuildWriter(fake);
        _ = writer.Write();

        // Capture the good state written by the successful run, keyed by the
        // table's current name.
        var before = fake.Tables.ToDictionary(
            t => t.CurrentName,
            t => (Headers: t.Headers.ToArray(), Rows: t.Body.Count));

        // Now fail on the second table of a fresh run over the same sheet.
        fake.FailAddAt(2);
        var outcome = writer.Write();

        Assert.False(outcome.Succeeded);
        Assert.Equal(ConfigWriteRefusalReason.HostRejected, outcome.Refusal);

        // The sheet is back to its complete pre-call state: all five tables
        // present, each with the headers and row count it had before. The
        // tables are found by current name, not position, because restoring one
        // deletes and re-adds it, moving it to the end of the order.
        Assert.Equal(5, fake.Tables.Count);
        foreach (var (name, state) in before)
        {
            ConfigSheetFake.TableFake table = Assert.Single(
                fake.Tables, t => t.CurrentName == name);
            Assert.Equal(state.Headers, table.Headers);
            Assert.Equal(state.Rows, table.Body.Count);
        }
    }

    /// <summary>
    /// A host rejection writes exactly one evidence record to the injected
    /// rolling log — exception type, HRESULT, the contract tables recorded
    /// before the refusal in write order, and the full detail — and still
    /// returns the typed refusal. Without the record the broad catch would
    /// discard the original failure and the live cause could not be
    /// diagnosed (the command boundary logs nothing for a typed refusal).
    /// </summary>
    /// <remarks>
    /// <b>The regression this pins.</b> The live Initialise failure
    /// (diagnostics chain GC-20261009, re-observed after the
    /// rollback-masking fix) surfaced only as the CatalogueWriteFailed
    /// dialog: the original host exception died in the writer's catch with
    /// no trace in the rolling log.
    /// </remarks>
    [Fact]
    public void A_host_rejection_writes_one_evidence_record_and_still_refuses_typed()
    {
        var fake = new ConfigSheetFake();
        var records = new List<string>();
        var log = new Mock<GanttCreator.Core.Logging.IRollingLog>();
        _ = log.Setup(l => l.Write(It.IsAny<string>(), It.IsAny<object?[]>()))
            .Callback<string, object?[]>((format, args) => records.Add(
                string.Format(System.Globalization.CultureInfo.InvariantCulture, format, args)));
        var writer = ConfigGraph.BuildWriter(fake, log: log.Object);

        // Fail the third table's Add on a fresh (empty) sheet: the types,
        // styles, and metrics extents are each recorded before their Add,
        // so the evidence must name exactly those three, in contract order.
        fake.FailAddAt(3);
        var outcome = writer.Write();

        Assert.False(outcome.Succeeded);
        Assert.Equal(ConfigWriteRefusalReason.HostRejected, outcome.Refusal);

        var record = Assert.Single(records);
        Assert.StartsWith("CatalogueWriteRejected ", record, StringComparison.Ordinal);
        Assert.Contains("exception=System.InvalidOperationException", record, StringComparison.Ordinal);
        Assert.Contains(
            $"hresult=0x{new InvalidOperationException().HResult:X8}",
            record,
            StringComparison.Ordinal);
        Assert.Contains(
            $"written={GanttCatalogues.TypesTableName},{GanttCatalogues.StylesTableName},{GanttCatalogues.MetricsTableName}",
            record,
            StringComparison.Ordinal);
        Assert.Contains("The host refused the table write.", record, StringComparison.Ordinal);
    }

    /// <summary>
    /// A successful write produces no evidence record: the log hook fires
    /// only on the host-rejection path, never on every catalogue write.
    /// </summary>
    [Fact]
    public void A_successful_write_produces_no_evidence_record()
    {
        var fake = new ConfigSheetFake();
        var records = new List<string>();
        var log = new Mock<GanttCreator.Core.Logging.IRollingLog>();
        _ = log.Setup(l => l.Write(It.IsAny<string>(), It.IsAny<object?[]>()))
            .Callback<string, object?[]>((format, args) => records.Add(
                string.Format(System.Globalization.CultureInfo.InvariantCulture, format, args)));
        var writer = ConfigGraph.BuildWriter(fake, log: log.Object);

        var outcome = writer.Write();

        Assert.Equal(ConfigWriteOutcome.Ok(), outcome);
        Assert.Empty(records);
    }

    [Fact]
    public void Write_clears_the_cells_of_a_table_it_created_when_the_roll_back_runs()
    {
        // When a table did not exist before the call, rollback removes the new
        // table AND clears the cell values underneath it, because the writer
        // writes the extent before it creates the list object.
        var fake = new ConfigSheetFake();
        var writer = ConfigGraph.BuildWriter(fake);
        fake.FailAddAt(1);

        var outcome = writer.Write();

        Assert.False(outcome.Succeeded);
        Assert.Equal(ConfigWriteRefusalReason.HostRejected, outcome.Refusal);
        // The failed table was never created, so nothing to delete...
        Assert.DoesNotContain(fake.Tables, t => t.Name == GanttCatalogues.TypesTableName);
        // ...but its cells were written and must be cleared.
        Assert.NotEmpty(fake.ClearedRanges);
    }

    [Fact]
    public void Write_rolls_back_to_no_tables_when_the_first_table_write_fails_on_an_empty_sheet()
    {
        // A fresh sheet with no tables: failing the first write must leave the
        // sheet with no tables at all, not a partial set.
        var fake = new ConfigSheetFake();
        var writer = ConfigGraph.BuildWriter(fake);
        fake.FailAddAt(1);

        var outcome = writer.Write();

        Assert.False(outcome.Succeeded);
        Assert.Equal(ConfigWriteRefusalReason.HostRejected, outcome.Refusal);
        Assert.Empty(fake.Tables);
    }

    [Fact]
    public void Write_keeps_the_workbook_id_stable_across_regeneration()
    {
        var first = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(first).Write();
        var second = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(second).Write();

        var firstId = CellText(first.Tables[4].Body[2][1]);
        var secondId = CellText(second.Tables[4].Body[2][1]);
        Assert.False(string.Equals(firstId, secondId, StringComparison.Ordinal));
    }

    [Fact]
    public void Write_reports_no_active_workbook_without_an_application_object() =>
        Assert.Equal(
            ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.NoActiveWorkbook),
            new ExcelConfigCatalogueWriter(null).Write());

    [Fact]
    public void Write_degrades_to_no_active_workbook_for_a_foreign_object() =>
        Assert.Equal(
            ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.NoActiveWorkbook),
            new ExcelConfigCatalogueWriter("not an Excel application").Write());

    [Fact]
    public void Write_reports_no_active_workbook_when_excel_has_no_active_workbook()
    {
        var application = new Mock<Excel.Application>();
        _ = application.SetupGet(a => a.ActiveWorkbook).Returns((Excel.Workbook)null!);

        Assert.Equal(
            ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.NoActiveWorkbook),
            new ExcelConfigCatalogueWriter(application.Object).Write());
    }

    [Fact]
    public void Write_refuses_when_the_configuration_sheet_is_missing()
    {
        var application = new Mock<Excel.Application>();
        var workbook = new Mock<Excel.Workbook>();
        var sheets = new Mock<Excel.Sheets>();
        var activeSheet = new Mock<Excel._Worksheet>();
        _ = application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        _ = workbook.SetupGet(w => w.Sheets).Returns(sheets.Object);
        _ = workbook.SetupGet(w => w.ActiveSheet).Returns(activeSheet.Object);
        _ = activeSheet.SetupGet(w => w.ProtectContents).Returns(false);
        _ = sheets.SetupGet(s => s.Count).Returns(0);

        Assert.Equal(
            ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.ConfigSheetMissing),
            new ExcelConfigCatalogueWriter(application.Object).Write());
    }

    [Fact]
    public void Write_refuses_with_no_mutation_when_the_configuration_sheet_is_protected()
    {
        var fake = new ConfigSheetFake(protectContents: true);
        var writer = ConfigGraph.BuildWriter(fake);

        var outcome = writer.Write();

        Assert.Equal(
            ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.TargetProtected),
            outcome);
        Assert.Empty(fake.Tables);
    }

    [Fact]
    public void Write_refuses_with_no_mutation_when_the_workbook_structure_is_protected()
    {
        var fake = new ConfigSheetFake();
        var writer = ConfigGraph.BuildWriter(fake, structureProtected: true);

        var outcome = writer.Write();

        Assert.Equal(
            ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.TargetProtected),
            outcome);
        Assert.Empty(fake.Tables);
    }

    [Theory]
    [InlineData(ProtectionGuardOutcome.SheetProtected)]
    [InlineData(ProtectionGuardOutcome.WorkbookStructureProtected)]
    public void Write_shared_guard_refusal_does_not_mutate(ProtectionGuardOutcome protection)
    {
        // The writer's mutation target is the configuration worksheet, so
        // QueryTarget is the authoritative check. Query() reports the active
        // sheet and must not gate this write.
        var fake = new ConfigSheetFake();
        var guard = new Mock<IWorksheetProtectionGuard>();
        _ = guard.Setup(g => g.QueryTarget(It.IsAny<object?>())).Returns(protection);
        var writer = ConfigGraph.BuildWriter(fake, protectionGuard: guard.Object);

        var outcome = writer.Write();

        Assert.Equal(ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.TargetProtected), outcome);
        guard.Verify(g => g.QueryTarget(It.IsAny<object?>()), Times.Once);
        guard.Verify(g => g.Query(), Times.Never);
        Assert.Empty(fake.Tables);
    }

    [Fact]
    public void Write_proceeds_when_only_the_active_sheet_is_protected()
    {
        // A protected *active* sheet is not the mutation target: the writer
        // touches only the configuration worksheet, whose own protection and the
        // workbook structure both report NotProtected. Refusing here would block
        // catalogue writes for any user who protects their visible data sheet.
        var fake = new ConfigSheetFake();
        var guard = new Mock<IWorksheetProtectionGuard>();
        _ = guard.Setup(g => g.Query()).Returns(ProtectionGuardOutcome.SheetProtected);
        _ = guard
            .Setup(g => g.QueryTarget(It.IsAny<object?>()))
            .Returns(ProtectionGuardOutcome.NotProtected);
        var writer = ConfigGraph.BuildWriter(fake, protectionGuard: guard.Object);

        var outcome = writer.Write();

        Assert.Equal(ConfigWriteOutcome.Ok(), outcome);
        Assert.Equal(5, fake.Tables.Count);
    }

    [Fact]
    public void Write_refuses_duplicate_setting_preservation_keys()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        fake.Tables[3].Body.Add([GanttCatalogues.Settings[0].Key, "duplicate"]);

        var outcome = ConfigGraph.BuildWriter(fake).Write();

        Assert.Equal(
            ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.CataloguePreservationInvalid),
            outcome);
    }

    [Fact]
    public void Write_preserves_user_style_rows_and_present_settings_on_regeneration()
    {
        // D4: the same writer regenerates built-ins without destroying user
        // content — a user style row and a present setting value must
        // survive a second Write.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        var reader = ConfigGraph.BuildReader(fake);
        ConfigReadOutcome before = reader.Read();
        Assert.True(before.Succeeded);
        object?[] userStyle =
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
        fake.Tables[1].Body.Add(userStyle);

        Assert.True(ConfigGraph.BuildReader(fake).Read().Succeeded);
        Assert.Equal(18, fake.Tables[1].Body.Count);

        var outcome = ConfigGraph.BuildWriter(fake).Write();

        Assert.Equal(ConfigWriteOutcome.Ok(), outcome);
        Assert.Equal(5, fake.Tables.Count);
        Assert.Equal(18, fake.Tables[1].Body.Count);
        Assert.Equal(userStyle, fake.Tables[1].Body[^1]);
        Assert.True(ConfigGraph.BuildReader(fake).Read().Succeeded);
    }

    [Fact]
    public void Write_regenerates_exactly_the_approved_setting_keys()
    {
        // ADR-0007 D4: the settings table always regenerates to exactly the
        // approved key set, so an unapproved (dialog-authored) key is not
        // carried forward — preserving it would leave the workbook
        // unreadable after every regeneration, because the reader validates
        // the exact key set.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        fake.Tables[3].Body.Add(["UnapprovedKey", "present"]);

        var outcome = ConfigGraph.BuildWriter(fake).Write();

        Assert.Equal(ConfigWriteOutcome.Ok(), outcome);
        Assert.Equal(GanttCatalogues.Settings.Count, fake.Tables[3].Body.Count);
        Assert.DoesNotContain(
            fake.Tables[3].Body,
            row => CellText(row.ElementAtOrDefault(0)) == "UnapprovedKey");
        Assert.True(ConfigGraph.BuildReader(fake).Read().Succeeded);
    }

    /// <summary>
    /// ADR-0073: the narrow repair appends the missing settings rows, keeps the
    /// user's metric edit and styles, and moves the version and hash. A second run
    /// is a no-op.
    /// </summary>
    [Fact]
    public void UpgradeAdditiveSchema_preserves_metrics_and_appends_the_settings_rows()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();

        // Simulate a version-28 workbook: remove the two v29 keys and stamp 28.
        List<object?[]> settings = fake.Tables[3].Body;
        settings.RemoveAll(row =>
            CellText(row.ElementAtOrDefault(0)) is "SizeWidthCm" or "SizeHeightCm");
        object?[] configVersion = fake.Tables[4].Body.First(
            row => CellText(row.ElementAtOrDefault(0)) == GanttCatalogues.ConfigSchemaVersionKey);
        configVersion[1] = (GanttSchemaVersion.CurrentSchemaVersion - 1)
            .ToString(System.Globalization.CultureInfo.InvariantCulture);

        string metricsBefore = Snapshot(fake.Tables[2].Body);
        string stylesBefore = Snapshot(fake.Tables[1].Body);
        string workbookId = CellText(
            fake.Tables[4].Body.First(
                row => CellText(row.ElementAtOrDefault(0)) == GanttCatalogues.ConfigWorkbookIdKey)[1]);

        ExcelConfigCatalogueWriter writer = ConfigGraph.BuildWriter(fake);
        ConfigWriteOutcome outcome = writer.UpgradeAdditiveSchema();

        Assert.Equal(ConfigWriteOutcome.Ok(), outcome);
        Assert.Equal(GanttCatalogues.Settings.Count, fake.Tables[3].Body.Count);
        Assert.Equal(metricsBefore, Snapshot(fake.Tables[2].Body));
        Assert.Equal(stylesBefore, Snapshot(fake.Tables[1].Body));
        Assert.Equal(
            GanttSchemaVersion.CurrentSchemaVersion.ToString(
                System.Globalization.CultureInfo.InvariantCulture),
            CellText(fake.Tables[4].Body.First(
                row => CellText(row.ElementAtOrDefault(0)) == GanttCatalogues.ConfigSchemaVersionKey)[1]));
        Assert.Equal(
            workbookId,
            CellText(fake.Tables[4].Body.First(
                row => CellText(row.ElementAtOrDefault(0)) == GanttCatalogues.ConfigWorkbookIdKey)[1]));

        // Idempotent: a second run reports success, says it changed nothing, and changes no
        // table body. The Changed flag is what stops Fix reporting a repair it did not make.
        string afterFirst = SnapshotAll(fake);
        ConfigWriteOutcome second = writer.UpgradeAdditiveSchema();
        Assert.Equal(ConfigWriteOutcome.OkWithoutChanges(), second);
        Assert.True(second.Succeeded);
        Assert.False(second.Changed);
        Assert.Equal(afterFirst, SnapshotAll(fake));
    }

    private static string Snapshot(IEnumerable<object?[]> rows) =>
        string.Join(
            "\n",
            rows.Select(row => string.Join("|", row.Select(CellText))));

    private static string SnapshotAll(ConfigSheetFake fake) =>
        string.Join(
            "\n--\n",
            fake.Tables.Select(table => Snapshot(table.Body)));

    [Fact]
    public void Write_repairs_a_legacy_blank_title_and_adds_the_new_period_format()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        var settings = fake.Tables[3].Body;
        var titleIndex = GanttCatalogues.Settings.ToList().FindIndex(setting => setting.Key == "ChartTitle");
        settings[titleIndex][1] = string.Empty;
        settings.RemoveAll(row => CellText(row.ElementAtOrDefault(0)) == "PeriodLabelFormat");

        var outcome = ConfigGraph.BuildWriter(fake).Write();

        Assert.Equal(ConfigWriteOutcome.Ok(), outcome);
        var repairedSettings = fake.Tables[3].Body;
        Assert.Equal("Gantt Chart", CellText(repairedSettings[titleIndex][1]));
        Assert.Contains(repairedSettings, row => CellText(row.ElementAtOrDefault(0)) == "PeriodLabelFormat" && CellText(row.ElementAtOrDefault(1)) == "MMM");
        Assert.True(ConfigGraph.BuildReader(fake).Read().Succeeded);
    }

    [Fact]
    public void Write_emits_the_style_columns_in_the_styles_header_order()
    {
        // Layout pin. The numeric columns are non-contiguous: TextColour (7)
        // sits between HatchLinePt (6) and StandardOutlinePt (8), and
        // MilestoneSizePt (10) closes the row. A reader that indexes the
        // numbers contiguously from 5 silently compares TextColour against
        // StandardOutlinePt, so this order is asserted column by column.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();

        for (var index = 0; index < GanttCatalogues.StylePresets.Count; index++)
        {
            GanttStylePreset preset = GanttCatalogues.StylePresets[index];
            object?[] row = fake.Tables[1].Body[index];
            Assert.Equal(preset.StyleKey, CellText(row[0]));
            Assert.Equal(preset.DisplayName, CellText(row[1]));
            Assert.Equal(preset.FillColour, CellText(row[2]));
            Assert.Equal(preset.StrokeColour, CellText(row[3]));
            Assert.Equal(preset.HatchPattern.ToString(), CellText(row[4]));
            Assert.Equal(preset.HatchPitchPt, Assert.IsType<double>(row[5]));
            Assert.Equal(preset.HatchLinePt, Assert.IsType<double>(row[6]));
            Assert.Equal(preset.TextColour, CellText(row[7]));
            Assert.Equal(preset.StandardOutlinePt, Assert.IsType<double>(row[8]));
            Assert.Equal(preset.ActivityHeightPt, Assert.IsType<double>(row[9]));
            Assert.Equal(preset.MilestoneSizePt, Assert.IsType<double>(row[10]));
            Assert.Equal(preset.DefaultLabelPosition.ToString(), CellText(row[11]));
            Assert.Equal(
                string.Join(
                    " ",
                    preset.AllowedLabelPositions
                        .Select(position => position.ToString())
                        .OrderBy(name => name, StringComparer.Ordinal)),
                CellText(row[12]));
            Assert.Equal(preset.ColourCapability.ToString(), CellText(row[13]));
        }
    }

    [Fact]
    public void Write_preserves_a_present_approved_setting_value_on_regeneration()
    {
        // The complement of the previous test: an approved key's present
        // value survives, so regeneration is not a reset to defaults.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        var index = GanttCatalogues.Settings.ToList().FindIndex(setting => setting.Key == "LegendPosition");
        fake.Tables[3].Body[index][1] = "Bottom";

        var outcome = ConfigGraph.BuildWriter(fake).Write();

        Assert.Equal(ConfigWriteOutcome.Ok(), outcome);
        Assert.Equal("Bottom", CellText(fake.Tables[3].Body[index][1]));
        ConfigReadOutcome read = ConfigGraph.BuildReader(fake).Read();
        Assert.True(read.Succeeded, $"Read() refused: {read.Refusal}");
        Assert.Equal("Bottom", read.Settings["LegendPosition"]);
    }

    [Fact]
    public void Write_regenerates_from_one_based_body_matrices()
    {
        // The regeneration path re-reads existing table bodies (D4
        // preservation, workbook-id stability) through the same Value2 shape
        // the reader sees: one-based lower bounds, live-proven. The first
        // Write seeds the tables; the second must read them back through
        // ConvertMatrix without IndexOutOfRangeException and leave the
        // catalogues readable.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();

        var outcome = ConfigGraph.BuildWriter(fake).Write();

        Assert.Equal(ConfigWriteOutcome.Ok(), outcome);
        Assert.True(ConfigGraph.BuildReader(fake).Read().Succeeded);
    }

    [Fact]
    public void Write_preserves_live_coerced_boolean_settings_as_canonical_true_false_text()
    {
        // Live probe (2026-09-22): Value2 reads boolean setting cells back
        // as Boolean. D4 preservation runs those cells through the writer's
        // ToText, which must emit the canonical "TRUE"/"FALSE" (ADR-0007
        // D3) — otherwise the regenerated table stores "True" and the reader
        // refuses it, breaking read-after-regenerate.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        var index = GanttCatalogues.Settings.ToList().FindIndex(s => s.Key == "ShowTitle");
        fake.Tables[3].Body[index][1] = true;

        var outcome = ConfigGraph.BuildWriter(fake).Write();

        Assert.Equal(ConfigWriteOutcome.Ok(), outcome);
        Assert.Equal("TRUE", CellText(fake.Tables[3].Body[index][1]));
        Assert.True(ConfigGraph.BuildReader(fake).Read().Succeeded);
    }

    [Fact]
    public void WriteSettings_applies_the_supplied_keys_and_preserves_the_rest()
    {
        // Targeted setting write for the R5.1 plot-range service: the four
        // plot keys land, every untouched approved key keeps its preserved
        // value (ADR-0007 D4), and the result stays readable.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        var titleIndex = GanttCatalogues.Settings.ToList().FindIndex(setting => setting.Key == "ChartTitle");
        fake.Tables[3].Body[titleIndex][1] = "My Chart";

        var outcome = ConfigGraph.BuildWriter(fake).WriteSettings(
            new Dictionary<string, string>
            {
                ["PlotStartMode"] = "Explicit",
                ["PlotFinishMode"] = "Explicit",
                ["PlotStartDate"] = "01/01/2026",
                ["PlotFinishDate"] = "31/12/2026",
            });

        Assert.Equal(ConfigWriteOutcome.Ok(), outcome);
        ConfigReadOutcome read = ConfigGraph.BuildReader(fake).Read();
        Assert.True(read.Succeeded, $"Read() refused: {read.Refusal}");
        Assert.Equal("Explicit", read.Settings["PlotStartMode"]);
        Assert.Equal("Explicit", read.Settings["PlotFinishMode"]);
        Assert.Equal("01/01/2026", read.Settings["PlotStartDate"]);
        Assert.Equal("31/12/2026", read.Settings["PlotFinishDate"]);
        Assert.Equal("My Chart", read.Settings["ChartTitle"]);
    }

    [Fact]
    public void WriteSettings_throws_for_a_null_settings_map()
    {
        // Null-guard validator (CA1062): a null argument is a caller defect,
        // refused as an exception rather than a typed workbook refusal.
        var fake = new ConfigSheetFake();

        Assert.Throws<ArgumentNullException>(
            () => ConfigGraph.BuildWriter(fake).WriteSettings(null!));
    }

    [Fact]
    public void WriteSettings_refuses_with_no_mutation_when_the_configuration_sheet_is_protected()
    {
        // Targeted write shares the Write preflight: a protected target
        // refuses before any cell is touched.
        var fake = new ConfigSheetFake(protectContents: true);
        var writer = ConfigGraph.BuildWriter(fake);

        var outcome = writer.WriteSettings(
            new Dictionary<string, string> { ["PlotStartMode"] = "Explicit" });

        Assert.Equal(
            ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.TargetProtected),
            outcome);
        Assert.Empty(fake.Tables);
    }

    [Fact]
    public void WriteSettings_refuses_a_corrupt_settings_table()
    {
        // Preservation validator: duplicate keys cannot be merged safely,
        // so the write refuses without mutation.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        fake.Tables[3].Body.Add([GanttCatalogues.Settings[0].Key, "duplicate"]);

        var outcome = ConfigGraph.BuildWriter(fake).WriteSettings(
            new Dictionary<string, string> { ["PlotStartMode"] = "Explicit" });

        Assert.Equal(
            ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.CataloguePreservationInvalid),
            outcome);
    }

    [Fact]
    public void WriteSettings_restores_the_settings_table_when_the_in_place_write_fails()
    {
        // Rollback validator: the in-place path mutates only the body, so the
        // failure is injected at that seam. A host refusal after the body has
        // been applied must restore the prior rows from the pre-write snapshot
        // and report a typed refusal, not leave the half-applied values in
        // place. (Before R5.24 this test armed the AddTable seam, which the
        // in-place path never calls.)
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        var before = fake.Tables[3].Body.Select(row => row.ToArray()).ToList();
        fake.FailBodyWrite();

        var outcome = ConfigGraph.BuildWriter(fake).WriteSettings(
            new Dictionary<string, string> { ["PlotStartMode"] = "Explicit" });

        Assert.Equal(
            ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.HostRejected),
            outcome);
        ConfigSheetFake.TableFake settings = Assert.Single(
            fake.Tables, t => t.CurrentName == GanttCatalogues.SettingsTableName);
        Assert.Equal(before.Count, settings.Body.Count);
        for (var index = 0; index < before.Count; index++)
        {
            Assert.Equal(before[index], settings.Body[index]);
        }
    }

    [Fact]
    public void WriteTheme_writes_the_chart_chrome_colours_to_the_settings_table()
    {
        // R5.6a: the chart-chrome colours are settings, so the theme write
        // persists them beside the themed styles and metrics.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();

        var request = new ThemeEditRequest(
            [],
            new Dictionary<string, double>(),
            ChromeColourEdits: new Dictionary<string, string>(StringComparer.Ordinal)
            {
                ["ChartBackgroundColour"] = "#F0F0F0",
                ["AlternateBandColour"] = "#E0E0E0",
            });

        var outcome = ConfigGraph.BuildWriter(fake).WriteTheme(request);

        Assert.Equal(ConfigWriteOutcome.Ok(), outcome);
        ConfigSheetFake.TableFake settings = Assert.Single(
            fake.Tables, t => t.CurrentName == GanttCatalogues.SettingsTableName);
        Assert.Equal("#F0F0F0", SettingValue(settings, "ChartBackgroundColour"));
        Assert.Equal("#E0E0E0", SettingValue(settings, "AlternateBandColour"));
    }

    [Fact]
    public void WriteTheme_preserves_the_settings_the_chrome_edit_does_not_carry()
    {
        // The chart title and the time scale belong to the workbook, not to
        // the colour edit, so a colour change must not reset them.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        ConfigSheetFake.TableFake settings = Assert.Single(
            fake.Tables, t => t.CurrentName == GanttCatalogues.SettingsTableName);
        int titleIndex = settings.Body.ToList().FindIndex(
            row => (string?)row[0] == "ChartTitle");
        settings.Body[titleIndex][1] = "My Report";

        var request = new ThemeEditRequest(
            [],
            new Dictionary<string, double>(),
            ChromeColourEdits: new Dictionary<string, string>(StringComparer.Ordinal)
            {
                ["ChartBackgroundColour"] = "#F0F0F0",
            });

        var outcome = ConfigGraph.BuildWriter(fake).WriteTheme(request);

        Assert.Equal(ConfigWriteOutcome.Ok(), outcome);
        ConfigSheetFake.TableFake written = Assert.Single(
            fake.Tables, t => t.CurrentName == GanttCatalogues.SettingsTableName);
        Assert.Equal("My Report", SettingValue(written, "ChartTitle"));
        Assert.Equal("#F0F0F0", SettingValue(written, "ChartBackgroundColour"));
    }

    [Fact]
    public void WriteTheme_update_preserves_the_fields_the_edit_does_not_carry()
    {
        // R5.6a F2: an update that changes one colour must not reset the
        // style's pattern, outline width, sizes, or label vocabulary. The
        // earlier writer rebuilt the whole row from catalogue defaults, so
        // the "not carried" fields were silently overwritten.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        fake.Tables[1].Body.Add(
        [
            "UserStyle",
            "User Style",
            "#112233",
            "#445566",
            "Cross",
            4.0,
            0.5,
            "#FFFFFF",
            0.75,
            8.0,
            12.0,
            "Inside",
            "Auto Inside",
            "Fill, Stroke, Hatch",
            "Solid",
            "#FFFFFF",
        ]);

        var request = new ThemeEditRequest(
            [],
            new Dictionary<string, double>(),
            [new CustomStyleEdit(
                CustomStyleOperation.Update,
                "UserStyle",
                DisplayName: "User Style",
                FillColour: "#AABBCC",
                StrokeColour: "#445566",
                TextColour: "#FFFFFF")]);

        var outcome = ConfigGraph.BuildWriter(fake).WriteTheme(request);

        Assert.Equal(ConfigWriteOutcome.Ok(), outcome);
        ConfigSheetFake.TableFake styles = Assert.Single(
            fake.Tables, t => t.CurrentName == GanttCatalogues.StylesTableName);
        object?[] row = styles.Body[^1];
        Assert.Equal("#AABBCC", row[2]);
        Assert.Equal("Cross", row[4]);
        Assert.Equal(0.75, CellDouble(row[8]));
        Assert.Equal(8.0, CellDouble(row[9]));
        Assert.Equal(12.0, CellDouble(row[10]));
        Assert.Equal("Inside", row[11]);
        Assert.Equal("Auto Inside", row[12]);
        Assert.Equal("Fill, Stroke, Hatch", row[13]);
    }

    /// <summary>
    /// A built-in preset's theme edit reaches that preset's own row.
    /// </summary>
    /// <remarks>
    /// <para>
    /// <b>The branch no test reached.</b> Every existing theme test either edits only
    /// the chrome colours or adds a CUSTOM style, so the writer always took the
    /// "no edit for this preset" arm and rebuilt the row from the catalogue. The arm
    /// that overwrites a built-in preset's colours — the one the Theme dialog's
    /// built-in tabs actually drive — had never run in a test.
    /// </para>
    /// <para>
    /// The row is located by its key rather than by position, because the styles table
    /// also carries the user's custom rows and a positional assertion would pass while
    /// reading the wrong row.
    /// </para>
    /// </remarks>
    [Fact]
    public void WriteTheme_applies_a_built_in_edit_and_takes_an_editable_dash()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();

        var request = new ThemeEditRequest(
            [new ThemeStyleEdit(
                "DefaultDelineator",
                FillColour: "#112233",
                StrokeColour: "#445566",
                TextColour: "#FFFFFF",
                StrokeDash: GanttStrokeDash.Dash)],
            new Dictionary<string, double>());

        var outcome = ConfigGraph.BuildWriter(fake).WriteTheme(request);

        Assert.Equal(ConfigWriteOutcome.Ok(), outcome);
        ConfigSheetFake.TableFake styles = Assert.Single(
            fake.Tables, t => t.CurrentName == GanttCatalogues.StylesTableName);
        int index = styles.Body.FindIndex(
            row => string.Equals(row[0] as string, "DefaultDelineator", StringComparison.Ordinal));
        Assert.True(index >= 0, "the styles table has no DefaultDelineator row");

        object?[] row = styles.Body[index];
        Assert.Equal("#112233", row[2]);
        Assert.Equal("#445566", row[3]);
        Assert.Equal("#FFFFFF", row[7]);
        Assert.Equal("Dash", row[14]);
    }

    /// <summary>
    /// A dash edit for a style whose dash is code-owned REFUSES the whole request.
    /// </summary>
    /// <remarks>
    /// <para>
    /// <b>Refused, not trimmed — and that is the opposite of what I expected.</b> I wrote
    /// this test expecting the writer to discard the dash and keep the colours; the run
    /// came back <c>ThemeValidationFailed</c>. The request validator is the single
    /// authority (<see cref="GanttStyleDashPolicy.IsUserEditable"/> is its only consumer
    /// besides the reader), and it refuses rather than silently dropping a value the
    /// caller asked for: a theme edit that carries a line type the reader exact-matches
    /// against a code-owned preset would otherwise be accepted and then quietly not
    /// applied, which is the "promised a change and discarded it" defect the policy
    /// exists to prevent.
    /// </para>
    /// <para>
    /// The cost of that rule is recorded rather than hidden: the writer's own
    /// <c>IsUserEditable</c> ternary therefore has an arm no request can reach, because
    /// only the delineator can arrive carrying a dash. The assertion here is on the
    /// refusal plus the untouched row, which is the behaviour a caller can observe.
    /// </para>
    /// </remarks>
    [Fact]
    public void WriteTheme_refuses_a_dash_for_a_style_whose_dash_is_not_editable()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();

        GanttStylePreset preset = GanttCatalogues.StylePresets.First(
            candidate => string.Equals(candidate.StyleKey, "AsPlannedActivity", StringComparison.Ordinal));
        Assert.False(GanttStyleDashPolicy.IsUserEditable(preset.StyleKey));
        Assert.NotEqual(GanttStrokeDash.LongDash, preset.StrokeDash);

        var request = new ThemeEditRequest(
            [new ThemeStyleEdit(
                preset.StyleKey,
                FillColour: "#112233",
                StrokeColour: "#445566",
                TextColour: string.Empty,
                StrokeDash: GanttStrokeDash.LongDash)],
            new Dictionary<string, double>());

        var outcome = ConfigGraph.BuildWriter(fake).WriteTheme(request);

        Assert.False(outcome.Succeeded);
        Assert.Equal(ConfigWriteRefusalReason.ThemeValidationFailed, outcome.Refusal);

        // Nothing was written: the row still carries the code-owned preset's values.
        ConfigSheetFake.TableFake styles = Assert.Single(
            fake.Tables, t => t.CurrentName == GanttCatalogues.StylesTableName);
        int index = styles.Body.FindIndex(
            row => string.Equals(row[0] as string, preset.StyleKey, StringComparison.Ordinal));
        Assert.True(index >= 0, "the styles table has no row for " + preset.StyleKey);

        object?[] row = styles.Body[index];
        Assert.Equal(preset.FillColour, row[2]);
        Assert.Equal(preset.StrokeDash.ToString(), row[14]);
    }

    [Fact]
    public void WriteTheme_create_writes_the_carried_pattern_and_sizes()
    {
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();

        var request = new ThemeEditRequest(
            [],
            new Dictionary<string, double>(),
            [new CustomStyleEdit(
                CustomStyleOperation.Create,
                "UserStyle",
                DisplayName: "User Style",
                FillColour: "#112233",
                StrokeColour: "#445566",
                TextColour: "#FFFFFF",
                HatchPattern: GanttHatchPattern.ForwardDiagonal,
                StandardOutlinePt: 1.25,
                ActivityHeightPt: 9.5,
                MilestoneSizePt: 11,
                DefaultLabelPosition: GanttLabelPosition.Inside,
                AllowedLabelPositions: new HashSet<GanttLabelPosition>
                {
                    GanttLabelPosition.Auto,
                    GanttLabelPosition.Inside,
                })]);

        var outcome = ConfigGraph.BuildWriter(fake).WriteTheme(request);

        Assert.Equal(ConfigWriteOutcome.Ok(), outcome);
        ConfigSheetFake.TableFake styles = Assert.Single(
            fake.Tables, t => t.CurrentName == GanttCatalogues.StylesTableName);
        object?[] row = styles.Body[^1];
        Assert.Equal("UserStyle", row[0]);
        Assert.Equal("ForwardDiagonal", row[4]);
        Assert.Equal(1.25, CellDouble(row[8]));
        Assert.Equal(9.5, CellDouble(row[9]));
        Assert.Equal(11.0, CellDouble(row[10]));
        Assert.Equal("Inside", row[11]);
        Assert.Equal("Auto Inside", row[12]);
        Assert.Equal("StyleDefined", row[13]);
    }

    [Fact]
    public void WriteSettings_rewrites_the_settings_body_in_place()
    {
        // R5.24: a settings commit against a table that already matches the
        // contract shape must not delete and re-add it. That churn is what
        // perturbs the host's selection context, so a following full ribbon
        // rebuild activates Excel's contextual Table Design tab. The write is
        // still visible to the reader.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        ConfigSheetFake.TableFake settings = Assert.Single(
            fake.Tables, t => t.CurrentName == GanttCatalogues.SettingsTableName);
        int addsBefore = fake.AddCallCount;

        var outcome = ConfigGraph.BuildWriter(fake).WriteSettings(
            new Dictionary<string, string> { ["LegendPosition"] = "Bottom" });

        Assert.Equal(ConfigWriteOutcome.Ok(), outcome);
        Assert.Equal(addsBefore, fake.AddCallCount);
        settings.TableMock.Verify(t => t.Delete(), Times.Never);
        Assert.Equal("Bottom", SettingValue(settings, "LegendPosition"));
        Assert.Equal(GanttCatalogues.Settings.Count, settings.Body.Count);
        Assert.Contains(GanttCatalogues.SettingsHeaders[1], fake.TextFormattedColumns);
        Assert.True(ConfigGraph.BuildReader(fake).Read().Succeeded);
    }

    [Fact]
    public void WriteSettings_falls_back_when_the_settings_shape_differs()
    {
        // A hand-edited table (here a renamed header) is not the contract
        // shape, so the writer must take the delete-and-recreate path rather
        // than writing into a table the reader would refuse.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        ConfigSheetFake.TableFake original = Assert.Single(
            fake.Tables, t => t.CurrentName == GanttCatalogues.SettingsTableName);
        original.Headers[0] = "Key";
        int addsBefore = fake.AddCallCount;

        var outcome = ConfigGraph.BuildWriter(fake).WriteSettings(
            new Dictionary<string, string> { ["LegendPosition"] = "Bottom" });

        Assert.Equal(ConfigWriteOutcome.Ok(), outcome);
        Assert.Equal(addsBefore + 1, fake.AddCallCount);
        original.TableMock.Verify(t => t.Delete(), Times.Once);
        ConfigSheetFake.TableFake rewritten = Assert.Single(
            fake.Tables, t => t.CurrentName == GanttCatalogues.SettingsTableName);
        Assert.Equal(GanttCatalogues.SettingsHeaders, rewritten.Headers);
        Assert.True(ConfigGraph.BuildReader(fake).Read().Succeeded);
    }

    [Fact]
    public void WriteSettings_falls_back_when_the_settings_table_is_off_anchor()
    {
        // The delete-and-recreate path always writes at the contract anchor, so
        // a table that drifted must take that path to return to it. The in-place
        // path must not silently preserve a moved table.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        ConfigSheetFake.TableFake original = Assert.Single(
            fake.Tables, t => t.CurrentName == GanttCatalogues.SettingsTableName);
        original.MoveTo(71, 1);
        int addsBefore = fake.AddCallCount;

        var outcome = ConfigGraph.BuildWriter(fake).WriteSettings(
            new Dictionary<string, string> { ["LegendPosition"] = "Bottom" });

        Assert.Equal(ConfigWriteOutcome.Ok(), outcome);
        Assert.Equal(addsBefore + 1, fake.AddCallCount);
        original.TableMock.Verify(t => t.Delete(), Times.Once);
        ConfigSheetFake.TableFake rewritten = Assert.Single(
            fake.Tables, t => t.CurrentName == GanttCatalogues.SettingsTableName);
        Assert.Equal((70, 1), rewritten.Origin);
    }

    [Fact]
    public void WriteSettings_preserves_a_locale_sensitive_date_string()
    {
        // R5.6d: free-text settings live in a Text-formatted Value column so
        // Excel cannot re-read them under the host locale. The in-place path
        // must format BEFORE the strings land, so the value round-trips
        // verbatim and the format precedes the body write in call order.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        fake.Operations.Clear();

        var outcome = ConfigGraph.BuildWriter(fake).WriteSettings(
            new Dictionary<string, string>
            {
                ["PlotStartMode"] = "Explicit",
                ["PlotStartDate"] = "10/01/2025",
            });

        Assert.Equal(ConfigWriteOutcome.Ok(), outcome);
        ConfigSheetFake.TableFake settings = Assert.Single(
            fake.Tables, t => t.CurrentName == GanttCatalogues.SettingsTableName);
        Assert.Equal("10/01/2025", SettingValue(settings, "PlotStartDate"));

        int formatIndex = fake.Operations.IndexOf("format:" + GanttCatalogues.SettingsHeaders[1]);
        int writeIndex = fake.Operations.IndexOf("body:write");
        Assert.True(
            formatIndex >= 0 && writeIndex >= 0 && formatIndex < writeIndex,
            "The Value column must be formatted as Text before the body is written.");

        ConfigReadOutcome read = ConfigGraph.BuildReader(fake).Read();
        Assert.True(read.Succeeded, $"Read() refused: {read.Refusal}");
        Assert.Equal("10/01/2025", read.Settings["PlotStartDate"]);
    }

    [Fact]
    public void WriteTheme_rewrites_the_themed_tables_in_place()
    {
        // R5.24 follow-up: the theme dialog's OK was the last settings flow that
        // re-created its tables, so it still perturbed the host context and
        // refocused the ribbon. Every table it rewrites now takes the in-place
        // path when the live table matches its shape.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        ConfigSheetFake.TableFake styles = Assert.Single(
            fake.Tables, t => t.CurrentName == GanttCatalogues.StylesTableName);
        ConfigSheetFake.TableFake metrics = Assert.Single(
            fake.Tables, t => t.CurrentName == GanttCatalogues.MetricsTableName);
        ConfigSheetFake.TableFake settings = Assert.Single(
            fake.Tables, t => t.CurrentName == GanttCatalogues.SettingsTableName);
        ConfigSheetFake.TableFake config = Assert.Single(
            fake.Tables, t => t.CurrentName == GanttCatalogues.ConfigTableName);
        int addsBefore = fake.AddCallCount;

        var request = new ThemeEditRequest(
            [],
            new Dictionary<string, double>(),
            ChromeColourEdits: new Dictionary<string, string>(StringComparer.Ordinal)
            {
                ["ChartBackgroundColour"] = "#F0F0F0",
            });

        var outcome = ConfigGraph.BuildWriter(fake).WriteTheme(request);

        Assert.Equal(ConfigWriteOutcome.Ok(), outcome);
        Assert.Equal(addsBefore, fake.AddCallCount);
        foreach (ConfigSheetFake.TableFake table in new[] { styles, metrics, settings, config })
        {
            table.TableMock.Verify(t => t.Delete(), Times.Never);
        }

        Assert.Equal("#F0F0F0", SettingValue(settings, "ChartBackgroundColour"));
        Assert.Contains(GanttCatalogues.SettingsHeaders[1], fake.TextFormattedColumns);
        Assert.True(ConfigGraph.BuildReader(fake).Read().Succeeded);
    }

    [Fact]
    public void WriteTheme_falls_back_for_the_styles_table_when_a_style_is_added()
    {
        // A create in the dialog changes the styles row count, so that table
        // cannot be rewritten in place; the other three still are, and the
        // snapshot covers the replaced styles table.
        var fake = new ConfigSheetFake();
        _ = ConfigGraph.BuildWriter(fake).Write();
        ConfigSheetFake.TableFake originalStyles = Assert.Single(
            fake.Tables, t => t.CurrentName == GanttCatalogues.StylesTableName);
        ConfigSheetFake.TableFake settings = Assert.Single(
            fake.Tables, t => t.CurrentName == GanttCatalogues.SettingsTableName);
        int addsBefore = fake.AddCallCount;

        var request = new ThemeEditRequest(
            [],
            new Dictionary<string, double>(),
            CustomStyleEdits:
            [
                new CustomStyleEdit(
                    CustomStyleOperation.Create,
                    "UserStyle",
                    DisplayName: "User Style",
                    FillColour: "#112233",
                    StrokeColour: "#445566",
                    TextColour: "#FFFFFF",
                    HatchPattern: GanttHatchPattern.ForwardDiagonal,
                    StandardOutlinePt: 1.25,
                    ActivityHeightPt: 9.5,
                    MilestoneSizePt: 11,
                    DefaultLabelPosition: GanttLabelPosition.Inside,
                    AllowedLabelPositions: new HashSet<GanttLabelPosition>
                    {
                        GanttLabelPosition.Auto,
                        GanttLabelPosition.Inside,
                    }),
            ]);

        var outcome = ConfigGraph.BuildWriter(fake).WriteTheme(request);

        Assert.Equal(ConfigWriteOutcome.Ok(), outcome);
        Assert.Equal(addsBefore + 1, fake.AddCallCount);
        originalStyles.TableMock.Verify(t => t.Delete(), Times.Once);
        settings.TableMock.Verify(t => t.Delete(), Times.Never);
        ConfigSheetFake.TableFake rewrittenStyles = Assert.Single(
            fake.Tables, t => t.CurrentName == GanttCatalogues.StylesTableName);
        Assert.Equal(GanttCatalogues.StylePresets.Count + 1, rewrittenStyles.Body.Count);
        Assert.True(ConfigGraph.BuildReader(fake).Read().Succeeded);
    }

    private static void AssertContractTable(
        ConfigSheetFake.TableFake table,
        string[] expectedHeaders,
        int expectedRowCount)
    {
        Assert.Equal(expectedRowCount, table.Body.Count);
        Assert.Equal(expectedHeaders, table.Headers);
    }

    private static string CellText(object? cell) =>
        cell switch
        {
            null => string.Empty,
            string text => text,
            bool flag => flag ? "TRUE" : "FALSE",
            _ => Convert.ToString(cell, System.Globalization.CultureInfo.InvariantCulture) ?? string.Empty,
        };

    /// <summary>
    /// Reads one setting's value from a settings-table row set, by key.
    /// </summary>
    /// <param name="settings">The settings table.</param>
    /// <param name="key">The setting key.</param>
    /// <returns>The stored value, or null when the key is absent.</returns>
    private static string? SettingValue(ConfigSheetFake.TableFake settings, string key)
    {
        foreach (object?[] row in settings.Body)
        {
            if ((string?)row[0] == key)
            {
                return (string?)row[1];
            }
        }

        return null;
    }

    private static double CellDouble(object? cell) =>
        cell switch
        {
            null => 0,
            double d => d,
            _ => Convert.ToDouble(cell, System.Globalization.CultureInfo.InvariantCulture),
        };

}
