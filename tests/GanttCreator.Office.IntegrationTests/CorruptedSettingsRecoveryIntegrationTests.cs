using System.Globalization;
using System.Linq;
using Excel = Microsoft.Office.Interop.Excel;
using GanttCreator.Core;
using GanttCreator.Core.ConfigIntegrity;
using GanttCreator.Office;
using Xunit.Abstractions;

namespace GanttCreator.Office.IntegrationTests;

/// <summary>
/// Live-Excel proof for the R9.3 recovery matrix: a refusal changes nothing, and a
/// repair changes only the configuration worksheet.
/// </summary>
/// <remarks>
/// Every case captures the whole workbook before and after the operation. The refusal
/// cases compare the full snapshot; the repair cases compare every visible worksheet and
/// deliberately ignore the configuration worksheet's catalogue cells, defined names and
/// visibility, which are the only things a repair may touch.
/// </remarks>
public class CorruptedSettingsRecoveryIntegrationTests(ITestOutputHelper output)
{
    private readonly ITestOutputHelper _output = output;

    private static string XllPath => OfficeFixtureTests.ResolvePackedXllPath();

    [Trait("Category", "OfficeIntegration")]
    [Fact]
    public async Task A_corrupt_catalogue_is_repaired_without_touching_visible_data()
    {
        var harness = new Harness();
        try
        {
            await harness.StartAsync().ConfigureAwait(true);

            Excel.Worksheet config = FindSheet(harness.Workbook, GanttWorkbookContract.ConfigSheetName);
            Excel.ListObject types = config.ListObjects[GanttCatalogues.TypesTableName];
            types.ListColumns[1].Name = "RenamedTypeColumn";
            WorksheetSnapshot damaged = harness.Capture();

            ConfigIntegrityPlan plan = harness.Check();
            _output.WriteLine($"Findings: {Describe(plan)}");
            Assert.Contains(
                plan.Findings,
                finding => finding.Kind == ConfigIntegrityFindingKind.CatalogueTableCorrupt
                    && string.Equals(finding.TableName, GanttCatalogues.TypesTableName, StringComparison.Ordinal));
            Assert.Empty(plan.RefusedFindings);

            ConfigRepairOutcome outcome = harness.Repair(plan, confirmed: true);
            Assert.Null(outcome.Refusal);
            Assert.True(new ExcelConfigCatalogueReader(harness.Excel).Read().Succeeded);
            WorksheetSnapshotReader.AssertVisibleDataEqual(damaged, harness.Capture());
        }
        finally
        {
            await harness.DisposeAsync().ConfigureAwait(true);
        }
    }

    [Trait("Category", "OfficeIntegration")]
    [Fact]
    public async Task A_newer_schema_refuses_with_zero_mutations_and_an_identical_snapshot()
    {
        var harness = new Harness();
        try
        {
            await harness.StartAsync().ConfigureAwait(true);

            Excel.Worksheet config = FindSheet(harness.Workbook, GanttWorkbookContract.ConfigSheetName);
            SetConfigValue(
                config.ListObjects[GanttCatalogues.ConfigTableName],
                GanttCatalogues.ConfigSchemaVersionKey,
                (GanttSchemaVersion.CurrentSchemaVersion + 1).ToString(CultureInfo.InvariantCulture));
            WorksheetSnapshot damaged = harness.Capture();

            ConfigIntegrityPlan plan = harness.Check();
            _output.WriteLine($"Findings: {Describe(plan)}");
            Assert.Contains(plan.RefusedFindings, finding => finding.Kind == ConfigIntegrityFindingKind.SchemaVersionNewer);

            ConfigRepairOutcome outcome = harness.Repair(plan, confirmed: true);
            Assert.Equal(ConfigRepairRefusalReason.PlanRefused, outcome.Refusal);
            WorksheetSnapshotReader.AssertEqual(damaged, harness.Capture());
        }
        finally
        {
            await harness.DisposeAsync().ConfigureAwait(true);
        }
    }

    [Trait("Category", "OfficeIntegration")]
    [Fact]
    public async Task Schedule_data_on_the_config_sheet_refuses_with_zero_mutations()
    {
        var harness = new Harness();
        try
        {
            await harness.StartAsync().ConfigureAwait(true);

            Excel.Worksheet config = FindSheet(harness.Workbook, GanttWorkbookContract.ConfigSheetName);
            Excel.Range strayRange = config.Range["Z1:AA2"];
            strayRange.Cells[1, 1].Value2 = "Stray";
            strayRange.Cells[1, 2].Value2 = "Data";
            strayRange.Cells[2, 1].Value2 = "a";
            strayRange.Cells[2, 2].Value2 = "b";
            Excel.ListObject stray = config.ListObjects.Add(
                Excel.XlListObjectSourceType.xlSrcRange,
                strayRange,
                Type.Missing,
                Excel.XlYesNoGuess.xlYes);
            stray.Name = "tblSchedule";
            WorksheetSnapshot damaged = harness.Capture();

            ConfigIntegrityPlan plan = harness.Check();
            _output.WriteLine($"Findings: {Describe(plan)}");
            Assert.Contains(
                plan.RefusedFindings,
                finding => finding.Kind == ConfigIntegrityFindingKind.ScheduleDataOnConfig
                    && string.Equals(finding.TableName, "tblSchedule", StringComparison.Ordinal));

            ConfigRepairOutcome outcome = harness.Repair(plan, confirmed: true);
            Assert.Equal(ConfigRepairRefusalReason.PlanRefused, outcome.Refusal);
            WorksheetSnapshotReader.AssertEqual(damaged, harness.Capture());
        }
        finally
        {
            await harness.DisposeAsync().ConfigureAwait(true);
        }
    }

    [Trait("Category", "OfficeIntegration")]
    [Fact]
    public async Task A_data_table_on_an_unexpected_sheet_refuses_with_zero_mutations()
    {
        var harness = new Harness();
        try
        {
            await harness.StartAsync().ConfigureAwait(true);

            // The walk finds the first contract table in sheet order. Renaming the chart
            // sheet removes its label and leaves the default chart without a ChartId, so
            // the located table sits on a sheet that is not a chart sheet.
            Excel.Worksheet gantt = FindSheet(harness.Workbook, GanttWorkbookContract.GanttSheetLabel);
            gantt.Name = "Scratch";
            WorksheetSnapshot damaged = harness.Capture();

            ConfigIntegrityPlan plan = harness.Check();
            _output.WriteLine($"Findings: {Describe(plan)}");
            Assert.Contains(
                plan.RefusedFindings,
                finding => finding.Kind == ConfigIntegrityFindingKind.DataTableOnUnexpectedSheet);

            ConfigRepairOutcome outcome = harness.Repair(plan, confirmed: true);
            Assert.Equal(ConfigRepairRefusalReason.PlanRefused, outcome.Refusal);
            WorksheetSnapshotReader.AssertEqual(damaged, harness.Capture());
        }
        finally
        {
            await harness.DisposeAsync().ConfigureAwait(true);
        }
    }

    [Trait("Category", "OfficeIntegration")]
    [Fact]
    public async Task An_older_structural_schema_repairs_only_after_confirmation()
    {
        var harness = new Harness();
        try
        {
            await harness.StartAsync().ConfigureAwait(true);

            Excel.Worksheet config = FindSheet(harness.Workbook, GanttWorkbookContract.ConfigSheetName);
            Excel.ListObject settings = config.ListObjects[GanttCatalogues.SettingsTableName];
            // Remove a MIDDLE row, so the stored keys are not a prefix of the catalogue and
            // the narrow additive upgrade cannot claim the change.
            settings.ListRows[2].Delete();
            SetConfigValue(
                config.ListObjects[GanttCatalogues.ConfigTableName],
                GanttCatalogues.ConfigSchemaVersionKey,
                (GanttSchemaVersion.CurrentSchemaVersion - 1).ToString(CultureInfo.InvariantCulture));
            WorksheetSnapshot damaged = harness.Capture();

            ConfigIntegrityPlan plan = harness.Check();
            _output.WriteLine($"Findings: {Describe(plan)}");
            Assert.Contains(plan.Findings, finding => finding.Kind == ConfigIntegrityFindingKind.SchemaVersionOlder);
            Assert.Empty(plan.RefusedFindings);

            ConfigRepairOutcome declined = harness.Repair(plan, confirmed: false);
            Assert.Null(declined.Refusal);
            Assert.Equal(1, declined.ConfirmationSkippedCount);
            WorksheetSnapshotReader.AssertEqual(damaged, harness.Capture());

            ConfigRepairOutcome repaired = harness.Repair(plan, confirmed: true);
            Assert.Null(repaired.Refusal);
            Assert.True(new ExcelConfigCatalogueReader(harness.Excel).Read().Succeeded);
            WorksheetSnapshotReader.AssertVisibleDataEqual(damaged, harness.Capture());
        }
        finally
        {
            await harness.DisposeAsync().ConfigureAwait(true);
        }
    }

    [Trait("Category", "OfficeIntegration")]
    [Fact]
    public async Task An_additive_schema_upgrade_changes_only_the_settings_rows()
    {
        var harness = new Harness();
        try
        {
            await harness.StartAsync().ConfigureAwait(true);

            Excel.Worksheet config = FindSheet(harness.Workbook, GanttWorkbookContract.ConfigSheetName);

            // A real one-step-old workbook (schema 33) carries the same 32 settings keys as
            // schema 34, because schema 34 changes the styles catalogue, not the settings keys.
            // Stamping only the version reproduces that state. Deleting settings list rows instead
            // shifts the rows below upwards (measured live: tblGanttConfig moves from A104 to
            // A102), so the additive rewrite's A70:B102 extent overlaps the shifted table and the
            // host refuses with "A table can't overlap another table." That is a fixture artifact,
            // not the state a real upgrade repairs.
            SetConfigValue(
                config.ListObjects[GanttCatalogues.ConfigTableName],
                GanttCatalogues.ConfigSchemaVersionKey,
                (GanttSchemaVersion.CurrentSchemaVersion - 1).ToString(CultureInfo.InvariantCulture));
            WorksheetSnapshot damaged = harness.Capture();

            ConfigIntegrityPlan plan = harness.Check();
            _output.WriteLine($"Findings: {Describe(plan)}");
            Assert.Contains(plan.Findings, finding => finding.Kind == ConfigIntegrityFindingKind.SchemaVersionOlderAdditive);
            Assert.Empty(plan.RefusedFindings);

            ConfigRepairOutcome repaired = harness.Repair(plan, confirmed: true);
            Assert.Null(repaired.Refusal);
            Assert.True(new ExcelConfigCatalogueReader(harness.Excel).Read().Succeeded);
            WorksheetSnapshotReader.AssertVisibleDataEqual(damaged, harness.Capture());
        }
        finally
        {
            await harness.DisposeAsync().ConfigureAwait(true);
        }
    }

    [Trait("Category", "OfficeIntegration")]
    [Fact]
    public async Task A_second_run_after_a_successful_repair_performs_no_mutation()
    {
        var harness = new Harness();
        try
        {
            await harness.StartAsync().ConfigureAwait(true);

            Excel.Worksheet config = FindSheet(harness.Workbook, GanttWorkbookContract.ConfigSheetName);
            config.ListObjects[GanttCatalogues.TypesTableName].ListColumns[1].Name = "RenamedTypeColumn";
            ConfigIntegrityPlan first = harness.Check();
            Assert.Null(harness.Repair(first, confirmed: true).Refusal);

            ConfigIntegrityPlan second = harness.Check();
            _output.WriteLine($"Second-run findings: {Describe(second)}");
            Assert.Empty(second.Findings);
            WorksheetSnapshot beforeSecond = harness.Capture();

            ConfigRepairOutcome secondOutcome = harness.Repair(second, confirmed: true);
            Assert.Null(secondOutcome.Refusal);
            WorksheetSnapshotReader.AssertEqual(beforeSecond, harness.Capture());
        }
        finally
        {
            await harness.DisposeAsync().ConfigureAwait(true);
        }
    }

    [Trait("Category", "OfficeIntegration")]
    [Fact]
    public async Task Missing_config_is_refused_and_every_visible_cell_name_and_shape_is_unchanged()
    {
        var harness = new Harness();
        try
        {
            await harness.StartAsync().ConfigureAwait(true);

            // This host refuses Delete() on a VeryHidden worksheet with 0x800A03EC, so the
            // fixture steps the sheet down to Hidden first and then deletes it (measured
            // 2026-12-11). The damaged state under test is the same: no configuration sheet.
            Excel.Worksheet config = FindSheet(harness.Workbook, GanttWorkbookContract.ConfigSheetName);
            WorksheetSnapshot before = harness.Capture();
            config.Visible = Excel.XlSheetVisibility.xlSheetHidden;
            config.Delete();
            WorksheetSnapshot damaged = harness.Capture();
            Assert.DoesNotContain(
                damaged.Sheets,
                sheet => GanttWorkbookContract.IsConfigSheetName(sheet.Name));

            ConfigIntegrityPlan plan = harness.Check();
            _output.WriteLine($"Findings: {Describe(plan)}");
            Assert.Contains(
                plan.RefusedFindings,
                finding => finding.Kind == ConfigIntegrityFindingKind.ConfigSheetMissing);

            ConfigRepairOutcome outcome = harness.Repair(plan, confirmed: true);
            Assert.Equal(ConfigRepairRefusalReason.PlanRefused, outcome.Refusal);

            WorksheetSnapshot after = harness.Capture();

            // The sheet list itself legitimately lost one entry to the fixture, so the
            // pre-deletion capture is compared without the configuration sheet: every
            // remaining cell, table, shape geometry, and sheet-scoped name must be identical.
            WorksheetSnapshot visibleBefore = before with
            {
                Sheets = before.Sheets
                    .Where(sheet => !GanttWorkbookContract.IsConfigSheetName(sheet.Name))
                    .ToList(),
            };
            WorksheetSnapshotReader.AssertVisibleDataEqual(visibleBefore, after);

            // The post-deletion capture also pins the workbook-scoped names, which the
            // visible-data comparison deliberately ignores because a repair may recreate them.
            WorksheetSnapshotReader.AssertEqual(damaged, after);
        }
        finally
        {
            await harness.DisposeAsync().ConfigureAwait(true);
        }
    }

    [Trait("Category", "OfficeIntegration")]
    [Fact]
    public async Task A_protected_target_refuses_with_zero_mutations()
    {
        var harness = new Harness();
        try
        {
            await harness.StartAsync().ConfigureAwait(true);

            // A password the add-in does not have is the protection the release window cannot
            // release, which is the TargetProtected path (ADR-0011 amendment 2026-11-21).
            const string Password = "r9.3-unknown-password";
            Excel.Worksheet gantt = FindSheet(harness.Workbook, GanttWorkbookContract.GanttSheetLabel);
            gantt.Activate();
            gantt.Protect(Password, true, true);
            Assert.True(gantt.ProtectContents);
            WorksheetSnapshot protectedState = harness.Capture();

            try
            {
                ConfigIntegrityPlan plan = harness.Check();
                _output.WriteLine($"Findings: {Describe(plan)}");
                Assert.Empty(plan.RefusedFindings);

                ConfigRepairOutcome outcome = harness.Repair(plan, confirmed: true);
                Assert.Equal(ConfigRepairRefusalReason.TargetProtected, outcome.Refusal);

                Assert.True(gantt.ProtectContents);
                WorksheetSnapshotReader.AssertEqual(protectedState, harness.Capture());
            }
            finally
            {
                gantt.Unprotect(Password);
            }
        }
        finally
        {
            await harness.DisposeAsync().ConfigureAwait(true);
        }
    }

    private static string Describe(ConfigIntegrityPlan plan) =>
        string.Join(
            ", ",
            plan.Findings.Select(finding => finding.TableName is null
                ? finding.Kind.ToString()
                : finding.Kind + "(" + finding.TableName + ")"));

    private static Excel.Worksheet FindSheet(Excel.Workbook workbook, string name) =>
        workbook.Sheets
            .Cast<Excel.Worksheet>()
            .First(sheet => string.Equals(sheet.Name, name, StringComparison.OrdinalIgnoreCase));

    /// <summary>Writes one key's value in the config metadata table, addressed by key text.</summary>
    private static void SetConfigValue(Excel.ListObject table, string key, string value)
    {
        Excel.Range body = table.DataBodyRange;
        int rowCount = body.Rows.Count;
        for (int row = 1; row <= rowCount; row++)
        {
            Excel.Range keyCell = body.Cells[row, 1];
            if (string.Equals(
                    Convert.ToString(keyCell.Value2, CultureInfo.InvariantCulture),
                    key,
                    StringComparison.Ordinal))
            {
                body.Cells[row, 2].Value2 = value;
                return;
            }
        }

        throw new InvalidOperationException(
            $"Config key '{key}' was not found in {GanttCatalogues.ConfigTableName}.");
    }

    private sealed class Harness : IAsyncDisposable
    {
        private readonly OfficeFixture _fixture = new();

        internal OfficeFixture.ComScope Scope { get; } = new();

        internal Excel.Application Excel => _fixture.Excel;

        internal Excel.Workbook Workbook { get; private set; } = null!;

        internal async Task StartAsync()
        {
            await _fixture.InitializeAsync().ConfigureAwait(true);
            Assert.True(
                _fixture.RegisterXll(XllPath),
                $"Application.RegisterXLL returned false for '{XllPath}'.");
            Workbook = _fixture.CreateWorkbook();
            WorkbookInitialiseOutcome initialised = new ExcelWorkbookInitialiser(_fixture.Excel).Initialise();
            Assert.True(initialised.Succeeded, $"Initialise refused: {initialised.Refusal}");
            OfficeFixture.DisableChartProtection(Workbook);
        }

        internal WorksheetSnapshot Capture() => WorksheetSnapshotReader.Capture(Workbook, Scope);

        internal ConfigIntegrityPlan Check() =>
            ConfigIntegrityPlan.Build(new ExcelConfigIntegrityChecker(_fixture.Excel).Check().Findings);

        internal ConfigRepairOutcome Repair(ConfigIntegrityPlan plan, bool confirmed) =>
            new ExcelConfigRepairer(_fixture.Excel).Repair(plan, confirmed);

        public async ValueTask DisposeAsync()
        {
            Scope.Dispose();
            await _fixture.DisposeAsync().ConfigureAwait(true);
        }
    }
}
