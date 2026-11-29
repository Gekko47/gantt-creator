using System.Globalization;
using System.Linq;
using Excel = Microsoft.Office.Interop.Excel;
using GanttCreator.Core;
using GanttCreator.Core.ConfigIntegrity;
using GanttCreator.Office;
using Xunit.Abstractions;

namespace GanttCreator.Office.IntegrationTests;

/// <summary>Live-Excel acceptance tests for the R2.10 safe-repair workflow.</summary>
public class ConfigRepairIntegrationTests(ITestOutputHelper output)
{
    private readonly ITestOutputHelper _output = output;

    private static string XllPath => OfficeFixtureTests.ResolvePackedXllPath();

    private static string ValidId(char suffix) =>
        $"G-0123456789abcdef0123456789abcde{suffix}";

    [Trait("Category", "OfficeIntegration")]
    [Fact]
    public async Task Repair_restores_visibility_plot_anchor_and_typeoptions()
    {
        var fixture = new OfficeFixture();
        try
        {
            await fixture.InitializeAsync().ConfigureAwait(true);
            Assert.True(fixture.RegisterXll(XllPath), $"Application.RegisterXLL returned false for '{XllPath}'.");

            Excel.Workbook workbook = fixture.CreateWorkbook();
            WorkbookInitialiseOutcome initialised = new ExcelWorkbookInitialiser(fixture.Excel).Initialise();
            Assert.True(initialised.Succeeded, $"Initialise refused: {initialised.Refusal}");

            // ADR-0055: the loaded pack's background refresh would protect the sheet and write
            // over the repair this test asserts.
            OfficeFixture.DisableChartProtection(workbook);

            Excel.Worksheet gantt = FindSheet(workbook, GanttWorkbookContract.GanttSheetLabel);
            Excel.Worksheet config = FindSheet(workbook, GanttWorkbookContract.ConfigSheetName);
            Excel.ListObject ganttTable = gantt.ListObjects[GanttTableSchema.TableName];
            int sheetCountBefore = workbook.Sheets.Count;

            config.Visible = Excel.XlSheetVisibility.xlSheetVisible;
            gantt.Names.Item(GanttWorkbookContract.PlotAnchorDefinedName).Delete();
            workbook.Names.Item(GanttWorkbookContract.TypeOptionsDefinedName).Delete();

            ExcelConfigIntegrityChecker checker = new(fixture.Excel);
            ConfigIntegrityCheckOutcome check = checker.Check();
            ConfigIntegrityPlan plan = ConfigIntegrityPlan.Build(check.Findings);
            _output.WriteLine(
                $"Findings before repair: {string.Join(", ", plan.Findings.Select(finding => finding.Kind))}");

            Assert.Contains(plan.Findings, finding => finding.Kind == ConfigIntegrityFindingKind.WrongVisibility);
            Assert.Contains(plan.Findings, finding => finding.Kind == ConfigIntegrityFindingKind.PlotAnchorDisagreement);
            Assert.Contains(plan.Findings, finding => finding.Kind == ConfigIntegrityFindingKind.TypeOptionsMissing);
            Assert.Empty(plan.RefusedFindings);

            ConfigRepairOutcome outcome = new ExcelConfigRepairer(fixture.Excel).Repair(plan, true);

            Assert.Null(outcome.Refusal);
            Assert.Equal(Excel.XlSheetVisibility.xlSheetVeryHidden, config.Visible);
            // BOTH coordinates come from the layout authority, as in
            // InitialiseSheetIntegrationTests: a literal column letter went stale when
            // R4.7A added SiblingOrder, a literal ROW went stale when ADR-0030 added the
            // reserved row, and adding the live column count to worksheet column 1 went
            // stale when R5.18k moved the table to column B -- the live gate then failed
            // naming $R$3 against the product's correct $S$3.
            Excel.Range anchorCell =
                gantt.Cells[GanttSheetLayout.HeaderRowIndex, GanttSheetLayout.PlotAnchorColumnIndex];
            Assert.Equal(
                $"='{GanttWorkbookContract.GanttSheetLabel}'!{anchorCell.Address[External: false]}",
                gantt.Names.Item(GanttWorkbookContract.PlotAnchorDefinedName).RefersTo,
                StringComparer.Ordinal);
            Assert.Equal(
                GanttWorkbookContract.TypeOptionsDefinedName,
                workbook.Names.Item(GanttWorkbookContract.TypeOptionsDefinedName).Name,
                StringComparer.OrdinalIgnoreCase);
            Assert.Equal(sheetCountBefore, workbook.Sheets.Count);
            Assert.Equal(1, CountVisibleWorksheets(workbook));
            Assert.Equal(1, CountVeryHiddenWorksheets(workbook));
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
        }
    }

    [Trait("Category", "OfficeIntegration")]
    [Fact]
    public async Task Repair_confirmed_identity_damage_changes_only_duplicate_id_cells()
    {
        var fixture = new OfficeFixture();
        try
        {
            await fixture.InitializeAsync().ConfigureAwait(true);
            Assert.True(fixture.RegisterXll(XllPath), $"Application.RegisterXLL returned false for '{XllPath}'.");

            Excel.Workbook workbook = fixture.CreateWorkbook();
            WorkbookInitialiseOutcome initialised = new ExcelWorkbookInitialiser(fixture.Excel).Initialise();
            Assert.True(initialised.Succeeded, $"Initialise refused: {initialised.Refusal}");
            OfficeFixture.DisableChartProtection(workbook);

            Excel.Worksheet gantt = FindSheet(workbook, GanttWorkbookContract.GanttSheetLabel);
            Excel.ListObject table = gantt.ListObjects[GanttTableSchema.TableName];

            // Rows and columns are addressed INDEPENDENTLY of the objects that created them.
            // Rows: `ListRow.Range` on the row a `ListRows.Add()` returns is not a stable address —
            // measured live 2026-11-25, the row returned by the FIRST of two consecutive appends
            // read worksheet row 4 while its own append landed on row 5, so this fixture wrote the
            // PRE-EXISTING blank body row and left its row empty. Columns: the table starts at
            // worksheet column B (R5.18k), so a table column index is NOT a worksheet column index —
            // measured live 2026-11-26, writing `sheet.Cells[row, tableColumnIndex]` shifted every
            // field one column left, which silently moved the duplicate out of `Id` and made the
            // integrity checker report no identity damage at all. Both offsets are computed from the
            // table's own range, and both are pinned by the controls below.
            int firstRow = AppendBodyRow(table);
            int secondRow = AppendBodyRow(table);

            Assert.Equal(firstRow + 1, secondRow);

            WriteActivityRow(gantt, firstRow, table, ValidId('1'), "First user row");
            WriteActivityRow(gantt, secondRow, table, ValidId('1'), "Second user row");

            // Positive controls that this fixture addressed the cells it meant to: the two ids are
            // the duplicate it planted, and the neighbouring `LaneId` still holds ITS value. The
            // second is what a one-column offset breaks first, which is why it is asserted.
            Assert.Equal(ValidId('1'), ReadCell(gantt, firstRow, table, "Id"), StringComparer.Ordinal);
            Assert.Equal(ValidId('1'), ReadCell(gantt, secondRow, table, "Id"), StringComparer.Ordinal);
            Assert.Equal(ValidId('a'), ReadCell(gantt, firstRow, table, "LaneId"), StringComparer.Ordinal);
            Assert.Equal(ValidId('a'), ReadCell(gantt, secondRow, table, "LaneId"), StringComparer.Ordinal);

            string firstDescription = ReadCell(gantt, firstRow, table, "Description");
            string secondDescription = ReadCell(gantt, secondRow, table, "Description");
            int sheetCountBefore = workbook.Sheets.Count;

            ConfigIntegrityCheckOutcome check = new ExcelConfigIntegrityChecker(fixture.Excel).Check();
            ConfigIntegrityPlan plan = ConfigIntegrityPlan.Build(check.Findings);
            _output.WriteLine(
                $"Identity findings before repair: {string.Join(", ", plan.Findings.Select(finding => finding.Kind))}");

            Assert.Contains(plan.Findings, finding => finding.Kind == ConfigIntegrityFindingKind.IdentityDamage);
            Assert.DoesNotContain(plan.RefusedFindings, finding => finding.Kind == ConfigIntegrityFindingKind.IdentityDamage);

            ConfigRepairOutcome declined = new ExcelConfigRepairer(fixture.Excel).Repair(plan, false);
            Assert.Null(declined.Refusal);

            // ConfirmationSkippedCount counts CONFIRM-REQUIRED FINDINGS, not the
            // cells that would be rewritten: ExcelConfigRepairer returns
            // plan.ConfirmRequiredFindings.Count when the caller declines. This
            // fixture produces two findings — a PlotAnchorDisagreement and an
            // IdentityDamage — and ADR-0011's safe-repair boundary classifies only
            // IdentityDamage as ConfirmRequired; PlotAnchorDisagreement is
            // AutoRepair because it is a deterministic, safe repair. So the plan
            // has exactly one confirm-required finding. The single rewritten cell
            // asserted below is a different quantity and is unaffected by this.
            _ = Assert.Single(plan.ConfirmRequiredFindings);
            Assert.Equal(1, declined.ConfirmationSkippedCount);
            Assert.Equal(ValidId('1'), ReadCell(gantt, secondRow, table, "Id"), StringComparer.Ordinal);

            ConfigRepairOutcome repaired = new ExcelConfigRepairer(fixture.Excel).Repair(plan, true);
            Assert.Null(repaired.Refusal);
            string repairedFirst = ReadCell(gantt, firstRow, table, "Id");
            string repairedSecond = ReadCell(gantt, secondRow, table, "Id");
            Assert.Equal(ValidId('1'), repairedFirst, StringComparer.Ordinal);
            Assert.True(GanttRowId.TryParse(repairedSecond, out _));
            Assert.NotEqual(repairedFirst, repairedSecond, StringComparer.Ordinal);
            Assert.Equal(firstDescription, ReadCell(gantt, firstRow, table, "Description"), StringComparer.Ordinal);
            Assert.Equal(secondDescription, ReadCell(gantt, secondRow, table, "Description"), StringComparer.Ordinal);
            Assert.Equal(sheetCountBefore, workbook.Sheets.Count);
            Assert.Equal(1, CountVisibleWorksheets(workbook));
            Assert.Equal(1, CountVeryHiddenWorksheets(workbook));
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
        }
    }

    /// <summary>
    /// Fix clears a stored schema version and catalogue hash that no longer match the add-in in ONE
    /// pass (owner report 2026-11-29: "the fix function for schema update does not work").
    /// </summary>
    /// <remarks>
    /// The workbook is initialised at the current version, then the two metadata rows are wound back
    /// to the previous version and a stale hash. Every prior repair test drove identity, visibility
    /// and anchor findings; none asserted that the catalogue-metadata repair leaves the workbook
    /// READABLE, which is the property the owner's report is about. The post-repair check is the
    /// assertion that matters: a repair that reports success but leaves the same refusal is the
    /// defect class this test exists to catch.
    /// </remarks>
    [Trait("Category", "OfficeIntegration")]
    [Fact]
    public async Task Repair_clears_a_stale_schema_version_and_catalogue_hash_in_one_pass()
    {
        var fixture = new OfficeFixture();
        try
        {
            await fixture.InitializeAsync().ConfigureAwait(true);
            Assert.True(fixture.RegisterXll(XllPath), $"Application.RegisterXLL returned false for '{XllPath}'.");

            Excel.Workbook workbook = fixture.CreateWorkbook();
            WorkbookInitialiseOutcome initialised = new ExcelWorkbookInitialiser(fixture.Excel).Initialise();
            Assert.True(initialised.Succeeded, $"Initialise refused: {initialised.Refusal}");
            OfficeFixture.DisableChartProtection(workbook);

            Excel.Worksheet config = FindSheet(workbook, GanttWorkbookContract.ConfigSheetName);
            Excel.ListObject configTable = config.ListObjects[GanttCatalogues.ConfigTableName];
            SetConfigValue(configTable, GanttCatalogues.ConfigSchemaVersionKey, "31");
            SetConfigValue(configTable, GanttCatalogues.ConfigCatalogueHashKey, new string('0', 64));

            ExcelConfigIntegrityChecker checker = new(fixture.Excel);
            ConfigIntegrityPlan plan = ConfigIntegrityPlan.Build(checker.Check().Findings);
            _output.WriteLine($"Findings before repair: {string.Join(", ", plan.Findings.Select(finding => finding.Kind))}");
            Assert.NotEmpty(plan.Findings);
            Assert.Empty(plan.RefusedFindings);

            ConfigRepairOutcome repaired = new ExcelConfigRepairer(fixture.Excel).Repair(plan, true);
            Assert.Null(repaired.Refusal);

            ConfigIntegrityCheckOutcome after = checker.Check();
            Assert.Null(after.Refusal);
            Assert.DoesNotContain(after.Findings, finding => finding.Kind is
                ConfigIntegrityFindingKind.CatalogueHashMismatch
                or ConfigIntegrityFindingKind.SchemaVersionOlder
                or ConfigIntegrityFindingKind.SchemaVersionOlderAdditive
                or ConfigIntegrityFindingKind.CatalogueTableMissing
                or ConfigIntegrityFindingKind.CatalogueTableCorrupt);
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
        }
    }

    /// <summary>Writes one key's value in the config metadata table, addressed by key text.</summary>
    /// <param name="table">The live <c>tblGanttConfig</c> table.</param>
    /// <param name="key">The <c>ConfigKey</c> to set.</param>
    /// <param name="value">The new <c>ConfigValue</c>.</param>
    /// <exception cref="InvalidOperationException">The key is not in the table.</exception>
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
                Excel.Range valueCell = body.Cells[row, 2];
                valueCell.Value2 = value;
                return;
            }
        }

        throw new InvalidOperationException(
            $"Config key '{key}' was not found in {GanttCatalogues.ConfigTableName}.");
    }

    /// <summary>Appends one body row and returns the worksheet row number it landed on.</summary>
    /// <param name="table">The live Gantt table.</param>
    /// <returns>The one-based worksheet row of the appended row.</returns>
    /// <remarks>
    /// The row is derived from the table's own range BEFORE the append — the first row below the
    /// table — because the <c>ListRow</c> proxy that <c>ListRows.Add()</c> returns is not a
    /// trustworthy address: it read one row high for the first of two consecutive appends on the
    /// live host (2026-11-25), which silently moved this fixture's writes onto the pre-existing
    /// blank body row. The returned proxy is discarded deliberately; the caller needs the row, not
    /// the object.
    /// </remarks>
    private static int AppendBodyRow(Excel.ListObject table)
    {
        Excel.Range tableRange = table.Range;
        int topRow = tableRange.Row;
        Excel.Range rows = tableRange.Rows;
        int rowCount = rows.Count;
        _ = table.ListRows.Add();
        return topRow + rowCount;
    }

    /// <summary>
    /// Resolves one cell by WORKSHEET row and TABLE column name, translating the table column
    /// index into a worksheet column.
    /// </summary>
    /// <param name="sheet">The worksheet that owns the table.</param>
    /// <param name="table">The live Gantt table.</param>
    /// <param name="rowNumber">The one-based worksheet row.</param>
    /// <param name="columnName">The schema column name.</param>
    /// <returns>The addressed cell.</returns>
    /// <remarks>
    /// The translation is the point: since R5.18k the table starts at worksheet column B, so
    /// <c>ListColumns[name].Index</c> is a TABLE index and using it as a worksheet column index
    /// shifts every read and write one column left. That defect moved this fixture's duplicate out
    /// of <c>Id</c> on 2026-11-26 and made the integrity checker report no identity damage, which
    /// looked like a repairer fault.
    /// </remarks>
    private static Excel.Range CellAt(
        Excel.Worksheet sheet,
        Excel.ListObject table,
        int rowNumber,
        string columnName)
    {
        Excel.Range tableRange = table.Range;
        int firstTableColumn = tableRange.Column;
        int worksheetColumn = firstTableColumn + ColumnIndex(table, columnName) - 1;
        return sheet.Cells[rowNumber, worksheetColumn];
    }

    /// <summary>
    /// Writes one valid activity row into the live table, addressed by COLUMN NAME.
    /// </summary>
    /// <param name="sheet">The worksheet that owns the table.</param>
    /// <param name="rowNumber">The worksheet row captured when the row was appended.</param>
    /// <param name="table">The table the row belongs to, used to resolve each header's index.</param>
    /// <param name="id">The row identity to write (deliberately duplicated by the fixture).</param>
    /// <param name="description">The description text.</param>
    /// <remarks>
    /// <b>Why by name.</b> This helper used to write one-based positions
    /// (<c>Cells[1, 4]</c> was <c>Type</c> before R5.18k). The reorder that led the table
    /// with its visible columns left every positional literal pointing at a different
    /// column, so the fixture wrote an id into <c>Type</c> and a boolean into
    /// <c>DateLabelPosition</c>; the integrity checker then produced a second,
    /// unrelated identity finding and the repair assertions measured the wrong cells.
    /// The schema is the authority for order, so the name is the only stable address.
    /// </remarks>
    private static void WriteActivityRow(
        Excel.Worksheet sheet,
        int rowNumber,
        Excel.ListObject table,
        string id,
        string description)
    {
        WriteCell(sheet, rowNumber, table, "Id", id);
        WriteCell(sheet, rowNumber, table, "LaneId", ValidId('a'));
        WriteCell(sheet, rowNumber, table, "StackIndex", 0);
        WriteCell(sheet, rowNumber, table, "Type", "As-Planned Activity");
        WriteCell(sheet, rowNumber, table, "Description", description);
        WriteCell(sheet, rowNumber, table, "Start", new DateTime(2026, 9, 1).ToOADate());
        WriteCell(sheet, rowNumber, table, "Finish", new DateTime(2026, 9, 2).ToOADate());
        WriteCell(sheet, rowNumber, table, "Visible", true);
    }

    private static void WriteCell(
        Excel.Worksheet sheet,
        int rowNumber,
        Excel.ListObject table,
        string columnName,
        object value)
    {
        Excel.Range cell = CellAt(sheet, table, rowNumber, columnName);
        cell.Value2 = value;
    }

    private static string ReadCell(
        Excel.Worksheet sheet,
        int rowNumber,
        Excel.ListObject table,
        string columnName)
    {
        Excel.Range cell = CellAt(sheet, table, rowNumber, columnName);
        return Convert.ToString(cell.Value2, CultureInfo.InvariantCulture) ?? string.Empty;
    }

    /// <summary>Resolves a table column's one-based index from its header name.</summary>
    private static int ColumnIndex(Excel.ListObject table, string columnName)
    {
        int schemaIndex = GanttTableSchema.Default.Columns
            .Select((column, position) => (column.Name, Position: position))
            .Single(entry => string.Equals(entry.Name, columnName, StringComparison.Ordinal))
            .Position + 1;
        int liveIndex = table.ListColumns[columnName].Index;
        Assert.Equal(schemaIndex, liveIndex);
        return liveIndex;
    }

    private static Excel.Worksheet FindSheet(Excel.Workbook workbook, string name) =>
        workbook.Sheets
            .Cast<Excel.Worksheet>()
            .First(sheet => string.Equals(sheet.Name, name, StringComparison.OrdinalIgnoreCase));

    private static int CountVisibleWorksheets(Excel.Workbook workbook) =>
        workbook.Sheets.Cast<Excel.Worksheet>().Count(sheet => sheet.Visible == Excel.XlSheetVisibility.xlSheetVisible);

    private static int CountVeryHiddenWorksheets(Excel.Workbook workbook) =>
        workbook.Sheets.Cast<Excel.Worksheet>().Count(sheet => sheet.Visible == Excel.XlSheetVisibility.xlSheetVeryHidden);
}
