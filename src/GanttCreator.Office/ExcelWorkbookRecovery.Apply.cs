using System.Globalization;
using GanttCreator.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

public partial class ExcelWorkbookRecovery
{
    private WorkbookRecoveryOutcome ApplyRebuild(WorkbookRecoveryInspection inspection)
    {
        Excel.Application? application = _application;
        Excel.Workbook? workbook = application?.ActiveWorkbook;
        if (application is null || workbook is null)
        {
            return WorkbookRecoveryOutcome.Refused(WorkbookRecoveryRefusalReason.NoActiveWorkbook);
        }

        Excel.Sheets sheets = workbook.Sheets;
        if (!TryFindSheetByName(sheets, inspection.TargetSheetName, out Excel.Worksheet? target) || target is null)
        {
            return WorkbookRecoveryOutcome.Refused(WorkbookRecoveryRefusalReason.TargetMissing);
        }

        ProtectionGuardOutcome protection = _protectionGuard.QueryTarget(target);
        if (protection != ProtectionGuardOutcome.NotProtected)
        {
            return WorkbookRecoveryOutcome.Refused(
                protection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? WorkbookRecoveryRefusalReason.NoActiveWorkbook
                    : WorkbookRecoveryRefusalReason.TargetProtected);
        }

        GanttTableHeaderAlignmentPlan headerPlan =
            inspection.HeaderPlan
            ?? new GanttTableHeaderAlignmentPlan(GanttTableHeaderAlignmentOutcome.Aligned, []);
        IReadOnlyList<GanttTableColumn> schema = GanttTableSchema.Default.Columns;
        string?[] previousHeaders = ReadHeaderValues(target);

        Excel.ListObject? created = null;
        try
        {
            foreach (int index in headerPlan.CellsToWrite)
            {
                SetHeaderValue(target, index + 1, schema[index].Name);
            }

            Excel.Range range = GetTableRange(
                target,
                GanttSheetLayout.HeaderRowIndex,
                inspection.BodyRowCount,
                schema.Count);
            created = AddTable(target, range);
            PresentTable(created);
            ApplyColumnPresentation(created);

            GanttTableReadOutcome verify = ReadTable();
            if (!verify.Succeeded)
            {
                RollBackRebuild(target, created, previousHeaders);
                return WorkbookRecoveryOutcome.Refused(WorkbookRecoveryRefusalReason.VerificationFailed);
            }

            _trace?.Invoke(
                string.Create(
                    CultureInfo.InvariantCulture,
                    $"gantt.recovery rebuilt table={GanttTableSchema.TableName} sheet={target.Name} adopted={inspection.BodyRowCount}"));

            return new WorkbookRecoveryOutcome(
                Changed: true,
                TableRebuilt: true,
                TableStructureRepaired: false,
                inspection.BodyRowCount,
                Refusal: null);
        }
        catch (System.Runtime.InteropServices.COMException exception)
        {
            _trace?.Invoke("gantt.recovery rebuild refused " + exception.Message);
            RollBackRebuild(target, created, previousHeaders);
            return WorkbookRecoveryOutcome.Refused(WorkbookRecoveryRefusalReason.TableCreateFailed);
        }
    }

    private WorkbookRecoveryOutcome ApplyStructureRepair(GanttTableStructureRepairPlan plan)
    {
        Excel.Application? application = _application;
        Excel.Workbook? workbook = application?.ActiveWorkbook;
        if (application is null || workbook is null)
        {
            return WorkbookRecoveryOutcome.Refused(WorkbookRecoveryRefusalReason.NoActiveWorkbook);
        }

        Excel.Sheets sheets = workbook.Sheets;
        if (!TryFindTable(sheets, out Excel.Worksheet? worksheet, out Excel.ListObject? table)
            || worksheet is null
            || table is null)
        {
            return WorkbookRecoveryOutcome.Refused(WorkbookRecoveryRefusalReason.TargetMissing);
        }

        ProtectionGuardOutcome protection = _protectionGuard.QueryTarget(worksheet);
        if (protection != ProtectionGuardOutcome.NotProtected)
        {
            return WorkbookRecoveryOutcome.Refused(
                protection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? WorkbookRecoveryRefusalReason.NoActiveWorkbook
                    : WorkbookRecoveryRefusalReason.TargetProtected);
        }

        Excel.ListColumns columns = GetTableColumns(table);
        int originalCount = GetColumnCount(columns);
        string[] originalNames = new string[originalCount];
        for (int index = 0; index < originalCount; index++)
        {
            originalNames[index] = GetColumnName(GetColumnAt(columns, index + 1));
        }

        List<int> insertedPositions = [];
        try
        {
            foreach (GanttTableColumnRepair repair in plan.Repairs)
            {
                if (repair.Kind == GanttTableColumnRepairKind.Rename)
                {
                    Excel.ListColumn column = GetColumnAt(columns, repair.SchemaIndex + 1);
                    SetColumnName(column, repair.Name);
                }
                else
                {
                    Excel.ListColumn added = AddColumnAt(columns, repair.SchemaIndex + 1);
                    SetColumnName(added, repair.Name);
                    insertedPositions.Add(repair.SchemaIndex + 1);
                }
            }

            GanttTableReadOutcome verify = ReadTable();
            if (!verify.Succeeded)
            {
                RollBackStructureRepair(columns, originalNames, insertedPositions);
                return WorkbookRecoveryOutcome.Refused(WorkbookRecoveryRefusalReason.VerificationFailed);
            }

            _trace?.Invoke(
                string.Create(
                    CultureInfo.InvariantCulture,
                    $"gantt.recovery repaired table structure sheet={worksheet.Name} changes={plan.Repairs.Count}"));

            return new WorkbookRecoveryOutcome(
                Changed: true,
                TableRebuilt: false,
                TableStructureRepaired: true,
                AdoptedRowCount: 0,
                Refusal: null);
        }
        catch (System.Runtime.InteropServices.COMException exception)
        {
            _trace?.Invoke("gantt.recovery structure refused " + exception.Message);
            RollBackStructureRepair(columns, originalNames, insertedPositions);
            return WorkbookRecoveryOutcome.Refused(WorkbookRecoveryRefusalReason.HeaderWriteFailed);
        }
    }

    private WorkbookRecoveryOutcome ApplyTableRename(WorkbookRecoveryInspection inspection)
    {
        Excel.Application? application = _application;
        Excel.Workbook? workbook = application?.ActiveWorkbook;
        if (application is null || workbook is null || string.IsNullOrWhiteSpace(inspection.TargetSheetName))
        {
            return WorkbookRecoveryOutcome.Refused(WorkbookRecoveryRefusalReason.NoActiveWorkbook);
        }

        Excel.Sheets sheets = workbook.Sheets;
        if (!TryFindSheetByName(sheets, inspection.TargetSheetName, out Excel.Worksheet? target)
            || target is null)
        {
            return WorkbookRecoveryOutcome.Refused(WorkbookRecoveryRefusalReason.TargetMissing);
        }

        Excel.ListObjects objects = target.ListObjects;
        if (GetTableCount(objects) != 1)
        {
            return WorkbookRecoveryOutcome.Refused(WorkbookRecoveryRefusalReason.TargetHasForeignTable);
        }

        Excel.ListObject table = GetTableAt(objects, 1);
        string previousName = GetTableName(table);
        ProtectionGuardOutcome protection = _protectionGuard.QueryTarget(target);
        if (protection != ProtectionGuardOutcome.NotProtected)
        {
            return WorkbookRecoveryOutcome.Refused(
                protection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? WorkbookRecoveryRefusalReason.NoActiveWorkbook
                    : WorkbookRecoveryRefusalReason.TargetProtected);
        }

        try
        {
            SetTableName(table, GanttTableSchema.TableName);
            SetShowAutoFilter(table, false);
            if (!ReadTable().Succeeded)
            {
                SetTableName(table, previousName);
                return WorkbookRecoveryOutcome.Refused(WorkbookRecoveryRefusalReason.VerificationFailed);
            }

            _trace?.Invoke(
                string.Create(
                    CultureInfo.InvariantCulture,
                    $"gantt.recovery renamed table={previousName} to={GanttTableSchema.TableName} sheet={GetSheetName(target)}"));
            return new WorkbookRecoveryOutcome(
                Changed: true,
                TableRebuilt: false,
                TableStructureRepaired: false,
                AdoptedRowCount: 0,
                Refusal: null)
            {
                TableRenamed = true,
            };
        }
        catch (System.Runtime.InteropServices.COMException exception)
        {
            _trace?.Invoke("gantt.recovery table rename refused " + exception.Message);
            return WorkbookRecoveryOutcome.Refused(WorkbookRecoveryRefusalReason.TableRenameFailed);
        }
    }

    private WorkbookRecoveryOutcome ApplyCreateGanttSheet()
    {
        Excel.Application? application = _application;
        Excel.Workbook? workbook = application?.ActiveWorkbook;
        if (application is null || workbook is null)
        {
            return WorkbookRecoveryOutcome.Refused(WorkbookRecoveryRefusalReason.NoActiveWorkbook);
        }

        ProtectionGuardOutcome protection = _protectionGuard.Query();
        if (protection != ProtectionGuardOutcome.NotProtected)
        {
            return WorkbookRecoveryOutcome.Refused(
                protection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? WorkbookRecoveryRefusalReason.NoActiveWorkbook
                    : WorkbookRecoveryRefusalReason.TargetProtected);
        }

        Excel.Sheets sheets = workbook.Sheets;
        Excel.Worksheet? created = null;
        try
        {
            created = AddSheetAfter(sheets, null);
            SetSheetName(created, GanttWorkbookContract.GanttSheetLabel);

            IReadOnlyList<GanttTableColumn> schema = GanttTableSchema.Default.Columns;
            for (int index = 0; index < schema.Count; index++)
            {
                SetHeaderValue(created, index + 1, schema[index].Name);
            }

            Excel.Range range = GetTableRange(created, GanttSheetLayout.HeaderRowIndex, 0, schema.Count);
            Excel.ListObject table = AddTable(created, range);
            PresentTable(table);
            ApplyColumnPresentation(table);

            // A freshly rebuilt sheet must match a freshly initialised one, including the
            // owner's column-width default (2026-11-17). It is applied here, in the
            // creation path only, so a Repair over an existing table never undoes a
            // user's own column resize.
            ApplyDefaultColumnWidths(table);

            GanttTableReadOutcome verify = ReadTable();
            if (!verify.Succeeded)
            {
                DeleteSheet(created);
                return WorkbookRecoveryOutcome.Refused(WorkbookRecoveryRefusalReason.VerificationFailed);
            }

            _trace?.Invoke(
                string.Create(
                    CultureInfo.InvariantCulture,
                    $"gantt.recovery created Gantt sheet={created.Name}"));
            return new WorkbookRecoveryOutcome(
                Changed: true,
                TableRebuilt: true,
                TableStructureRepaired: false,
                AdoptedRowCount: 0,
                Refusal: null)
            {
                GanttSheetCreated = true,
            };
        }
        catch (System.Runtime.InteropServices.COMException exception)
        {
            _trace?.Invoke("gantt.recovery Gantt sheet create refused " + exception.Message);
            if (created is not null)
            {
                DeleteSheet(created);
            }

            return WorkbookRecoveryOutcome.Refused(WorkbookRecoveryRefusalReason.GanttSheetCreateFailed);
        }
    }

    private void DeleteSheet(Excel.Worksheet sheet)
    {
        Excel.Application? application = _application;
        if (application is null)
        {
            return;
        }

        bool original = application.DisplayAlerts;
        try
        {
            application.DisplayAlerts = false;
            sheet.Delete();
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            // Best-effort rollback; the original refusal is the reported outcome.
        }
        finally
        {
            application.DisplayAlerts = original;
        }
    }

    private WorkbookRecoveryRefusalReason? CreateConfigurationSheet(
        WorkbookRecoveryInspection inspection)
    {
        Excel.Application? application = _application;
        Excel.Workbook? workbook = application?.ActiveWorkbook;
        if (application is null || workbook is null)
        {
            return WorkbookRecoveryRefusalReason.NoActiveWorkbook;
        }

        Excel.Sheets sheets = workbook.Sheets;
        if (FindConfigurationSheet(sheets) is not null)
        {
            return null;
        }

        ProtectionGuardOutcome protection = _protectionGuard.Query();
        if (protection != ProtectionGuardOutcome.NotProtected)
        {
            return protection == ProtectionGuardOutcome.NoActiveWorkbook
                ? WorkbookRecoveryRefusalReason.NoActiveWorkbook
                : WorkbookRecoveryRefusalReason.TargetProtected;
        }

        Excel.Worksheet? anchor = null;
        if (!string.IsNullOrWhiteSpace(inspection.TargetSheetName))
        {
            _ = TryFindSheetByName(sheets, inspection.TargetSheetName, out anchor);
        }

        Excel.Worksheet? created = null;
        try
        {
            created = AddSheetAfter(sheets, anchor);
            SetSheetName(created, GanttWorkbookContract.ConfigSheetName);
            SetSheetVisibility(created, Excel.XlSheetVisibility.xlSheetVeryHidden);

            ConfigWriteOutcome write = _catalogueWriter.Write();
            if (!write.Succeeded)
            {
                DeleteCreatedConfigurationSheet();
                return WorkbookRecoveryRefusalReason.ConfigurationWriteFailed;
            }

            _trace?.Invoke(
                string.Create(
                    CultureInfo.InvariantCulture,
                    $"gantt.recovery created configuration sheet={created.Name}"));
            return null;
        }
        catch (System.Runtime.InteropServices.COMException exception)
        {
            _trace?.Invoke("gantt.recovery configuration create refused " + exception.Message);
            if (created is not null)
            {
                DeleteCreatedConfigurationSheet();
            }

            return WorkbookRecoveryRefusalReason.ConfigurationCreateFailed;
        }
    }

    private WorkbookRecoveryRefusalReason? RenameConfigurationSheet()
    {
        Excel.Application? application = _application;
        Excel.Workbook? workbook = application?.ActiveWorkbook;
        if (application is null || workbook is null)
        {
            return WorkbookRecoveryRefusalReason.NoActiveWorkbook;
        }

        Excel.Sheets sheets = workbook.Sheets;
        ConfigSheetLocation location = _configSheets.Locate(sheets);
        if (!location.NeedsRename
            || string.IsNullOrWhiteSpace(location.SheetName)
            || !TryFindSheetByName(sheets, location.SheetName, out Excel.Worksheet? sheet)
            || sheet is null)
        {
            return WorkbookRecoveryRefusalReason.ConfigurationRenameFailed;
        }

        ProtectionGuardOutcome protection = _protectionGuard.QueryTarget(sheet);
        if (protection != ProtectionGuardOutcome.NotProtected)
        {
            return protection == ProtectionGuardOutcome.NoActiveWorkbook
                ? WorkbookRecoveryRefusalReason.NoActiveWorkbook
                : WorkbookRecoveryRefusalReason.TargetProtected;
        }

        string previousName = location.SheetName;
        try
        {
            SetSheetName(sheet, GanttWorkbookContract.ConfigSheetName);
            SetSheetVisibility(sheet, Excel.XlSheetVisibility.xlSheetVeryHidden);

            ConfigWriteOutcome write = _catalogueWriter.Write();
            if (!write.Succeeded)
            {
                RestoreSheetName(sheet, previousName);
                return WorkbookRecoveryRefusalReason.ConfigurationWriteFailed;
            }

            _trace?.Invoke(
                string.Create(
                    CultureInfo.InvariantCulture,
                    $"gantt.recovery renamed configuration sheet={previousName}"));
            return null;
        }
        catch (System.Runtime.InteropServices.COMException exception)
        {
            _trace?.Invoke("gantt.recovery configuration rename refused " + exception.Message);
            RestoreSheetName(sheet, previousName);
            return WorkbookRecoveryRefusalReason.ConfigurationRenameFailed;
        }
    }

    private void RestoreSheetName(Excel.Worksheet sheet, string name)
    {
        try
        {
            SetSheetName(sheet, name);
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            // Best-effort name restore; the typed refusal is the reported outcome.
        }
    }

    private void DeleteCreatedConfigurationSheet()
    {
        Excel.Application? application = _application;
        Excel.Workbook? workbook = application?.ActiveWorkbook;
        if (application is null || workbook is null)
        {
            return;
        }

        Excel.Sheets sheets = workbook.Sheets;
        Excel.Worksheet? config = FindConfigurationSheet(sheets);
        if (config is null)
        {
            return;
        }

        bool original = application.DisplayAlerts;
        try
        {
            application.DisplayAlerts = false;
            if (config.Visible == Excel.XlSheetVisibility.xlSheetVeryHidden)
            {
                config.Visible = Excel.XlSheetVisibility.xlSheetHidden;
            }

            config.Delete();
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            // Best-effort rollback; the original refusal is the reported outcome.
        }
        finally
        {
            application.DisplayAlerts = original;
        }
    }

    private void RollBackRebuild(
        Excel.Worksheet target,
        Excel.ListObject? created,
        string?[] previousHeaders)
    {
        try
        {
            if (created is not null)
            {
                DeleteTable(created);
            }
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            // Best-effort rollback; the original refusal is the reported outcome.
        }

        try
        {
            for (int index = 0; index < previousHeaders.Length; index++)
            {
                SetHeaderValueOrBlank(target, index + 1, previousHeaders[index]);
            }
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            // Best-effort rollback.
        }
    }

    private void RollBackStructureRepair(
        Excel.ListColumns columns,
        string[] originalNames,
        List<int> insertedPositions)
    {
        try
        {
            for (int index = 0; index < originalNames.Length && index + 1 <= GetColumnCount(columns); index++)
            {
                Excel.ListColumn column = GetColumnAt(columns, index + 1);
                if (!string.Equals(GetColumnName(column), originalNames[index], StringComparison.Ordinal))
                {
                    SetColumnName(column, originalNames[index]);
                }
            }

            for (int index = insertedPositions.Count - 1; index >= 0; index--)
            {
                int position = insertedPositions[index];
                if (position <= GetColumnCount(columns))
                {
                    DeleteColumn(GetColumnAt(columns, position));
                }
            }
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            // Best-effort rollback.
        }
    }

    /// <summary>
    /// Makes the table carry the neutral built-in style, writing only when it differs.
    /// </summary>
    /// <param name="table">The rebuilt or repaired table.</param>
    private void EnsureTableStyle(Excel.ListObject table)
    {
        string? liveStyle = ReadTableStyleName(table);
        if (!string.Equals(liveStyle, GanttTableAppearance.TableStyleName, StringComparison.Ordinal))
        {
            SetTableStyle(table, GanttTableAppearance.TableStyleName);
        }
    }

    private void PresentTable(Excel.ListObject table)
    {
        SetTableName(table, GanttTableSchema.TableName);
        SetShowAutoFilter(table, false);
        SetShowTableStyleRowStripes(table, false);
        SetShowTableStyleColumnStripes(table, false);
    }

    /// <summary>
    /// Gives a rebuilt table the same leading gutter width a freshly initialised one gets
    /// (ADR-0059, R5.18k).
    /// </summary>
    /// <param name="table">The rebuilt Gantt data table.</param>
    /// <remarks>
    /// The mirror of the initialiser's pass, and for the same reason the theme and the
    /// date format are mirrored: a repair produces a fresh set of cells, and a repair that
    /// left the gutter at Excel's default width would hand the user a chart whose frame
    /// starts 48 points to the left of the table instead of one padding row.
    /// </remarks>
    private void SetLeadingGutterWidth(Excel.ListObject table)
    {
        if (table.Parent is not Excel.Worksheet worksheet
            || FindColumnByIndex(worksheet, GanttSheetLayout.LeadingGutterColumnIndex) is not { } column)
        {
            return;
        }

        if (ReadColumnWidthCharacters(column) is not { } characters
            || ReadColumnWidthPoints(column) is not { } points)
        {
            return;
        }

        if (ExcelWorkbookInitialiser.CorrectedColumnWidthCharacters(
                characters,
                points,
                GanttCatalogues.MetricDefault("ChartPaddingRowHeightPt")) is { } corrected)
        {
            SetColumnWidthCharacters(column, corrected);
        }
    }

    /// <summary>
    /// Re-applies the user's stored column visibility on top of the schema's (R5.18h).
    /// </summary>
    /// <remarks>
    /// <para>
    /// The schema pass below deliberately leaves every user-visible column's hidden flag
    /// alone, because that flag is the dropdown's choice. A repair that recreates the
    /// worksheet therefore starts with all five columns visible while
    /// <see cref="GanttColumnVisibility.SettingKey"/> still records what the user chose,
    /// and this is the step that puts the two back together.
    /// </para>
    /// <para>
    /// <b>Best-effort, deliberately.</b> A settings table that cannot be read, a value
    /// that does not parse, and a refused apply all leave the schema's presentation in
    /// place: a repair that refused over a decoration would leave the user with no table
    /// at all. The refusals are traced rather than silent, so the reason survives in the
    /// log instead of being guessed at later.
    /// </para>
    /// </remarks>
    internal void ApplyStoredColumnVisibility()
    {
        ConfigReadOutcome outcome = _catalogueReader.Read();
        if (!outcome.Succeeded)
        {
            _trace?.Invoke(
                $"Recovery: the settings could not be read ({outcome.Refusal}); "
                + "the schema presentation stands.");
            return;
        }

        // An absent or blank key is the default "nothing hidden", which is already the
        // schema's state: applying it would be a round trip that changes nothing.
        if (!outcome.Settings.TryGetValue(GanttColumnVisibility.SettingKey, out string? stored)
            || string.IsNullOrWhiteSpace(stored))
        {
            return;
        }

        ColumnVisibilityOutcome parsed = GanttColumnVisibility.Parse(stored);
        if (!parsed.Succeeded)
        {
            _trace?.Invoke(
                $"Recovery: the stored {GanttColumnVisibility.SettingKey} value '{stored}' did not "
                + $"parse ({parsed.Refusal}); the schema presentation stands.");
            return;
        }

        ColumnVisibilityPortOutcome applied = _columnVisibilityPort.Apply(parsed.Hidden!);
        if (!applied.Succeeded)
        {
            _trace?.Invoke(
                $"Recovery: the stored column visibility could not be applied "
                + $"({applied.Refusal}).");
        }
    }

    private void ApplyColumnPresentation(Excel.ListObject table)
    {
        SetLeadingGutterWidth(table);

        // The host's own table style is the BASE the theme's cell formatting sits on. A
        // hide/show of a table column re-applies that style, so a neutral built-in one is
        // what keeps the table's lines stable when the user toggles a column (owner
        // ruling 2026-11-14). Read first: a repair of a converged table writes nothing.
        EnsureTableStyle(table);

        // R5.18h: the loop below forces only the engine columns' visibility, so the
        // user's stored choice has to be applied separately or a rebuilt sheet would
        // show every column.
        ApplyStoredColumnVisibility();

        Excel.ListColumns columns = GetTableColumns(table);
        IReadOnlyList<GanttTableColumn> schema = GanttTableSchema.Default.Columns;
        for (int index = 1; index <= schema.Count; index++)
        {
            Excel.ListColumn column = GetColumnAt(columns, index);
            Excel.Range columnRange = GetColumnRange(column);
            SetColumnLocked(columnRange, schema[index - 1].IsLocked);
            Excel.Range entireColumn = GetEntireColumn(columnRange);

            // Only an ENGINE column's visibility is the schema's (R5.18h). A visible
            // column's hidden flag is the user's choice from the ribbon's column
            // dropdown, stored in `HiddenColumns`, so a repair does not clobber it.
            bool wanted = schema[index - 1].IsHidden;
            if (GanttColumnVisibility.SchemaOwnsVisibility(schema[index - 1])
                && ReadHiddenFlag(entireColumn) != wanted)
            {
                SetColumnHidden(entireColumn, wanted);
            }

            // A repaired or rebuilt table is a fresh set of cells, so the date columns
            // are formatted here as well as on Initialise: otherwise a repair hands the
            // user a General-formatted Start that shows its serial number.
            if (GanttTableSchema.IsDateColumn(schema[index - 1].Name))
            {
                ApplyDateColumnFormat(entireColumn);
            }

            // The theme presentation is mirrored here for the same reason: a repair that
            // produced a table without the theme would leave the user with a chart whose
            // panel no longer matches its own export.
            ApplyBodyFont(entireColumn);
            ApplyVerticalCentre(entireColumn);
            ApplyHorizontalAlignment(entireColumn, GanttTableAppearance.AlignmentFor(schema[index - 1].Name));
        }

        // The header row is locked for EVERY column (R5.18k follow-up). The per-column write
        // above covers the header cell too, and an authoring column is unlocked, so a rebuilt
        // table came back with an unlocked `Type` header directly above the body: a user could
        // then rename a schema column, which breaks the name-keyed column map every adapter
        // builds. Locking it here is what makes a repair restore the classification, not just
        // the visible part of it.
        Excel.Range? headerRow = table.HeaderRowRange;
        if (headerRow is not null)
        {
            SetColumnLocked(headerRow, true);
        }

        ApplyHeaderFormat(table);
        ApplyBorderColour(table);
    }

    /// <summary>Bounded width corrections; the characters-to-points relation is affine.</summary>
    private const int _widthCorrectionPasses = 2;

    /// <summary>
    /// Gives every visible column the initialise default width on a rebuilt sheet.
    /// </summary>
    /// <param name="table">The newly created table.</param>
    /// <remarks>
    /// Read-before-write and bounded at two measured corrections, the same conversion the
    /// initialiser and the gutter use. A column the stored visibility choice hides is
    /// skipped so the rebuild preserves the user's layout as well as the default.
    /// </remarks>
    private void ApplyDefaultColumnWidths(Excel.ListObject table)
    {
        double targetPt = GanttTableAppearance.DefaultVisibleColumnWidthPt;
        Excel.ListColumns columns = GetTableColumns(table);
        IReadOnlyList<GanttTableColumn> schema = GanttTableSchema.Default.Columns;
        for (int index = 1; index <= schema.Count; index++)
        {
            if (schema[index - 1].IsHidden)
            {
                continue;
            }

            Excel.ListColumn column = GetColumnAt(columns, index);
            Excel.Range entireColumn = GetEntireColumn(GetColumnRange(column));
            if (ReadHiddenFlag(entireColumn))
            {
                continue;
            }

            for (int pass = 0; pass < _widthCorrectionPasses; pass++)
            {
                if (ReadColumnWidthCharacters(entireColumn) is not { } characters
                    || ReadColumnWidthPoints(entireColumn) is not { } points
                    || ExcelWorkbookInitialiser.CorrectedColumnWidthCharacters(
                        characters, points, targetPt) is not { } corrected)
                {
                    break;
                }

                SetColumnWidthCharacters(entireColumn, corrected);
            }
        }
    }

    /// <summary>Applies the theme's header fill and header type to the table's header row.</summary>
    /// <param name="table">The visible data table.</param>
    /// <remarks>
    /// The header's fill, type and text colour are the chart theme's; Excel's table style
    /// keeps every border it draws inside the table (owner ruling 2026-11-13).
    /// </remarks>
    internal virtual void ApplyHeaderFormat(Excel.ListObject table)
    {
        Excel.Range header = table.HeaderRowRange;
        Excel.Font font = header.Font;
        ApplyHeaderType(font);

        // The fill's pair, written with it: the recovery mirror must produce the same
        // readable header the initialiser does, or a rebuilt workbook shows an invisible
        // header (live evidence 2026-11-14).
        font.Color = GanttTableAppearance.HeaderTextColour.ARGB;
        Excel.Interior interior = header.Interior;
        interior.Color = GanttTableAppearance.HeaderFill.ARGB;
    }

    /// <summary>Writes the theme's header type onto a header row's font.</summary>
    /// <param name="font">The header row's font.</param>
    /// <remarks>
    /// The bold flag is written rather than left alone: Excel's table style bolds a header
    /// row, and the ruling (2026-11-14) is that the header matches the chart's regular,
    /// 9pt period band. The initialiser writes through this same seam, so a repaired
    /// workbook and a freshly initialised one cannot disagree about the header's type.
    /// </remarks>
    internal virtual void ApplyHeaderType(Excel.Font font)
    {
        font.Name = GanttTableAppearance.FontFamily;
        font.Size = GanttTableAppearance.HeaderFontSizePt;
        font.Bold = GanttTableAppearance.HeaderIsBold;
    }

    /// <summary>
    /// Recolours every border of the table and gives its outside edge the frame's weight.
    /// </summary>
    /// <param name="table">The visible data table.</param>
    /// <remarks>
    /// <c>Borders.Color</c> sets the colour of every border the range contains and leaves each
    /// border's line style and weight alone: the table style owns the interior grid, the theme
    /// owns the colour. The outside edge is the one exception (owner ruling 2026-11-14): it
    /// takes the chart frame's weight, so the two boundaries meet at the same 1pt.
    /// </remarks>
    internal virtual void ApplyBorderColour(Excel.ListObject table)
    {
        Excel.Range range = table.Range;
        Excel.Borders borders = range.Borders;
        borders.Color = GanttTableAppearance.BorderColour.ARGB;
        foreach (Excel.XlBordersIndex edge in _outsideBorderEdges)
        {
            // Excel's cell-border weights are a closed set, not a point width: xlThin is
            // the 1pt weight, which is the frame token's default (MajorBoundaryPt).
            SetBorderWeight(borders, edge, Excel.XlBorderWeight.xlThin);
        }
    }

    /// <summary>Writes one border's weight.</summary>
    /// <param name="borders">The table range's border collection.</param>
    /// <param name="edge">Which border to write.</param>
    /// <param name="weight">The weight to write.</param>
    /// <remarks>
    /// <c>Borders.Item</c> is an indexed COM property, so it is a documented seam: expression
    /// trees cannot contain it (CS0855) and the contract tests substitute this member. The one
    /// proxy is held in a local rather than chained.
    /// </remarks>
    internal virtual void SetBorderWeight(
        Excel.Borders borders,
        Excel.XlBordersIndex edge,
        Excel.XlBorderWeight weight)
    {
        Excel.Border border = borders[edge];
        border.Weight = weight;
    }

    /// <summary>Applies the theme's body font family and size to a whole worksheet column.</summary>
    /// <param name="entireColumn">The worksheet column behind the table column.</param>
    /// <remarks>
    /// One proxy held locally rather than chained through <c>range.Font.Name</c>, per the COM
    /// rule; a chained set would also leak an un-released <c>Font</c> proxy per column.
    /// </remarks>
    private void ApplyBodyFont(Excel.Range entireColumn) => SetFont(
        entireColumn,
        GanttTableAppearance.FontFamily,
        GanttTableAppearance.BodyFontSizePt);

    /// <summary>Middle-aligns a whole worksheet column.</summary>
    /// <param name="entireColumn">The worksheet column behind the table column.</param>
    private void ApplyVerticalCentre(Excel.Range entireColumn) =>
        SetVerticalAlignment(entireColumn, Excel.XlVAlign.xlVAlignCenter);

    /// <summary>Applies the column's horizontal alignment to a whole worksheet column.</summary>
    /// <param name="entireColumn">The worksheet column behind the table column.</param>
    /// <param name="alignment">The column's alignment, from the Core appearance authority.</param>
    private void ApplyHorizontalAlignment(Excel.Range entireColumn, GanttCellAlignment alignment) =>
        SetHorizontalAlignment(
            entireColumn,
            alignment == GanttCellAlignment.Centre
                ? Excel.XlHAlign.xlHAlignCenter
                : Excel.XlHAlign.xlHAlignLeft);

    /// <summary>
    /// Writes the date format onto a date column's whole worksheet column, unless it
    /// already carries it.
    /// </summary>
    /// <param name="entireColumn">The worksheet column behind the table column.</param>
    /// <remarks>
    /// The whole column rather than the table body, for the reason the initialiser
    /// states: the empty cells and the rows that do not exist yet are the ones that
    /// otherwise keep General and render a stored date as its serial number. The
    /// read-before-write keeps a repair from dirtying a sheet that already matches.
    /// <para>
    /// The pattern is <c>dd-mmm-yy</c> (<see cref="GanttDateDisplayFormat.DdMMMyy"/>), the
    /// same one the initialiser writes (owner ruling 2026-11-14). A repair and a fresh
    /// Initialise must not disagree about the format of the same column.
    /// </para>
    /// </remarks>
    private void ApplyDateColumnFormat(Excel.Range entireColumn)
    {
        string pattern = GanttDateFormatting.WorksheetPatternFor(GanttDateDisplayFormat.DdMMMyy);
        if (string.Equals(ReadNumberFormat(entireColumn), pattern, StringComparison.Ordinal))
        {
            return;
        }

        SetNumberFormat(entireColumn, pattern);
    }

    private static bool ReadHiddenFlag(Excel.Range range) => range.Hidden switch
    {
        bool flag => flag,
        null => false,
        _ => bool.TryParse(
            Convert.ToString(range.Hidden, CultureInfo.InvariantCulture),
            out bool parsed) && parsed,
    };

    // ---- Test seams ----

    /// <summary>
    /// Maps a one-based schema position to the worksheet column it occupies.
    /// </summary>
    /// <param name="columnIndex">The one-based schema position.</param>
    /// <returns>The one-based worksheet column.</returns>
    /// <remarks>
    /// The table starts at <see cref="GanttSheetLayout.TableOriginColumnIndex"/>, so
    /// column 1 of the schema is column B, not column A. Writing the schema position
    /// directly is what a repair would do to a sheet laid out under the current
    /// contract, and it would land every header one column left of its own table.
    /// </remarks>
    private static int HeaderColumn(int columnIndex) =>
        GanttSheetLayout.TableOriginColumnIndex + columnIndex - 1;

    private void SetHeaderValueOrBlank(Excel.Worksheet target, int columnIndex, string? value)
    {
        object? current = GetHeaderValue(target, columnIndex);
        if (!string.Equals(
                Convert.ToString(current, CultureInfo.InvariantCulture),
                value,
                StringComparison.Ordinal))
        {
            SetHeaderValue(target, columnIndex, value);
        }
    }

}
