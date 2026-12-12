using System.Globalization;
using GanttCreator.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

public partial class ExcelWorkbookRecovery
{
    private WorkbookRecoveryInspection InspectStructureRepair(
        Excel.Sheets sheets,
        bool configurationPresent,
        bool configurationMissing,
        bool configurationNeedsRename)
    {
        if (!TryFindTable(sheets, out Excel.Worksheet? worksheet, out Excel.ListObject? table)
            || worksheet is null
            || table is null)
        {
            return Refused(WorkbookRecoveryRefusalReason.TargetMissing, configurationPresent);
        }

        Excel.ListColumns columns = GetTableColumns(table);
        int count = GetColumnCount(columns);
        List<string> columnHeaders = new(count);
        for (int index = 1; index <= count; index++)
        {
            columnHeaders.Add(GetColumnName(GetColumnAt(columns, index)));
        }

        GanttTableStructureRepairPlan plan = GanttTableStructureRepair.Plan(columnHeaders);
        bool canRepair = plan.Succeeded;
        return new WorkbookRecoveryInspection(
            TableReadable: false,
            TablePresent: true,
            configurationPresent,
            NeedsRecovery: canRepair,
            GetSheetName(worksheet),
            BodyRowCount: 0,
            HeaderPlan: null,
            plan,
            RequiresConfirmation: false,
            ConfirmationMessage: null,
            canRepair ? null : WorkbookRecoveryRefusalReason.TableStructureRefused)
        {
            NeedsConfigurationRecovery = configurationMissing,
            NeedsConfigurationRename = configurationNeedsRename,
        };
    }

    private WorkbookRecoveryInspection InspectRebuild(
        Excel.Sheets sheets,
        bool configurationPresent,
        bool configurationMissing,
        bool configurationNeedsRename)
    {
        List<Excel.Worksheet> labelled = FindChartSheets(sheets);
        if (_chart is { } repairing)
        {
            // Repair is scoped to the chart sheet the user is on. The rebuild path can create or
            // adopt a sheet, so letting it choose any other chart would move their work elsewhere
            // (owner report 2026-11-30); a chart whose sheet vanished is a typed refusal instead.
            if (!TryFindSheetByName(sheets, repairing.SheetName, out Excel.Worksheet? chartSheet)
                || chartSheet is null)
            {
                return Refused(WorkbookRecoveryRefusalReason.TargetMissing, configurationPresent);
            }

            labelled = [chartSheet];
        }

        if (labelled.Count == 0)
        {
            return !configurationPresent
                ? Refused(WorkbookRecoveryRefusalReason.TargetMissing)
                : new WorkbookRecoveryInspection(
                    TableReadable: false,
                    TablePresent: false,
                    ConfigurationPresent: true,
                    NeedsRecovery: true,
                    TargetSheetName: null,
                    BodyRowCount: 0,
                    HeaderPlan: null,
                    StructurePlan: null,
                    RequiresConfirmation: true,
                    ConfirmationMessage:
                        "The Gantt worksheet is missing. Fix can create a new empty one from the stored configuration. Your schedule rows are not restored. Continue?",
                    Refusal: null)
                {
                    NeedsGanttSheet = true,
                    NeedsConfigurationRename = configurationNeedsRename,
                };
        }

        if (labelled.Count > 1)
        {
            // ADR-0078 D11: ambiguity survives only when no active chart resolves. A user looking at
            // one of the charts gets that chart repaired; the refusal is for "several charts, none
            // named", where choosing would repair a sheet they are not looking at.
            GanttChartRef? active = _chartLocator.FindActiveChart();
            Excel.Worksheet? chosen = active is null
                ? null
                : labelled.FirstOrDefault(sheet =>
                    string.Equals(GetSheetName(sheet), active.SheetName, StringComparison.OrdinalIgnoreCase));
            if (chosen is null)
            {
                return Refused(WorkbookRecoveryRefusalReason.TargetAmbiguous, configurationPresent);
            }

            labelled = [chosen];
        }

        Excel.Worksheet target = labelled[0];
        Excel.ListObject? foreignTable = GetSingleTable(target);
        if (foreignTable is not null)
        {
            GanttTableHeaderAlignmentPlan? identity = BuildHeaderPlan(target);
            bool provesGanttChart =
                identity is { Outcome: GanttTableHeaderAlignmentOutcome.Aligned }
                && HasPlotAnchor(target);
            return provesGanttChart
                ? new WorkbookRecoveryInspection(
                    TableReadable: false,
                    TablePresent: true,
                    configurationPresent,
                    NeedsRecovery: true,
                    GetSheetName(target),
                    BodyRowCount: 0,
                    HeaderPlan: null,
                    StructurePlan: null,
                    RequiresConfirmation: false,
                    ConfirmationMessage: null,
                    Refusal: null)
                {
                    NeedsConfigurationRecovery = configurationMissing,
                    NeedsConfigurationRename = configurationNeedsRename,
                    NeedsTableRename = true,
                    TargetTableName = GetTableName(foreignTable),
                }
                : Refused(WorkbookRecoveryRefusalReason.TargetHasForeignTable, configurationPresent);
        }

        if (HasAnyTable(target))
        {
            return Refused(WorkbookRecoveryRefusalReason.TargetHasForeignTable, configurationPresent);
        }

        ProtectionGuardOutcome protection = _protectionGuard.QueryTarget(target);
        if (protection != ProtectionGuardOutcome.NotProtected)
        {
            return Refused(
                protection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? WorkbookRecoveryRefusalReason.NoActiveWorkbook
                    : WorkbookRecoveryRefusalReason.TargetProtected,
                configurationPresent);
        }

        GanttTableHeaderAlignmentPlan? headerPlan = BuildHeaderPlan(target);
        if (headerPlan is null || !headerPlan.Succeeded)
        {
            return new WorkbookRecoveryInspection(
                TableReadable: false,
                TablePresent: false,
                configurationPresent,
                NeedsRecovery: false,
                GetSheetName(target),
                BodyRowCount: 0,
                headerPlan,
                StructurePlan: null,
                RequiresConfirmation: false,
                ConfirmationMessage: null,
                WorkbookRecoveryRefusalReason.HeaderMisaligned);
        }

        int bodyRowCount = CountBodyRows(target);
        bool confirm = bodyRowCount > 0;
        string? message = confirm
            ? string.Create(
                CultureInfo.InvariantCulture,
                $"Fix will rebuild tblGanttData on '{target.Name}' and adopt {bodyRowCount} existing row(s). Continue?")
            : null;

        return new WorkbookRecoveryInspection(
            TableReadable: false,
            TablePresent: false,
            configurationPresent,
            NeedsRecovery: true,
            GetSheetName(target),
            bodyRowCount,
            headerPlan,
            StructurePlan: null,
            confirm,
            message,
            Refusal: null)
        {
            NeedsConfigurationRecovery = configurationMissing,
            NeedsConfigurationRename = configurationNeedsRename,
        };
    }

    private static WorkbookRecoveryRefusalReason? RefusalForConfigState(ConfigSheetState state) =>
        state switch
        {
            ConfigSheetState.Present => null,
            ConfigSheetState.Missing => null,
            ConfigSheetState.Renamed => null,
            ConfigSheetState.NameCollision => WorkbookRecoveryRefusalReason.ConfigurationNameCollision,
            ConfigSheetState.Ambiguous => WorkbookRecoveryRefusalReason.ConfigurationAmbiguous,
            ConfigSheetState.AmbiguousCandidate =>
                WorkbookRecoveryRefusalReason.ConfigurationCandidateAmbiguous,
            ConfigSheetState.Unrecognised => WorkbookRecoveryRefusalReason.ConfigurationUnrecognised,
            _ => null,
        };

    private static WorkbookRecoveryInspection Refused(
        WorkbookRecoveryRefusalReason refusal,
        bool configurationPresent = false) =>
        new(
            TableReadable: false,
            TablePresent: false,
            configurationPresent,
            NeedsRecovery: false,
            TargetSheetName: null,
            BodyRowCount: 0,
            HeaderPlan: null,
            StructurePlan: null,
            RequiresConfirmation: false,
            ConfirmationMessage: null,
            refusal);

    private GanttTableHeaderAlignmentPlan? BuildHeaderPlan(Excel.Worksheet target)
    {
        IReadOnlyList<GanttTableColumn> schema = GanttTableSchema.Default.Columns;
        string?[] values = new string?[schema.Count];
        for (int index = 0; index < schema.Count; index++)
        {
            object? value = GetHeaderValue(target, index + 1);
            values[index] = value is null ? null : Convert.ToString(value, CultureInfo.InvariantCulture);
        }

        return GanttTableHeaderAlignment.Plan(values);
    }

    private string?[] ReadHeaderValues(Excel.Worksheet target)
    {
        IReadOnlyList<GanttTableColumn> schema = GanttTableSchema.Default.Columns;
        string?[] values = new string?[schema.Count];
        for (int index = 0; index < schema.Count; index++)
        {
            object? value = GetHeaderValue(target, index + 1);
            values[index] = value is null ? null : Convert.ToString(value, CultureInfo.InvariantCulture);
        }

        return values;
    }

    private int CountBodyRows(Excel.Worksheet target)
    {
        int firstBodyRow = GanttSheetLayout.HeaderRowIndex + 1;
        int lastUsedRow = GetUsedRangeLastRow(target);
        if (lastUsedRow < firstBodyRow)
        {
            return 0;
        }

        IReadOnlyList<GanttTableColumn> schema = GanttTableSchema.Default.Columns;
        Excel.Range body = GetRange(target, firstBodyRow, 1, lastUsedRow, schema.Count);
        List<object?[]> rows = ExcelValue2Matrix.ReadRows(GetRangeValues(body));
        int count = rows.Count;
        while (count > 0 && rows[count - 1].All(IsBlank))
        {
            count--;
        }

        return count;
    }

    private static bool IsBlank(object? value) =>
        value is null || (value is string text && string.IsNullOrWhiteSpace(text));

    /// <summary>Whether a sheet carries a sheet-scoped chart identity.</summary>
    /// <param name="worksheet">The sheet to inspect.</param>
    /// <returns><see langword="true"/> when the identity name exists on it.</returns>
    /// <remarks>
    /// Indexed access through the existing name seams, not <c>foreach</c>: a COM collection's
    /// enumerator is not a member a contract test can supply, and the locator reads names the same way.
    /// </remarks>
    private bool HasChartIdentity(Excel.Worksheet worksheet)
    {
        Excel.Names names = worksheet.Names;
        try
        {
            int count = GetNameCount(names);
            for (int index = 1; index <= count; index++)
            {
                Excel.Name located = GetNameAt(names, index);
                try
                {
                    if (GanttWorkbookContract.IsChartIdName(GetNameText(located)))
                    {
                        return true;
                    }
                }
                finally
                {
                    ComProxyRelease.Release(located);
                }
            }
        }
        finally
        {
            ComProxyRelease.Release(names);
        }

        return false;
    }

    private bool TryFindSheetByName(
        Excel.Sheets sheets,
        string? name,
        out Excel.Worksheet? worksheet)
    {
        worksheet = null;
        if (string.IsNullOrWhiteSpace(name))
        {
            return false;
        }

        int count = GetSheetCount(sheets);
        for (int index = 1; index <= count; index++)
        {
            if (GetSheetAt(sheets, index) is Excel.Worksheet candidate
                && string.Equals(GetSheetName(candidate), name, StringComparison.OrdinalIgnoreCase))
            {
                worksheet = candidate;
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// Reads the recovery target's table through the one entry point (plan §15 C1). With no chart the
    /// target is the workbook's first chart — the default chart's table — which is what the deleted
    /// first-match read found (plan §16.12 C1c).
    /// </summary>
    /// <returns>The typed read outcome.</returns>
    private GanttTableReadOutcome ReadTable() =>
        _tableReader.Read(_chart ?? GanttChartContract.DefaultChart);

    private bool TryFindTable(
        Excel.Sheets sheets,
        out Excel.Worksheet? worksheet,
        out Excel.ListObject? table) =>
        GanttChartTableWalk.TryLocate(
            sheets,
            _chart,
            this,
            GanttChartContract.IsDataTableName,
            name => GetTableName(name),
            out worksheet,
            out table);

    // ---- ITableWalkSeams (explicit: the seams stay internal to this recovery) ----

    int ITableWalkSeams.GetSheetCount(Excel.Sheets sheets) => GetSheetCount(sheets);

    object? ITableWalkSeams.GetSheetAt(Excel.Sheets sheets, int index) => GetSheetAt(sheets, index);

    int ITableWalkSeams.GetListObjectCount(Excel.ListObjects objects) => GetTableCount(objects);

    Excel.ListObject? ITableWalkSeams.GetTableAt(Excel.ListObjects objects, int index) => GetTableAt(objects, index);

    void ITableWalkSeams.ReleaseAcquired(object? proxy) => ComProxyRelease.Release(proxy);

    private bool HasAnyTable(Excel.Worksheet worksheet)
    {
        Excel.ListObjects objects = worksheet.ListObjects;
        return GetTableCount(objects) > 0;
    }

    private bool HasPlotAnchor(Excel.Worksheet target)
    {
        Excel.Names names = target.Names;
        int count = GetNameCount(names);
        for (int index = 1; index <= count; index++)
        {
            if (GanttWorkbookContract.IsPlotAnchorName(GetNameText(GetNameAt(names, index))))
            {
                return true;
            }
        }

        return false;
    }

}
