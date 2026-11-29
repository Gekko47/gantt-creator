using System.Runtime.InteropServices;
using GanttCreator.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

/// <summary>
/// Excel adapter for the confirmed orphan prune (ADR-0078 D11).
/// </summary>
/// <remarks>
/// <para>
/// An orphan is a <c>tblGanttChartSettings</c> chart id that no resolved chart carries. Its rows are
/// removed through the same scoped writer the settings editors use — an empty map is the "no rows for
/// this chart" write, so no new table syntax exists — and its persisted highlight name is deleted from
/// the workbook. Both halves belong to one chart, so pruning only one would leave state that can never
/// load again.
/// </para>
/// <para>
/// The pass never touches the default chart: its settings ARE the global rows and its highlight name is
/// the historical shared one.
/// </para>
/// </remarks>
public class ExcelOrphanChartSettingsPruner(
    object? application,
    IGanttChartLocator? chartLocator = null,
    IConfigCatalogueReader? catalogueReader = null,
    IConfigCatalogueWriter? catalogueWriter = null,
    IWorksheetProtectionGuard? protectionGuard = null)
    : IOrphanChartSettingsPruner
{
    private static readonly IReadOnlyDictionary<string, string?> _noRows =
        new Dictionary<string, string?>(StringComparer.Ordinal);

    private readonly Excel.Application? _application = application as Excel.Application;
    private readonly IGanttChartLocator _chartLocator = chartLocator ?? new ExcelGanttChartLocator(application);
    private readonly IConfigCatalogueReader _catalogueReader =
        catalogueReader ?? new ExcelConfigCatalogueReader(application);
    private readonly IConfigCatalogueWriter _catalogueWriter =
        catalogueWriter ?? new ExcelConfigCatalogueWriter(application, protectionGuard);
    private readonly IWorksheetProtectionGuard _protectionGuard =
        protectionGuard ?? new ExcelWorksheetProtectionGuard(application);

    /// <inheritdoc />
    public OrphanChartSettingsPruneOutcome Prune()
    {
        ProtectionGuardOutcome protection = _protectionGuard.Query();
        if (protection == ProtectionGuardOutcome.NoActiveWorkbook)
        {
            return OrphanChartSettingsPruneOutcome.Refused(OrphanChartSettingsPruneRefusal.NoActiveWorkbook);
        }

        if (protection == ProtectionGuardOutcome.WorkbookStructureProtected)
        {
            return OrphanChartSettingsPruneOutcome.Refused(OrphanChartSettingsPruneRefusal.TargetProtected);
        }

        ConfigReadOutcome read = _catalogueReader.Read();
        if (!read.Succeeded || read.ChartSettings.Count == 0)
        {
            return read.Succeeded
                ? OrphanChartSettingsPruneOutcome.Ok(0)
                : OrphanChartSettingsPruneOutcome.Refused(OrphanChartSettingsPruneRefusal.CatalogueUnreadable);
        }

        HashSet<GanttChartId> known = [.. _chartLocator.FindAllCharts().Select(chart => chart.Id)];
        GanttChartId[] orphans =
        [
            .. read.ChartSettings.Keys
                .Where(id => !id.IsDefault && !known.Contains(id))
                .OrderBy(id => id.Value, StringComparer.Ordinal),
        ];

        int pruned = 0;
        foreach (GanttChartId orphan in orphans)
        {
            ConfigWriteOutcome write = _catalogueWriter.WriteChartSettings(orphan, _noRows);
            if (!write.Succeeded)
            {
                return OrphanChartSettingsPruneOutcome.Refused(OrphanChartSettingsPruneRefusal.WriteFailed);
            }

            if (!DeleteHighlightName(orphan))
            {
                return OrphanChartSettingsPruneOutcome.Refused(OrphanChartSettingsPruneRefusal.NameDeleteFailed);
            }

            pruned++;
        }

        return OrphanChartSettingsPruneOutcome.Ok(pruned);
    }

    /// <summary>Deletes one chart's persisted highlight name. Test seam.</summary>
    /// <param name="chartId">The orphaned chart identity.</param>
    /// <returns><see langword="true"/> when the name is gone; false when the host refused.</returns>
    internal virtual bool DeleteHighlightName(GanttChartId chartId)
    {
        Excel.Application? app = _application;
        Excel.Workbook? workbook = app is null ? null : GetActiveWorkbook(app);
        if (workbook is null)
        {
            return false;
        }

        string target = ExcelRowWarningHighlighter.HighlightsNameForId(chartId);
        Excel.Names names = workbook.Names;
        try
        {
            foreach (object? entry in names)
            {
                try
                {
                    if (entry is Excel.Name definedName
                        && string.Equals(definedName.Name, target, StringComparison.OrdinalIgnoreCase))
                    {
                        definedName.Delete();
                        return true;
                    }
                }
                finally
                {
                    ComProxyRelease.Release(entry);
                }
            }
        }
        catch (COMException)
        {
            return false;
        }
        finally
        {
            ComProxyRelease.Release(names);
        }

        // No persisted name is the successful case: the highlight half is already gone.
        return true;
    }

    /// <summary>Reads the active workbook. Test seam.</summary>
    /// <param name="application">The application object.</param>
    /// <returns>The active workbook, or null.</returns>
    internal virtual Excel.Workbook? GetActiveWorkbook(Excel.Application application) =>
        application.ActiveWorkbook;
}
