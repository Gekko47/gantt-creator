using GanttCreator.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

/// <summary>Excel plot-anchor repair adapter.</summary>
/// <remarks>
/// The traversal is the shared <see cref="GanttChartTableWalk"/>, so this adapter releases every
/// proxy it acquires and does not return (D1), and with a chart it repairs only that chart's
/// anchor instead of the first contract table's.
/// </remarks>
public class ExcelPlotAnchorRepairer(object? application, IWorksheetProtectionGuard? protectionGuard = null)
    : IPlotAnchorRepairer, ITableWalkSeams
{
    private readonly Excel.Application? _application = application as Excel.Application;
    private readonly IWorksheetProtectionGuard _protectionGuard = protectionGuard ?? new ExcelWorksheetProtectionGuard(application);

    /// <inheritdoc />
    public PlotAnchorRepairOutcome Repair(GanttChartRef? chart = null)
    {
        Excel.Application? application = _application;
        Excel.Workbook? workbook = application?.ActiveWorkbook;
        if (workbook is null)
        {
            return PlotAnchorRepairOutcome.Refused(PlotAnchorRepairRefusalReason.NoActiveWorkbook);
        }

        if (!TryFindGanttTable(workbook.Sheets, chart, out Excel.Worksheet? gantt, out Excel.ListObject? table)
            || gantt is null
            || table is null)
        {
            return PlotAnchorRepairOutcome.Refused(PlotAnchorRepairRefusalReason.TableMissing);
        }

        ProtectionGuardOutcome protection = _protectionGuard.QueryTarget(gantt);
        if (protection != ProtectionGuardOutcome.NotProtected)
        {
            return PlotAnchorRepairOutcome.Refused(
                protection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? PlotAnchorRepairRefusalReason.NoActiveWorkbook
                    : PlotAnchorRepairRefusalReason.TargetProtected
            );
        }

        try
        {
            Excel.Names names = gantt.Names;
            string refersTo = GanttSheetLayout.BuildPlotAnchorRefersTo(gantt.Name);
            Excel.Name? existing = FindName(names, GanttWorkbookContract.PlotAnchorDefinedName);
            if (existing is null)
            {
                _ = names.Add(GanttWorkbookContract.PlotAnchorDefinedName, refersTo);
            }
            else
            {
                existing.RefersTo = refersTo;
            }

            return PlotAnchorRepairOutcome.Ok();
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            return PlotAnchorRepairOutcome.Refused(PlotAnchorRepairRefusalReason.NameWriteFailed);
        }
    }

    private bool TryFindGanttTable(
        Excel.Sheets sheets,
        GanttChartRef? chart,
        out Excel.Worksheet? worksheet,
        out Excel.ListObject? table) =>
        GanttChartTableWalk.TryLocate(
            sheets,
            chart,
            this,
            GanttChartContract.IsDataTableName,
            out worksheet,
            out table);

    private static Excel.Name? FindName(Excel.Names names, string nameText)
    {
        int count = names.Count;
        for (int index = 1; index <= count; index++)
        {
            Excel.Name candidate = names.Item(index);
            if (string.Equals(candidate.Name, nameText, StringComparison.OrdinalIgnoreCase))
            {
                return candidate;
            }
        }

        return null;
    }

    /// <summary>Test seam over the COM <c>Sheets.Count</c> property.</summary>
    internal virtual int GetSheetCount(Excel.Sheets sheets) => sheets.Count;

    /// <summary>Test seam over the COM parameterised <c>Sheets.Item</c> property.</summary>
    internal virtual Excel.Worksheet GetSheetAt(Excel.Sheets sheets, int index) => sheets[index];

    /// <summary>Test seam over the COM <c>ListObjects.Count</c> property.</summary>
    internal virtual int GetListObjectCount(Excel.ListObjects objects) => objects.Count;

    /// <summary>Test seam over the COM parameterised <c>ListObjects.Item</c> property.</summary>
    internal virtual Excel.ListObject GetTableAt(Excel.ListObjects objects, int index) => objects[index];

    int ITableWalkSeams.GetSheetCount(Excel.Sheets sheets) => GetSheetCount(sheets);

    object? ITableWalkSeams.GetSheetAt(Excel.Sheets sheets, int index) => GetSheetAt(sheets, index);

    int ITableWalkSeams.GetListObjectCount(Excel.ListObjects objects) => GetListObjectCount(objects);

    Excel.ListObject? ITableWalkSeams.GetTableAt(Excel.ListObjects objects, int index) => GetTableAt(objects, index);

    void ITableWalkSeams.ReleaseAcquired(object? proxy) => ComProxyRelease.Release(proxy);
}
