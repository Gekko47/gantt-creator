using GanttCreator.Core;
using GanttCreator.Office;

namespace GanttCreator.AddIn;

/// <summary>
/// The one place an export command obtains its chart-bound ports (plan §13.2).
/// </summary>
/// <remarks>
/// <para>
/// Three exports — Copy Editable, Send to PowerPoint and Export PNG — previously each constructed
/// <see cref="ExcelGanttTableReader"/>, <see cref="ExcelConfigCatalogueReader"/> and
/// <see cref="ExcelPanelGridMeasurement"/> with no chart. Every one of those adapters resolves the
/// workbook's FIRST chart when it is not told otherwise, so on a duplicated chart the preflight read
/// the wrong table, the wrong settings and the wrong panel while the protection window released the
/// chart the user was looking at. The result was an export of chart 1 and a refusal on the chart in
/// front of the user (owner report 2026-11-30).
/// </para>
/// <para>
/// Centralising the construction is the part that matters: a fourth export cannot be added
/// chart-less without editing this file, and a chart-less reader can no longer be built by accident
/// because there is no reason to write one.
/// </para>
/// </remarks>
internal static class ExportPorts
{
    /// <summary>Reads the given chart's table.</summary>
    /// <param name="application">The Excel application object.</param>
    /// <param name="chart">The chart being exported.</param>
    /// <returns>A reader whose whole-table and targeted reads are both that chart's.</returns>
    /// <remarks>
    /// The concrete wrapper type, not the port: after plan §16.12 C1c the port has no chart-less member
    /// to offer, so a caller that holds this value needs the type that does.
    /// </remarks>
    internal static ChartScopedTableReader TableReader(object? application, GanttChartRef chart) =>
        new(new ExcelGanttTableReader(application), chart);

    /// <summary>Reads the catalogues with the given chart's effective settings.</summary>
    /// <param name="application">The Excel application object.</param>
    /// <param name="chart">The chart being exported.</param>
    /// <returns>A reader whose settings are that chart's overrides over the globals.</returns>
    internal static IConfigCatalogueReader ConfigReader(object? application, GanttChartRef chart) =>
        new ChartScopedConfigReader(new ExcelConfigCatalogueReader(application), chart);

    /// <summary>Measures the given chart's panel.</summary>
    /// <param name="application">The Excel application object.</param>
    /// <param name="chart">The chart being exported.</param>
    /// <returns>A measurement port that always measures that chart.</returns>
    internal static IPanelGridMeasurementPort Measurement(object? application, GanttChartRef chart) =>
        new ChartScopedPanelMeasurement(new ExcelPanelGridMeasurement(application), chart);
}
