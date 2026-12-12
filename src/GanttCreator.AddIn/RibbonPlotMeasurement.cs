using System.Globalization;
using GanttCreator.Core;
using GanttCreator.Core.Scene;
using GanttCreator.Office;

namespace GanttCreator.AddIn;

/// <summary>
/// One panel measurement's facts: the plot width it produces, the measured row-driven
/// plot height, and the measured inputs a width change needs to recompute both.
/// </summary>
/// <param name="WidthPt">The plot width in points, or null when no measurement is possible.</param>
/// <param name="HeightPt">The measured live plot height in points, or null when none.</param>
/// <param name="PanelRightPt">The measured table right edge, in points.</param>
/// <param name="LeftChromePt">The left chrome the width subtraction uses, in points.</param>
/// <param name="RightChromePt">The right chrome (margin and outer padding), in points.</param>
/// <remarks>
/// The height is the live plot's own height, which is exactly what the owner ruled the
/// stored <c>SizeHeightCm</c> must mirror: "read live from the plot". It is not a page
/// dimension and not an export canvas.
/// </remarks>
internal readonly record struct PlotMeasurement(
    double? WidthPt,
    double? HeightPt,
    double PanelRightPt,
    double LeftChromePt,
    double RightChromePt)
{
    /// <summary>Gets whether a panel measurement actually succeeded.</summary>
    public bool Measured => PanelRightPt > 0;

    /// <summary>
    /// Gets the smallest composition width that still leaves a readable plot, in points.
    /// </summary>
    public double WorkableMinimumWidthPt =>
        PanelRightPt + LeftChromePt + RightChromePt + PlotGeometryResolver.MinimumPlotWidthPt;
}

/// <summary>Panel measurement for the ribbon plot readouts, extracted from <see cref="RibbonStateService"/>.</summary>
internal sealed class RibbonPlotMeasurement
{
    private readonly Func<RibbonState> _state;
    private readonly Func<IPanelGridMeasurementPort?> _port;
    private readonly Func<(bool Succeeded, GanttChartRef? Chart)> _chartTarget;
    private readonly Action<string> _writeTechnicalRecord;
    private readonly Func<GanttChartRef?> _activeChart;
    private readonly Func<IReadOnlySet<string>> _hiddenColumns;
    private readonly string _outerPaddingToken;

    internal RibbonPlotMeasurement(
        Func<RibbonState> state,
        Func<IPanelGridMeasurementPort?> port,
        Func<(bool Succeeded, GanttChartRef? Chart)> chartTarget,
        Action<string> writeTechnicalRecord,
        Func<GanttChartRef?> activeChart,
        Func<IReadOnlySet<string>> hiddenColumns,
        string outerPaddingToken)
    {
        _state = state;
        _port = port;
        _chartTarget = chartTarget;
        _writeTechnicalRecord = writeTechnicalRecord;
        _activeChart = activeChart;
        _hiddenColumns = hiddenColumns;
        _outerPaddingToken = outerPaddingToken;
    }

    /// <summary>
    /// Measures the panel once and derives the plot width, the live plot height and the
    /// inputs a width change needs to recompute both without a second host call.
    /// </summary>
    /// <param name="hidden">The hidden set the measurement must honour.</param>
    /// <returns>The measurement; <see cref="PlotMeasurement.Measured"/> is false when none.</returns>
    /// <remarks>
    /// The width uses the SAME subtraction <see cref="PlotGeometryResolver.MeasurePlotWidth"/>
    /// performs, read through that authority so the displayed figure and the rendered plot
    /// cannot drift. The height is the measured body height the resolver's live plot uses.
    /// </remarks>
    internal PlotMeasurement MeasurePlot(IReadOnlySet<string> hidden)
    {
        RibbonState state = _state();
        SizePreset? preset = state.Preset;
        if (preset is null)
        {
            return default;
        }

        IPanelGridMeasurementPort? port = _port();
        if (port is null)
        {
            return default;
        }

#pragma warning disable CA1031
        try
        {
            // ADR-0078 D4: the boxes describe the active chart, so the measurement of its panel
            // must be that chart's table, not the workbook's first one. With a locator wired and
            // no chart on the active sheet there is no correct target, so the refusal is recorded
            // and the readout keeps its previous value instead of reporting the first chart's
            // panel (plan §15.5 C7).
            (bool chartOk, GanttChartRef? activeChart) = _chartTarget();
            if (!chartOk)
            {
                RecordMeasureRefusal("NoActiveChart");
                return default;
            }

            PanelGridOutcome outcome = port.Measure(MeasuredColumns(hidden), null, activeChart);
            if (!outcome.Succeeded || outcome.Grid is null)
            {
                RecordMeasureRefusal(outcome.Refusal?.ToString() ?? "none");
                return default;
            }

            PanelCellGrid grid = outcome.Grid;
            double marginPt = state.IsCustomSize
                ? 0
                : GanttPlotMargins.MarginPt(state.Margin, state.MarginCm);
            // Same chrome split the Refresh pipeline uses: the plot starts the measured
            // inset inside the anchor column (GanttSheetLayout.LivePlotOriginInsetPt, so
            // its shapes anchor in a visible column), so the R5.2 margin (twice) plus the
            // frame's outer padding rides on the right. Reading the SAME three numbers the
            // factory passes is what keeps the displayed width the width that is rendered.
            double chrome = GanttCatalogues.MetricDefault(_outerPaddingToken);
            double leftChrome = GanttSheetLayout.LivePlotOriginInsetPt;
            double rightChrome = (marginPt * 2) + chrome;
            return new PlotMeasurement(
                PlotGeometryResolver.MeasurePlotWidth(
                    preset,
                    grid.PanelRightPt,
                    leftChromePt: leftChrome,
                    rightChromePt: rightChrome),
                grid.TotalRowHeightPt > 0 ? grid.TotalRowHeightPt : null,
                grid.PanelRightPt,
                leftChrome,
                rightChrome);
        }
        catch (Exception exception)
        {
            RecordMeasureRefusal(exception.GetType().Name);
            return default;
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Records one refused panel measurement, with the chart it was taken for.
    /// </summary>
    /// <param name="reason">The typed refusal, or the exception type that replaced it.</param>
    /// <remarks>
    /// A refused measurement is merged into the snapshot as "keep the previous value", so the stale
    /// width it leaves behind is indistinguishable from a fresh one — the owner's "cannot measure the
    /// width" left no trace at all (plan §12.4). One record per refusal is enough to tell a refused
    /// probe from a successful one that happened to return the same number. Never throws: it runs
    /// inside a ribbon callback, and the sink degrades internally.
    /// </remarks>
    internal void RecordMeasureRefusal(string reason) =>
        _writeTechnicalRecord(
            string.Create(
                CultureInfo.InvariantCulture,
                $"gantt.ribbon measure refused={reason} chart={_activeChart()?.Id.Value ?? "none"} columns={MeasuredColumns(_hiddenColumns()).Count}"));

    /// <summary>
    /// Applies one measurement to the snapshot, keeping previously known values when this
    /// measurement produced none.
    /// </summary>
    /// <param name="state">The snapshot to update.</param>
    /// <param name="measurement">The measurement to apply.</param>
    /// <returns>The updated snapshot.</returns>
    /// <remarks>
    /// A refusal (no writer, no host, a transient COM failure) reports no height and no
    /// width. Overwriting with null would blank a good readout and forget the height mirror,
    /// so the merge keeps the last known value instead.
    /// </remarks>
    internal static RibbonState WithMeasurement(RibbonState state, PlotMeasurement measurement) =>
        state with
        {
            PlotWidthPt = measurement.WidthPt ?? state.PlotWidthPt,
            PlotHeightPt = measurement.HeightPt ?? state.PlotHeightPt,
            SizeHeightCm = measurement.HeightPt is { } heightPt && heightPt > 0
                ? heightPt / (10.0 * SizePresets.PointsPerMillimetre)
                : state.SizeHeightCm,
        };

    /// <summary>
    /// The display names of the visible table columns, in panel order, for one hidden set.
    /// </summary>
    /// <param name="hidden">The user's hidden set; an empty set measures every visible column.</param>
    /// <returns>The columns the live measurement port measures.</returns>
    /// <remarks>
    /// <see cref="GanttColumnVisibility.VisibleColumns"/> is the single authority, so a
    /// hidden column is never measured (R4.8A D5: a hidden column reports width 0 and the
    /// grid refuses it) and an all-hidden set measures nothing (ADR-0065 D4).
    /// </remarks>
    internal static List<string> MeasuredColumns(IReadOnlySet<string> hidden) =>
        [.. GanttColumnVisibility.VisibleColumns(hidden)];
}
