namespace GanttCreator.Core;

/// <summary>
/// The chart one operation acts on, carried as a value rather than as an ambient lookup.
/// </summary>
/// <remarks>
/// <para>
/// <b>Why a type rather than a <see cref="GanttChartRef"/> parameter.</b> The plan's C5 phase
/// (ADR-0078, plan §15.4) wants one value to cross every layer of a refresh, an export and a ribbon
/// write, so that no layer reconstructs it and no layer substitutes a default. A bare reference
/// parameter can be replaced by <see langword="null"/> at any call site and still compile; a
/// construct-once context cannot be constructed without a chart.
/// </para>
/// <para>
/// <b>What it does NOT carry.</b> §15.4 also sketched an <c>EffectiveSettings</c> member. It is
/// deliberately absent: the configuration read already resolves the settings for a chart through the
/// Office-side chart-scoped reader, and C2 closed as already satisfied on that basis. A second copy
/// here would be a second authority for the same map, which is the defect §13.1 removed from the
/// refresh pipeline.
/// </para>
/// </remarks>
public sealed class ChartContext
{
    private ChartContext(GanttChartRef chart)
    {
        Chart = chart;
    }

    /// <summary>Gets the chart every layer of the operation acts on.</summary>
    public GanttChartRef Chart { get; }

    /// <summary>
    /// Creates the context for one chart.
    /// </summary>
    /// <param name="chart">The chart the operation acts on.</param>
    /// <returns>The context carrying that chart.</returns>
    /// <exception cref="ArgumentNullException">
    /// Thrown when <paramref name="chart"/> is <see langword="null"/>. A null chart is not a
    /// sentinel for the default chart: the default chart is a real
    /// <see cref="GanttChartRef"/> whose id is <see cref="GanttChartId.Default"/>, so a caller that
    /// has not resolved a chart has not decided what the operation acts on.
    /// </exception>
    public static ChartContext Create(GanttChartRef? chart) =>
        chart is null
            ? throw new ArgumentNullException(
                nameof(chart),
                "A chart context needs the chart the operation acts on; pass the default chart's ref, not null.")
            : new ChartContext(chart);
}
