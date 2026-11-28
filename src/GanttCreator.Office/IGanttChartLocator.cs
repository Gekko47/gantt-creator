using GanttCreator.Core;

namespace GanttCreator.Office;

/// <summary>
/// Resolves which chart sheet a workbook has and which one a command may act on (ADR-0078 D4).
/// </summary>
/// <remarks>
/// <para>
/// This is the single answer to "which table is the Gantt table" once more than one chart exists. The
/// adapter threading in R11.3b replaces every adapter's own table walk with a call here; until that
/// lands, the single implementation is the seam and the readers are unchanged, which is deliberate:
/// a half-threaded locator is exactly the split-brain the ADR forbids.
/// </para>
/// <para>
/// A command with no active chart refuses. <see cref="FindActiveChart"/> returns
/// <see langword="null"/> rather than choosing the first chart, because choosing would write to a
/// sheet the user is not looking at.
/// </para>
/// </remarks>
public interface IGanttChartLocator
{
    /// <summary>
    /// The chart the active sheet names, or the only chart when there is exactly one.
    /// </summary>
    /// <returns>The resolved chart, or <see langword="null"/> when none can be named.</returns>
    GanttChartRef? FindActiveChart();

    /// <summary>
    /// Every chart in the active workbook, ordered by table ordinal and then sheet name.
    /// </summary>
    /// <returns>The resolved charts; empty when the workbook has none.</returns>
    IReadOnlyList<GanttChartRef> FindAllCharts();

    /// <summary>
    /// The chart a worksheet names.
    /// </summary>
    /// <param name="sheetName">The worksheet name.</param>
    /// <returns>The matching chart, or <see langword="null"/>.</returns>
    GanttChartRef? FindChartForSheet(string sheetName);
}
