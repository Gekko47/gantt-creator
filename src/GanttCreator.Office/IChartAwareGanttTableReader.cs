using GanttCreator.Core;

namespace GanttCreator.Office;

/// <summary>
/// A table reader that can be pointed at one chart for a single read (ADR-0078 D10).
/// </summary>
/// <remarks>
/// Separate from <see cref="IGanttTableReader"/> so every existing fake and wrapper keeps
/// compiling unchanged: the orchestrator asks a reader for the event-time chart only when it
/// implements this interface, and otherwise performs the historical first-match read. The chart
/// is per call, not per instance, because the scheduler captures it when the change happens and
/// the pass runs later.
/// </remarks>
public interface IChartAwareGanttTableReader
{
    /// <summary>
    /// Reads the requested chart's table, or the historical first-match table when
    /// <paramref name="chart"/> is <see langword="null"/>.
    /// </summary>
    /// <param name="chart">The chart the change was captured against, or <see langword="null"/>.</param>
    /// <returns>The typed read outcome.</returns>
    GanttTableReadOutcome ReadForChart(GanttChartRef? chart);

    /// <summary>
    /// Reads the requested chart's table, limited to the given worksheet row numbers.
    /// </summary>
    /// <param name="chart">The chart the rows belong to, or <see langword="null"/>.</param>
    /// <param name="rowNumbers">The one-based worksheet row numbers to read.</param>
    /// <returns>The typed read outcome.</returns>
    /// <remarks>
    /// The targeted read was previously reachable only through
    /// <see cref="IGanttTableReader.Read(IReadOnlyList{int})"/>, which reads with whichever chart the
    /// reader was CONSTRUCTED with — null in production. A chart-scoped wrapper could therefore
    /// scope the whole-table read and leave this one on the first chart (plan §13.2 R6), so the
    /// chart is explicit here and the wrapper scopes both.
    /// </remarks>
    GanttTableReadOutcome ReadRowsForChart(GanttChartRef? chart, IReadOnlyList<int> rowNumbers);
}
