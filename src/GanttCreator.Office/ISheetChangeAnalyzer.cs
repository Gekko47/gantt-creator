using GanttCreator.Core;

namespace GanttCreator.Office;

/// <summary>
/// Analyzes a worksheet cell-change address to decide whether it should
/// trigger an automatic Gantt refresh. Chart-affecting table body columns
/// trigger auto-refresh; engine-derived <c>Duration</c> does not.
/// </summary>
/// <remarks>
/// The analyzer is Office-aware: it maps the changed range's Excel address
/// to table columns and compares the changed range with the chart-affecting
/// schema fields.
/// </remarks>
public interface ISheetChangeAnalyzer
{
    /// <summary>
    /// Gets whether a change at <paramref name="changedAddress"/> should
    /// trigger an automatic Gantt refresh.
    /// </summary>
    /// <param name="changedAddress">
    /// The Excel-style address of the changed range (for example
    /// <c>"Book.xlsx|Gantt Data!$C$5"</c>), or <see langword="null"/> when the
    /// address cannot be determined. Returns <see langword="false"/> when the
    /// address is null, unparseable, outside the active workbook's
    /// <c>tblGanttData</c> body, or affects only engine-derived columns.
    /// </param>
    /// <returns>
    /// <see langword="true"/> when the change warrants an automatic refresh;
    /// <see langword="false"/> otherwise.
    /// </returns>
    bool ShouldAutoRefresh(string? changedAddress);

    /// <summary>
    /// Gets whether a change at <paramref name="changedAddress"/> is a <c>Type</c> cell
    /// change (R5.23).
    /// </summary>
    /// <param name="changedAddress">
    /// The Excel-style address of the changed range, or <see langword="null"/>.
    /// </param>
    /// <returns>
    /// <see langword="true"/> when the changed range intersects the table body's
    /// <c>Type</c> column.
    /// </returns>
    bool IsTypeColumnChange(string? changedAddress);

    /// <summary>
    /// Names the chart the active sheet carries, so a command-scheduled pass renders the chart the
    /// user is looking at (ADR-0078 D7).
    /// </summary>
    /// <returns>
    /// The active chart, or <see langword="null"/> when the active sheet is not a chart sheet —
    /// including a one-chart workbook viewed from another sheet.
    /// </returns>
    /// <remarks>
    /// The command-scheduler arm of the resolver, and the reason a command's coalesced pass stopped
    /// rebuilding the workbook's first chart: a command cannot describe a change address, so without
    /// this the schedule carried no chart and the timer fell back to the historical first-match pass
    /// (owner report 2026-11-30: automatic refresh always redrew the first chart). A locator failure
    /// degrades to <see langword="null"/>; the pass then keeps the first-match path a one-chart
    /// workbook has always used.
    /// </remarks>
    GanttChartRef? ResolveActiveChart();

    /// <summary>
    /// Resolves the chart whose table the change landed in, so the scheduler can capture it at
    /// event time (ADR-0078 D10).
    /// </summary>
    /// <param name="changedAddress">The Excel-style address of the changed range, or <see langword="null"/>.</param>
    /// <returns>
    /// The owning chart, or <see langword="null"/> when the change is outside every Gantt table or
    /// the chart cannot be resolved (a one-chart workbook resolves to its default chart).
    /// </returns>
    /// <remarks>
    /// The address names its own sheet, so this is the event-resolver arm: it asks the locator which
    /// chart that sheet belongs to rather than reading the active sheet at pass time. A locator
    /// failure degrades to <see langword="null"/>; it never loses the change itself.
    /// </remarks>
    GanttChartRef? ResolveChangedChart(string? changedAddress);

    /// <summary>
    /// Gets whether a chart captured at event time still exists when its debounced pass runs.
    /// </summary>
    /// <param name="chart">The chart captured when the change happened.</param>
    /// <returns>
    /// <see langword="true"/> when the workbook still holds that chart identity; otherwise
    /// <see langword="false"/>.
    /// </returns>
    /// <remarks>
    /// The debounce window is long enough for the user to delete the sheet they just edited. Acting
    /// on the captured chart then would be acting on a chart that no longer exists, so the pass is
    /// dropped instead of being re-targeted at whichever chart now answers the same sheet name. The
    /// comparison is on the identity, not the name, because Excel can hand a deleted sheet's name to
    /// a new one. A locator failure degrades to <see langword="false"/>: the pass is dropped, which
    /// is the safe direction.
    /// </remarks>
    bool ChartStillExists(GanttChartRef chart);
}
