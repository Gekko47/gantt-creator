using GanttCreator.Core;

namespace GanttCreator.Office;

/// <summary>
/// Narrow port over the table-read operation: bulk-reads every body row of
/// the visible <c>tblGanttData</c> table into neutral Core DTOs, or refuses
/// with a typed result.
/// </summary>
/// <remarks>
/// <para>
/// The surface is deliberately primitive — no interop type crosses the port —
/// so the AddIn compilation never names
/// <c>Microsoft.Office.Interop.Excel</c> (the CS0433 duplicate-type hazard
/// documented on <see cref="IExcelApplicationAdapter"/>).
/// </para>
/// <para>
/// The port is read-only: it never writes cells, creates sheets, or changes
/// application state. Expected conflicts return typed refusals and mutate
/// nothing; unexpected COM failures propagate to the command boundary.
/// </para>
/// </remarks>
public interface IGanttTableReader
{
    /// <summary>
    /// Reads one chart's every body row in body order.
    /// </summary>
    /// <param name="chart">The chart to read, or <see langword="null"/> for the historical read.</param>
    /// <returns>
    /// The typed outcome: the rows on success, or the refusal reason with an
    /// empty row list. On a refusal nothing was mutated.
    /// </returns>
    /// <remarks>
    /// <b>One entry point, chart named per call (plan §15 C1).</b> The chart used to be a constructor
    /// argument AND a separate interface, so two homes held one fact and a caller could construct one
    /// chart and read another. The chart-less overloads that were the migration ramp are gone (plan
    /// §16.12 C1c): a caller that wants the plain member's shape holds
    /// <see cref="ChartScopedTableReader"/>, whose chart is a construction fact.
    /// </remarks>
    GanttTableReadOutcome Read(GanttChartRef? chart);

    /// <summary>
    /// Reads only the specified body rows of one chart, in body order.
    /// Used by change-aware auto-refresh to avoid re-reading unchanged rows.
    /// </summary>
    /// <param name="chart">The chart to read, or <see langword="null"/> for the historical read.</param>
    /// <param name="rowNumbers">The one-based body-row indexes to read, in ascending order.</param>
    /// <returns>
    /// The typed outcome: the requested rows on success, or the refusal reason
    /// with an empty row list. On a refusal nothing was mutated.
    /// </returns>
    GanttTableReadOutcome Read(GanttChartRef? chart, IReadOnlyList<int> rowNumbers);
}
