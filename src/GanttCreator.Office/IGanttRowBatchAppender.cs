using GanttCreator.Core;

namespace GanttCreator.Office;

/// <summary>
/// Narrow port for writing one pasted batch into the visible table: one anchor, one
/// worksheet-row insert, one matrix write, one Type-options pass, one height pass and one
/// outline rebuild.
/// </summary>
public interface IGanttRowBatchAppender
{
    /// <summary>
    /// Writes the batch in paste order.
    /// </summary>
    /// <param name="rows">The draft rows, each with a new engine <c>Id</c>.</param>
    /// <param name="chart">The chart whose table receives the rows, or <see langword="null"/> for the first chart.</param>
    /// <returns>The typed batch outcome, including the ids that actually landed.</returns>
    GanttRowBatchOutcome InsertMany(IReadOnlyList<GanttRowDto> rows, GanttChartRef? chart = null);
}
