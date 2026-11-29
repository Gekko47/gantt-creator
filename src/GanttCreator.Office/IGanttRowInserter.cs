using GanttCreator.Core;

namespace GanttCreator.Office;

/// <summary>Appends one defaulted row to the visible Gantt data table.</summary>
public interface IGanttRowInserter
{
    /// <summary>Appends one row and returns its body index, or a typed refusal.</summary>
    /// <param name="type">The catalogue type to create.</param>
    /// <param name="nextId">The one-shot stable row-ID generator.</param>
    /// <param name="chart">
    /// The chart whose table receives the row, or <see langword="null"/> for the workbook's first
    /// chart (ADR-0078 D4).
    /// </param>
    /// <returns>The insertion result.</returns>
    GanttRowInsertOutcome Insert(GanttEntityType type, Func<GanttRowId> nextId, GanttChartRef? chart = null);
}
