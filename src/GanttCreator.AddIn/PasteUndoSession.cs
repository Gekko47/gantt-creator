using GanttCreator.Core;

namespace GanttCreator.AddIn;

/// <summary>
/// Session-scoped record of the rows the last paste wrote. It stores engine <c>Id</c>s, never
/// body-row indexes, so a later insert above the block cannot make Undo target the wrong rows.
/// </summary>
internal sealed class PasteUndoSession
{
    /// <summary>The session instance the ribbon reads.</summary>
    internal static PasteUndoSession Current { get; } = new();

    private readonly Lock _gate = new();
    private GanttChartId? _chartId;
    private IReadOnlyList<GanttRowId> _ids = [];

    /// <summary>
    /// Whether a paste is available to undo for the chart the user is looking at.
    /// </summary>
    /// <remarks>
    /// The chart is part of the question, not only of the click: the ribbon asks this to decide
    /// whether **Undo paste** is enabled, so switching to a chart with nothing armed must answer
    /// <see langword="false"/> instead of leaving the button live until it refuses. Returning
    /// "armed" from a chart-free question is what made the button look available on every sheet.
    /// </remarks>
    /// <param name="chart">The chart the user is looking at, or <see langword="null"/> for none.</param>
    /// <returns><see langword="true"/> when the armed ids belong to that chart.</returns>
    internal bool IsAvailableFor(GanttChartRef? chart)
    {
        lock (_gate)
        {
            return _ids.Count > 0
                && _chartId is not null
                && chart is not null
                && _chartId.Equals(chart.Id);
        }
    }

    /// <summary>Arms the session with the chart and the ids the paste wrote.</summary>
    /// <param name="chart">The chart that received the rows.</param>
    /// <param name="ids">The engine ids, in paste order.</param>
    internal void Arm(GanttChartRef? chart, IReadOnlyList<GanttRowId> ids)
    {
        ArgumentNullException.ThrowIfNull(ids);
        lock (_gate)
        {
            if (ids.Count == 0)
            {
                _chartId = null;
                _ids = [];
                return;
            }

            // The chart ID survives a sheet rename (ADR-0078 D1); the record's sheet
            // and table names are cosmetic/contract text and would make undo refuse
            // after a harmless rename.
            _chartId = chart?.Id;
            _ids = [.. ids];
        }
    }

    /// <summary>
    /// Reads the armed ids when the active chart still matches.
    /// </summary>
    /// <param name="chart">The chart the user is looking at.</param>
    /// <param name="ids">The armed ids when the method returns <see langword="true"/>.</param>
    /// <returns><see langword="true"/> when a delete may be attempted.</returns>
    internal bool TryGet(GanttChartRef? chart, out IReadOnlyList<GanttRowId> ids)
    {
        lock (_gate)
        {
            ids = _ids;
            return _ids.Count > 0
                && _chartId is not null
                && chart is not null
                && _chartId.Equals(chart.Id);
        }
    }

    /// <summary>Clears the session after a successful undo.</summary>
    internal void Clear()
    {
        lock (_gate)
        {
            _chartId = null;
            _ids = [];
        }
    }

    /// <summary>Clears the session for a test.</summary>
    internal static void Reset() => Current.Clear();
}
