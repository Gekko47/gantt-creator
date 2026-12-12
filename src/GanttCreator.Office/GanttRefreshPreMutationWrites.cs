using System.Diagnostics;
using GanttCreator.Core;

namespace GanttCreator.Office;

/// <summary>Performs the pre-mutation worksheet writes (outline, Duration, StyleKey) in pipeline order.</summary>
internal sealed class GanttRefreshPreMutationWrites
{
    private readonly IDurationWritePort _durationWriter;
    private readonly IStyleKeyWritePort? _styleKeyWriter;
    private readonly IOutlineGroupPort _outlineWriter;
    private readonly Func<string, IDisposable>? _stageScope;

    internal GanttRefreshPreMutationWrites(
        IDurationWritePort durationWriter,
        IStyleKeyWritePort? styleKeyWriter,
        IOutlineGroupPort outlineWriter,
        Func<string, IDisposable>? stageScope)
    {
        _durationWriter = durationWriter;
        _styleKeyWriter = styleKeyWriter;
        _outlineWriter = outlineWriter;
        _stageScope = stageScope;
    }

    /// <summary>The typed outcomes and mirrored events of one pre-mutation pass.</summary>
    internal sealed record PreMutationResult(
        OutlineGroupOutcome Outline,
        DurationWriteOutcome? Duration,
        StyleKeyWriteOutcome? Style,
        IReadOnlyList<GanttEvent> Events,
        int StyleCellsWritten,
        long OutlineCompleted,
        long DurationCompleted,
        long WorksheetWritesCompleted);

    /// <summary>Applies outline, then Duration, then StyleKey, short-circuiting on the first refusal.</summary>
    internal PreMutationResult Apply(
        GanttChartRef? chart,
        IReadOnlyList<GanttRowDto> rows,
        DurationWritePlan durationPlan,
        IReadOnlyList<GanttEvent> events,
        GanttStyleRegistry? styles)
    {
        OutlineGroupOutcome outline;
        using (EnterStage("refresh.scene"))
        {
            outline = _outlineWriter.Apply(
                HierarchyProjection.FromRows(rows),
                chart: chart);
        }

        long outlineCompleted = Stopwatch.GetTimestamp();
        if (!outline.Succeeded)
        {
            return new PreMutationResult(outline, null, null, events, 0, outlineCompleted, outlineCompleted, outlineCompleted);
        }

        DurationWriteOutcome duration;
        using (EnterStage("refresh.scene"))
        {
            duration = _durationWriter.Write(durationPlan, chart);
        }

        long durationCompleted = Stopwatch.GetTimestamp();
        if (!duration.Succeeded)
        {
            return new PreMutationResult(outline, duration, null, events, 0, outlineCompleted, durationCompleted, durationCompleted);
        }

        StyleKeyWritePlan stylePlan = StyleKeyWritePlanner.Plan(events, styles);
        int styleCellsWritten = 0;
        StyleKeyWriteOutcome? style = null;
        IReadOnlyList<GanttEvent> mirrored = events;
        if (_styleKeyWriter is { } styleWriter)
        {
            using (EnterStage("refresh.scene"))
            {
                style = styleWriter.Write(stylePlan, chart);
            }

            if (!style.Succeeded)
            {
                return new PreMutationResult(outline, duration, style, events, 0, outlineCompleted, durationCompleted, durationCompleted);
            }

            mirrored = ApplyStyleKeyToEvents(events, stylePlan.Writes);
            styleCellsWritten = style.CellsWritten;
        }

        long worksheetWritesCompleted = Stopwatch.GetTimestamp();
        return new PreMutationResult(outline, duration, style, mirrored, styleCellsWritten, outlineCompleted, durationCompleted, worksheetWritesCompleted);
    }

    private IDisposable? EnterStage(string stage) => _stageScope?.Invoke(stage);

    /// <summary>
    /// Mirrors the written <c>StyleKey</c> cells into the validated events so the
    /// outline, duration, and scene steps render from the corrected keys rather than
    /// the stale keys read from the worksheet at step 1. Without this a type change
    /// takes two Refreshes to take effect.
    /// </summary>
    /// <param name="events">The validated events, each carrying the StyleKey read
    /// from column K at step 1.</param>
    /// <param name="writes">The StyleKey writes just applied to the worksheet.</param>
    /// <returns>
    /// The events with each written row's StyleKey replaced by the value now on the
    /// sheet, or <paramref name="events"/> unchanged when nothing was written.
    /// </returns>
    internal static IReadOnlyList<GanttEvent> ApplyStyleKeyToEvents(
        IReadOnlyList<GanttEvent> events,
        IReadOnlyList<StyleKeyWrite> writes)
    {
        if (writes.Count == 0)
        {
            return events;
        }

        Dictionary<int, string?> byRow = new Dictionary<int, string?>(writes.Count);
        foreach (StyleKeyWrite write in writes)
        {
            byRow[write.RowNumber] = write.NewStyleKey;
        }

        List<GanttEvent> result = new List<GanttEvent>(events.Count);
        foreach (GanttEvent @event in events)
        {
            if (byRow.TryGetValue(@event.RowNumber, out string? key))
            {
                result.Add(@event with { StyleKey = key });
            }
            else
            {
                result.Add(@event);
            }
        }

        return result;
    }
}
