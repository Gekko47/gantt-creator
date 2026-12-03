namespace GanttCreator.Core.Paste;

/// <summary>
/// Deterministic type classification for a parsed activity row. The P6 finish marker
/// decides planned versus actual; a single date is a milestone.
/// </summary>
public static class PasteRowClassifier
{
    /// <summary>
    /// Classifies one parsed row.
    /// </summary>
    /// <param name="start">The parsed start date.</param>
    /// <param name="finish">The parsed finish date.</param>
    /// <param name="startActual">Whether the start carried a P6 actual marker.</param>
    /// <param name="finishActual">Whether the finish carried a P6 actual marker.</param>
    /// <returns>The catalogue type.</returns>
    public static GanttEntityType Classify(
        DateOnly? start,
        DateOnly? finish,
        bool startActual,
        bool finishActual)
    {
        return finish is not null
            ? finishActual ? GanttEntityType.AsBuiltActivity : GanttEntityType.AsPlannedActivity
            : start is not null
                ? startActual ? GanttEntityType.AsBuiltMilestone : GanttEntityType.AsPlannedMilestone
                : GanttEntityType.Spacer;
    }

    /// <summary>
    /// Whether a two-date row carried an actual marker only on its start, which is a warning
    /// rather than a type change.
    /// </summary>
    /// <param name="start">The parsed start date.</param>
    /// <param name="finish">The parsed finish date.</param>
    /// <param name="startActual">Whether the start carried a P6 actual marker.</param>
    /// <param name="finishActual">Whether the finish carried a P6 actual marker.</param>
    /// <returns><see langword="true"/> for the start-only warning case.</returns>
    public static bool IsStartOnlyMarkerWarning(
        DateOnly? start,
        DateOnly? finish,
        bool startActual,
        bool finishActual) =>
        start is not null && finish is not null && startActual && !finishActual;
}
