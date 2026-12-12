namespace GanttCreator.Core.Scene;

/// <summary>One same-date delineator group for the layout pass.</summary>
/// <param name="Requests">
/// The delineators sharing one date and one resolved line style. The order is
/// irrelevant: <see cref="DelineatorLayout"/> sorts it.
/// </param>
/// <param name="StackGapPt">The vertical gap between stacked same-date labels.</param>
public sealed record DelineatorGroupRequest(
    IReadOnlyList<DelineatorRequest> Requests,
    double StackGapPt
);

/// <summary>The result of laying out one same-date group.</summary>
/// <param name="Primitives">The line and labels, in deterministic emission order.</param>
/// <param name="Line">The single deduplicated line, or <see langword="null"/> when out of range.</param>
/// <param name="Warnings">The deterministic non-blocking warnings for the group.</param>
public sealed record DelineatorGroupResult(
    IReadOnlyList<ScenePrimitive> Primitives,
    SceneLine? Line,
    IReadOnlyList<SceneWarning> Warnings
);

/// <summary>The reason a same-date group could not be laid out.</summary>
public enum DelineatorGroupRefusal
{
    /// <summary>The request or its request list was null or empty.</summary>
    NullRequest = 0,

    /// <summary>The time scale was absent.</summary>
    InvalidTimeScale = 1,

    /// <summary>A request in the group carried different plot or chart bounds.</summary>
    InconsistentBounds = 2,

    /// <summary>Two requests in the group disagree on the label gap or metrics.</summary>
    InconsistentLabelSeam = 3,

    /// <summary>The group members are not all delineators on the same date.</summary>
    NotOneDelineatorDate = 4,

    /// <summary>
    /// A member's own <see cref="DelineatorBuilder.TryBuild"/> refused, so the
    /// group cannot be laid out honestly. Reported rather than skipped, because a
    /// skipped member would remove a contributing row from the scene silently.
    /// </summary>
    MemberRefused = 5,

    /// <summary>
    /// The members do not share one resolved line style. §24 draws the line once
    /// per resolved line style, so a mixed group has no single line to emit: the
    /// members must be grouped by style first, and silently styling them all from
    /// the first request would discard the others' resolved appearance.
    /// </summary>
    InconsistentLineStyle = 6,
}

/// <summary>The typed result of laying out one same-date group.</summary>
/// <param name="Result">The successful result, or <see langword="null"/>.</param>
/// <param name="Refusal">The refusal reason, or <see langword="null"/>.</param>
public sealed record DelineatorGroupCreationOutcome(
    DelineatorGroupResult? Result,
    DelineatorGroupRefusal? Refusal)
{
    /// <summary>Gets whether construction succeeded.</summary>
    public bool Succeeded => Result is not null;
}

/// <summary>
/// Lays out the same-date groups §24 requires: one line per resolved line
/// style, owned by every row that contributed to it (ADR-0017), with distinct
/// labels stacked by <c>StackGapPt</c>.
/// </summary>
public static class DelineatorLayout
{
    /// <summary>Attempts to lay out one same-date group.</summary>
    /// <param name="request">The typed group request.</param>
    /// <param name="timeScale">The validated time scale.</param>
    /// <returns>A typed result or refusal.</returns>
    public static DelineatorGroupCreationOutcome TryBuildGroup(
        DelineatorGroupRequest? request,
        TimeScale? timeScale)
    {
        if (request is null || request.Requests is null || request.Requests.Count == 0)
        {
            return new DelineatorGroupCreationOutcome(null, DelineatorGroupRefusal.NullRequest);
        }

        if (timeScale is null)
        {
            return new DelineatorGroupCreationOutcome(null, DelineatorGroupRefusal.InvalidTimeScale);
        }

        if (!double.IsFinite(request.StackGapPt) || request.StackGapPt < 0)
        {
            return new DelineatorGroupCreationOutcome(null, DelineatorGroupRefusal.InconsistentLabelSeam);
        }

        DelineatorRequest first = request.Requests[0];
        if (request.Requests.Any(item =>
            item.PlotBounds != first.PlotBounds
            || item.ChartBounds != first.ChartBounds
            || item.LineBottomPt != first.LineBottomPt
            || item.LineTopPt != first.LineTopPt))
        {
            return new DelineatorGroupCreationOutcome(null, DelineatorGroupRefusal.InconsistentBounds);
        }

        if (request.Requests.Any(item =>
            !ReferenceEquals(item.LabelMetrics, first.LabelMetrics) || item.LabelGapPt != first.LabelGapPt))
        {
            return new DelineatorGroupCreationOutcome(null, DelineatorGroupRefusal.InconsistentLabelSeam);
        }

        // §24 draws one line per *resolved line style*, so a group is only a group
        // when every member resolved the same style and width. The group emits a
        // single line taken from the first member; without this check a mixed group
        // would silently restyle every other member's line as the first's. The
        // caller groups by style before building, so mixed styles are a broken
        // request, not a placement decision. Compared by value because SceneStyle
        // is a record and two independently resolved equal styles are the same
        // resolved style.
        if (request.Requests.Any(item => item.LineStyle != first.LineStyle || item.LineWidthPt != first.LineWidthPt))
        {
            return new DelineatorGroupCreationOutcome(null, DelineatorGroupRefusal.InconsistentLineStyle);
        }

        if (request.Requests.Any(item => item.Event is null || item.Event.Start != first.Event?.Start))
        {
            return new DelineatorGroupCreationOutcome(null, DelineatorGroupRefusal.NotOneDelineatorDate);
        }

        // The scene's standard order: lane, then stack, then explicit sort
        // order, then the stable identifier. It is the same tiebreak the rest of
        // the scene uses, so the stack is reproducible across refreshes.
        List<DelineatorRequest> ordered =
        [
            .. request.Requests
                .OrderBy(item => item.LaneOrder ?? int.MaxValue)
                .ThenBy(item => item.StackIndex ?? int.MaxValue)
                .ThenBy(item => item.Event?.SortOrder ?? int.MaxValue)
                .ThenBy(item => item.Event?.Id.Value ?? string.Empty, StringComparer.Ordinal),
        ];

        List<GanttRowId> owners = [.. ordered.Select(item => item.Event.Id).Distinct()];
        SceneOwnerId owner = owners.Count > 1
            ? SceneOwnerId.ForRows(owners)
            : SceneOwnerId.ForRow(owners[0]);

        List<SceneWarning> warnings = [];
        List<ScenePrimitive> primitives = [];
        SceneLine? line = null;
        List<RectD> placed = [];

        // The cumulative stack offset, in points away from the plot edge the
        // label sits against. It advances by each *successfully placed* label's
        // own height plus StackGapPt, not by one gap per label: a gap is the
        // space between two labels, so advancing by the gap alone left the second
        // label overlapping the first whenever StackGapPt was smaller than the
        // label height, which §24's "stacked deterministically with StackGapPt"
        // forbids. A member whose label was suppressed advances nothing, because
        // it occupied no space.
        double stackOffsetPt = 0.0;

        foreach (DelineatorRequest item in ordered)
        {
            // Every row in the group shares the one line, so only the first builds
            // it; the rest contribute only their label. The shared owner makes the
            // line's identity change when the membership changes, which is what
            // lets refresh remove and recreate rather than mutate.
            //
            // The first member needs one TryBuild, not two: the very same outcome
            // carries both the group line and that member's label. Building it
            // twice ran the label placement pass twice for identical inputs, and
            // the first pass's label was discarded, so the member consumed a stack
            // offset's worth of gap it never occupied.
            //
            // The description label and the §23 date label share the row's stack
            // slot: they sit at different corners of the same row, so both are
            // placed at the same offset and the slot advances once, by the taller
            // of the two placed boxes.
            bool contributesLabel =
                (item.LabelPosition != GanttLabelPosition.None
                    && !string.IsNullOrEmpty(item.Event?.Description))
                || (item.ShowDateLabels
                    && item.LabelStyle is not null
                    && item.Event?.DateLabelPlacement is not GanttLabelPosition.None);

            DelineatorCreationOutcome outcome = DelineatorBuilder.TryBuild(
                item,
                timeScale,
                placed,
                contributesLabel ? stackOffsetPt : 0);

            // A refused member is a broken input, not an absent label. Silently
            // skipping it would drop a contributing row from the scene with no
            // warning, so the group refuses with the honest reason instead.
            if (outcome is not { Result: { } result, Refusal: null })
            {
                // A refused member is a broken input, not an absent label. Silently
                // skipping it would drop a contributing row from the scene with no
                // warning, so the group refuses with the honest reason instead.
                return new DelineatorGroupCreationOutcome(null, DelineatorGroupRefusal.MemberRefused);
            }

            // Warnings come from every outcome, not just the line-building one:
            // a member whose label no corner can hold emits a suppression warning
            // that would otherwise be lost.
            warnings.AddRange(result.Warnings);

            if (line is null && result.Primitive is { } builtLine)
            {
                line = Rebind(builtLine, owner);
            }

            if (!contributesLabel)
            {
                continue;
            }

            if (result.Label is { } text)
            {
                primitives.Add(text);
            }

            if (result.DateLabel is { } dateText)
            {
                primitives.Add(dateText);
            }

            // A placed box reserves its space for every later label,
            // description and date alike. The row's slot advances once,
            // by the taller of its two placed boxes: the description and
            // date labels share the slot at different corners, so the
            // space the row occupies is the taller box, not their sum.
            double placedHeight = 0.0;
            if (result.LabelBounds is { } bounds)
            {
                placed.Add(bounds);
                placedHeight = bounds.Height;
            }

            if (result.DateLabelBounds is { } dateBounds)
            {
                placed.Add(dateBounds);
                placedHeight = Math.Max(placedHeight, dateBounds.Height);
            }

            if (placedHeight > 0)
            {
                // The next label clears this one entirely: the placed box's own
                // height is the space it occupies, and StackGapPt is the space left
                // between them. Advancing by the height rather than by one gap per
                // label is what keeps a stack correct when the gap is smaller than
                // the label height, and for labels of differing heights. The offset
                // is a distance from the plot edge whichever corner the label took,
                // so accumulating it is correct for a top and a bottom label alike.
                stackOffsetPt += placedHeight + request.StackGapPt;
            }
        }

        if (line is not null)
        {
            primitives.Insert(0, line);
        }

        return new DelineatorGroupCreationOutcome(
            new DelineatorGroupResult(primitives, line, warnings), null);
    }

    private static SceneLine Rebind(SceneLine built, SceneOwnerId owner) =>
        new(
            ScenePrimitive.CreateId(owner, "delineator"),
            owner,
            built.ZLayer,
            built.From,
            built.To,
            built.Style,
            built.EntityType,
            built.LaneOrder,
            built.StackIndex,
            built.SortOrder);
}
