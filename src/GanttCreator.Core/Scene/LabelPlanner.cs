using System.Globalization;

namespace GanttCreator.Core.Scene;

/// <summary>
/// One already-placed box that can block a candidate label, with the lane and stack
/// it belongs to.
/// </summary>
/// <param name="Bounds">The occupied rectangle.</param>
/// <param name="LaneOrder">The lane the occupant's row sits in, when known.</param>
/// <param name="StackIndex">The occupant's visual slot within that lane, when known.</param>
/// <remarks>
/// <para>
/// This was a bare <see cref="RectD"/> list, which made a label unable to tell
/// <em>why</em> a box was in its way. The stack exemption needs that distinction:
/// two events stacked in one lane are a deliberate layout, and their label boxes
/// necessarily overlap once the box is a full row tall, so treating them as a
/// collision truncated both to an ellipsis (ADR-0033 D2).
/// </para>
/// <para>
/// Both identity members are optional so a caller that has no lane layout - a
/// delineator group, a date label's internal occupancy - keeps working unchanged.
/// An occupant with an unknown lane or stack is never exempt, which is the
/// conservative direction: an unidentified box still blocks.
/// </para>
/// </remarks>
public sealed record LabelOccupant(RectD Bounds, int? LaneOrder = null, int? StackIndex = null)
{
    /// <summary>
    /// Treats a bare rectangle as an occupant with no lane or stack identity.
    /// </summary>
    /// <param name="bounds">The occupied rectangle.</param>
    /// <remarks>
    /// A rectangle carries no identity, so it can never be a stack sibling and
    /// therefore always blocks. The conversion exists so callers that genuinely have
    /// no lane layout - and the many tests that pass a bare box to mean "something is
    /// in the way" - read naturally instead of wrapping every rectangle by hand.
    /// </remarks>
    public static implicit operator LabelOccupant(RectD bounds) => FromRectD(bounds);

    /// <summary>
    /// Creates an occupant from a bare rectangle, carrying no lane or stack identity.
    /// </summary>
    /// <param name="bounds">The occupied rectangle.</param>
    /// <returns>An occupant that always blocks.</returns>
    /// <remarks>
    /// The named alternate to the implicit conversion, required by CA2225. An
    /// occupant built this way can never be a stack sibling, so it always blocks -
    /// the conservative direction for a box whose origin is unknown.
    /// </remarks>
    public static LabelOccupant FromRectD(RectD bounds) => new(bounds);
    /// <summary>
    /// Determines whether this occupant is a stack sibling of the given placement and
    /// is therefore exempt from blocking it (ADR-0033 D2).
    /// </summary>
    /// <param name="laneOrder">The candidate's lane ordering value.</param>
    /// <param name="stackIndex">The candidate's stack ordering value.</param>
    /// <returns>
    /// <see langword="true"/> only when both sides name the same lane and
    /// <em>different</em> slots. A same-slot occupant is a genuine collision and
    /// still blocks.
    /// </returns>
    public bool IsStackSiblingOf(int? laneOrder, int? stackIndex) =>
        LaneOrder is { } lane
        && laneOrder == lane
        && StackIndex is { } stack
        && stackIndex is { } candidate
        && stack != candidate;
}

/// <summary>One label placement request.</summary>
/// <param name="Event">The validated event owning the label.</param>
/// <param name="Text">The label text; blank produces no label.</param>
/// <param name="ResolvedPosition">
/// The position from precedence: the explicit row value, else the named-style
/// default, else <see cref="GanttLabelPosition.Auto"/>.
/// </param>
/// <param name="ShapeBounds">The visible (post-clip) bounds of the owning shape.</param>
/// <param name="TextStyle">The resolved text style used inside the body.</param>
/// <param name="Metrics">The injected deterministic text-metrics seam.</param>
/// <param name="OutsideTextStyle">
/// The resolved text style for a label placed outside the body. §17 requires the
/// delay event to switch from <c>DelayText</c> inside the red body to
/// <c>DefaultText</c> outside it, so this is the style such a label carries. When
/// it is <see langword="null"/>, <paramref name="TextStyle"/> is used.
/// </param>
/// <param name="LaneOrder">The lane ordering value, when known.</param>
/// <param name="StackIndex">The stack ordering value, when known.</param>
/// <param name="StyleDefaultPosition">
/// The named style's default position, tried before the <c>Auto</c> cascade.
/// This was previously smuggled through <see cref="SceneStyle.Alignment"/>,
/// which conflated a label <em>position</em> with text alignment inside the
/// resolved box; ADR-0018 gives it its own member.
/// </param>
/// <param name="Role">
/// The role-derived primitive-ID suffix, so the caller can own identity without
/// bypassing the planner. The description label uses the default <c>label</c>;
/// section 23's date labels pass <c>date-start</c> and <c>date-finish</c> so a
/// row's two labels cannot collide (R3.11 D4).
/// </param>
public sealed record LabelRequest(
    GanttEvent Event,
    string? Text,
    GanttLabelPosition ResolvedPosition,
    RectD ShapeBounds,
    SceneStyle TextStyle,
    ITextMetrics Metrics,
    SceneStyle? OutsideTextStyle = null,
    int? LaneOrder = null,
    int? StackIndex = null,
    GanttLabelPosition StyleDefaultPosition = GanttLabelPosition.Inside,
    string Role = "label"
);

/// <summary>The resolved bounds and metrics a label planner needs.</summary>
/// <param name="PlotBounds">The visible plot bounds; they bound the free space.</param>
/// <param name="ChartBounds">The chart bounds enclosing panels, headers, and plot.</param>
/// <param name="LabelGapPt">The gap between a shape bound and an external label.</param>
/// <param name="RowHeightPt">
/// The row height every label box is derived from (owner ruling). It was
/// <c>LabelHeightPt</c>, a 10pt single-line height, which produced a box shorter
/// than the 18pt row it sat in. The box itself is
/// <see cref="LabelPlanner.BoxHeightFor"/>: this row height less
/// <see cref="LabelPlanner.BoxVerticalInsetPt"/> at each edge.
/// </param>
/// <remarks>
/// The former <c>MaximumExternalLabelWidthPt</c> member is <b>removed</b> (ADR-0035
/// D1), not defaulted. It was an absolute cap that truncated a description while
/// the gap beside it was wide enough to hold the text whole, and the product owner
/// ruled that available space is the only thing that limits a label. Retiring the
/// member rather than keeping it optional makes the cap unrepresentable: a caller
/// cannot reintroduce the defect by passing a number.
/// </remarks>
public sealed record LabelMetrics(
    RectD PlotBounds,
    RectD ChartBounds,
    double LabelGapPt,
    double RowHeightPt
);

/// <summary>The result of planning one label.</summary>
/// <param name="Primitive">The label text primitive, or <see langword="null"/> when the label is suppressed.</param>
/// <param name="Bounds">The resolved label bounds, or <see langword="null"/> when the label is suppressed.</param>
/// <param name="Position">The position actually used, or <see langword="null"/> when the label is suppressed.</param>
/// <param name="WasTruncated">Whether the resolved text was cut with an ellipsis.</param>
/// <param name="Warnings">The deterministic non-blocking warnings for this label.</param>
/// <param name="FreeWidthPt">
/// When a label was suppressed, the free width the planner measured at the
/// requested position. <see langword="null"/> when the position was not a real
/// placement (Auto/None) or the suppression came from a broken dependency.
/// </param>
/// <remarks>
/// The measured width exists so the suppression warning can say <em>how much</em>
/// space was available rather than just "no space". It is a measurement, not a
/// policy value, so it never feeds geometry.
/// </remarks>
public sealed record LabelPlanResult(
    SceneText? Primitive,
    RectD? Bounds,
    GanttLabelPosition? Position,
    bool WasTruncated,
    IReadOnlyList<SceneWarning> Warnings,
    double? FreeWidthPt = null
);

/// <summary>The reason a label could not be planned.</summary>
public enum LabelRefusal
{
    /// <summary>The request was null.</summary>
    NullRequest = 0,

    /// <summary>The event or its text style was null.</summary>
    NullDependency = 1,

    /// <summary>The text-metrics seam was absent or could not measure the text.</summary>
    MissingMetrics = 2,

    /// <summary>The metrics record was null.</summary>
    NullMetrics = 3,

    /// <summary>A metric or bound was not finite, or a gap/extent was negative.</summary>
    InvalidMetrics = 4,

    /// <summary>The position was not a defined <see cref="GanttLabelPosition"/> value.</summary>
    InvalidPosition = 5,

    /// <summary>The shape bounds were not finite.</summary>
    InvalidShapeBounds = 6,

    /// <summary>The primitive role was blank or whitespace.</summary>
    BlankRole = 7,
}

/// <summary>The typed result of attempting to plan one label.</summary>
/// <param name="Result">The successful result, or <see langword="null"/>.</param>
/// <param name="Refusal">The refusal reason, or <see langword="null"/>.</param>
public sealed record LabelPlanCreationOutcome(LabelPlanResult? Result, LabelRefusal? Refusal)
{
    /// <summary>Gets whether planning succeeded.</summary>
    public bool Succeeded => Result is not null;
}

/// <summary>
/// Plans deterministic description-label placement, with no Office dependency and
/// no renderer involvement.
/// </summary>
/// <remarks>
/// <para>
/// Precedence and the acceptance rules come from entity guide §22. The cascade
/// order, the delay-event style default, and the blocked-label outcome come from
/// ADR-0015, which amended §12, §17, and §22.
/// </para>
/// <para>
/// The scene resolves the side, the bounds, and the final string, so a renderer
/// never re-measures and never re-selects a label side.
/// </para>
/// </remarks>
public static class LabelPlanner
{
    /// <summary>The warning code emitted when a label is truncated to fit its space.</summary>
    public const string TruncatedToFitCode = "LabelTruncatedToFit";

    /// <summary>The warning code emitted when no measured gap can hold even an ellipsis.</summary>
    public const string SuppressedNoSpaceCode = "LabelSuppressedNoSpace";

    /// <summary>
    /// How far a label box is inset from its row's top and bottom edge, in points.
    /// </summary>
    /// <remarks>
    /// <para>
    /// <b>Why the box is not the row.</b> A box exactly one row tall shares its top
    /// and bottom edges with the rows above and below it, so Excel's row rounding can
    /// anchor the shape to the neighbouring row. The observed symptom is a label left
    /// behind on screen after an outline group is expanded and before the coalesced
    /// refresh runs: the row it belongs to moved, and the box did not. One point of
    /// clearance at each edge removes the shared boundary without moving the text,
    /// because the box stays centred on its row.
    /// </para>
    /// <para>
    /// It is a code-owned constant rather than a metric token on purpose: the value is
    /// a structural clearance, not a tunable design default, and a token would require
    /// a workbook-schema bump for a one-point inset.
    /// </para>
    /// </remarks>
    public const double BoxVerticalInsetPt = 1.0;

    /// <summary>
    /// Resolves the label box height for a row height: the row less the inset at each
    /// edge, never negative.
    /// </summary>
    /// <param name="rowHeightPt">The row height the box is centred in.</param>
    /// <returns>The box height in points.</returns>
    /// <remarks>
    /// This is the single authority for the box height. <see cref="DateLabelBuilder"/>
    /// calls it too, so the description box and a date box on the same row cannot
    /// disagree; before it existed, each path computed the height itself.
    /// </remarks>
    public static double BoxHeightFor(double rowHeightPt) =>
        Math.Max(0d, rowHeightPt - (2d * BoxVerticalInsetPt));

    /// <summary>
    /// The span <c>Auto</c> order after ADR-0015: the external sides are tried
    /// before the body, so a fitting <c>Left</c> beats a fitting <c>Inside</c>.
    /// </summary>
    private static readonly GanttLabelPosition[] _spanAutoOrder =
    [
        GanttLabelPosition.Right,
        GanttLabelPosition.Left,
        GanttLabelPosition.Inside,
    ];

    /// <summary>
    /// The delay escape cascade. ADR-0015 D3 excludes <c>Inside</c> so the
    /// position the style default already rejected is never retried.
    /// </summary>
    private static readonly GanttLabelPosition[] _delayAutoOrder = [GanttLabelPosition.Right, GanttLabelPosition.Left];

    /// <summary>
    /// The milestone <c>Auto</c> order (ADR-0015 D2): <c>Right → Left</c>.
    /// <c>Inside</c> is excluded because it is invalid for a milestone at the
    /// initial minimum size, so trying it would be a position the entity may not
    /// use; <c>Above</c>/<c>Below</c> were removed outright by ADR-0028, so the
    /// two-member list is the complete cascade rather than a truncated one.
    /// </summary>
    private static readonly GanttLabelPosition[] _milestoneAutoOrder =
    [
        GanttLabelPosition.Right,
        GanttLabelPosition.Left,
    ];

    /// <summary>Attempts to plan one label.</summary>
    /// <param name="request">The typed label request.</param>
    /// <param name="metrics">The resolved label bounds and metrics.</param>
    /// <param name="occupants">
    /// The bounds that block a candidate: in-lane shape bounds and the
    /// already-placed higher-priority label bounds. <see cref="GanttLabelPosition.Inside"/>
    /// may occupy its own parent shape and ignores that one entry.
    /// </param>
    /// <returns>A typed result or refusal.</returns>
    public static LabelPlanCreationOutcome TryPlan(LabelRequest? request, LabelMetrics? metrics, IReadOnlyList<LabelOccupant>? occupants = null)
    {
        if (request is null)
        {
            return Refused(LabelRefusal.NullRequest);
        }

        if (request.Event is null || request.TextStyle is null)
        {
            return Refused(LabelRefusal.NullDependency);
        }

        if (request.Metrics is null)
        {
            return Refused(LabelRefusal.MissingMetrics);
        }

        if (metrics is null)
        {
            return Refused(LabelRefusal.NullMetrics);
        }

        if (!ValidMetrics(metrics))
        {
            return Refused(LabelRefusal.InvalidMetrics);
        }

        if (!Enum.IsDefined(request.ResolvedPosition))
        {
            return Refused(LabelRefusal.InvalidPosition);
        }

        if (string.IsNullOrWhiteSpace(request.Role))
        {
            return Refused(LabelRefusal.BlankRole);
        }

        if (!IsFinite(request.ShapeBounds))
        {
            return Refused(LabelRefusal.InvalidShapeBounds);
        }

        // A blank description is permitted for every type (R2.5 U2) and simply
        // produces no label: neither a warning nor a refusal.
        if (string.IsNullOrWhiteSpace(request.Text))
        {
            return Suppressed();
        }

        if (request.ResolvedPosition == GanttLabelPosition.None)
        {
            return Suppressed();
        }
        string text = request.Text;
        if (!request.Metrics.TryMeasure(text, out TextMeasurement? measured) || measured is null)
        {
            return Refused(LabelRefusal.MissingMetrics);
        }

        _ = measured;
        GanttEvent @event = request.Event;
        IReadOnlyList<LabelOccupant> blocked = occupants ?? [];
        bool isDelay = @event.Type == GanttEntityType.DelayEvent;
        // §20/ADR-0015 D2: a milestone's Auto order is not the span order, so the
        // cascade is selected from the entity kind rather than assumed.
        bool isMilestone = EntityTypeCatalog.GetDefinition(@event.Type)?.Kind == EntityKind.Milestone;

        LabelPlanCreationOutcome Suppressed()
        {
            return new(new LabelPlanResult(null, null, null, false, []), null);
        }

        LabelPlanCreationOutcome Placed(string source, RectD bounds, GanttLabelPosition position, bool truncated)
        {
            // `truncated` is authoritative: only the ADR-0015 widest-gap fallback
            // sets it, and it has already measured the gap. The overflow is
            // deliberately not re-derived here, because the fallback may hand
            // back a box wider than the original text and re-testing the
            // untruncated string against it would report no truncation at all.
            string finalText = truncated ? LabelText.Ellipsize(source, bounds.Width, request.Metrics) : source;
            IReadOnlyList<SceneWarning> warnings = truncated
                ?
                [
                    new SceneWarning(
                        SceneOwnerId.ForRow(@event.Id),
                        TruncatedToFitCode,
                        "The label was truncated with an ellipsis to fit the available space."
                    ),
                ]
                : [];

            // §17: the delay event's text is DelayText inside the red body and
            // DefaultText outside it. The switch is a property of the resolved
            // position, so it is applied here — the single point where the
            // position is final — rather than inside a candidate attempt.
            SceneStyle style = isDelay && position != GanttLabelPosition.Inside
                ? request.OutsideTextStyle ?? request.TextStyle
                : request.TextStyle;

            return new LabelPlanCreationOutcome(
                new LabelPlanResult(
                    new SceneText(
                        $"{@event.Id.Value}:{request.Role}",
                        SceneOwnerId.ForRow(@event.Id),
                        ZLayer.Label,
                        finalText,
                        bounds,
                        style,
                        TextAlignmentFor(position),
                        @event.Type,
                        request.LaneOrder,
                        request.StackIndex,
                        @event.SortOrder
                    ),
                    bounds,
                    position,
                    truncated,
                    warnings
                ),
                null
            );
        }

        // An explicit row value is the single position honoured, whatever the
        // entity family: §22's precedence puts "explicit row value" above both the
        // style default and Auto, so a delay that names a position is never
        // re-placed by the delay default below.
        bool hasExplicitPosition = request.ResolvedPosition is not (GanttLabelPosition.Auto or GanttLabelPosition.None);
        GanttLabelPosition styleDefault = request.StyleDefaultPosition;

        // ADR-0015 D3: the delay event's Inside is a style-level default that is
        // evaluated once and never re-entered. It is the first thing tried, and
        // the delay cascade below deliberately omits Inside. An explicit row
        // position skips this branch entirely, so the style default cannot
        // override what the user asked for.
        if (isDelay && !hasExplicitPosition)
        {
            if (TryAccept(styleDefault, out RectD insideBounds, out _))
            {
                return Placed(text, insideBounds, styleDefault, false);
            }
        }

        GanttLabelPosition[] cascade = hasExplicitPosition
            ? [request.ResolvedPosition]
            : isDelay
                ? _delayAutoOrder
                : isMilestone
                    ? _milestoneAutoOrder
                    : _spanAutoOrder;

        foreach (GanttLabelPosition position in cascade)
        {
            if (TryAccept(position, out RectD bounds, out bool truncated))
            {
                return Placed(text, bounds, position, truncated);
            }
        }

        // ADR-0015 D4: no candidate accepted the full text. Measure the free gap
        // at each applicable position and take the widest, truncating to fit.
        if (TryWidestGap(text, cascade, out RectD gapBounds, out GanttLabelPosition gapPosition, out string? gapText))
        {
            return Placed(gapText, gapBounds, gapPosition, true);
        }

        // Nothing fitted. Report the width measured at the position the caller
        // actually asked for, when the request named one: this is the number that
        // separates "the plot edge is here" from "the gap is nearly empty", and it
        // costs one geometry calculation on a path that is already emitting a
        // warning.
        // Restricted to the three real placement sides: a corner position belongs
        // to a different entity family, and TryGeometry refuses it with a default
        // width of zero, which would be reported as a measured gap it never took.
        // The returned flag is deliberately ignored here: TryGeometry reports zero
        // free width by returning false, and zero is exactly the value this warning
        // needs to name.
        double? measuredFreeWidth = null;
        if (request.ResolvedPosition is GanttLabelPosition.Left
            or GanttLabelPosition.Right
            or GanttLabelPosition.Inside)
        {
            _ = TryGeometry(
                request.ResolvedPosition,
                request.ShapeBounds,
                metrics,
                blocked,
                request.LaneOrder,
                request.StackIndex,
                out _,
                out double freeWidthAtRequest);
            measuredFreeWidth = freeWidthAtRequest;
        }

        string suppressionMessage = measuredFreeWidth is { } measuredWidth
            ? string.Create(
                CultureInfo.InvariantCulture,
                $"No available gap could hold the label; {measuredWidth:0.#}pt of space was available.")
            : "No available gap could hold the label, so no label was drawn.";

        return new LabelPlanCreationOutcome(
            new LabelPlanResult(
                null,
                null,
                null,
                false,
                [
                    new SceneWarning(
                        SceneOwnerId.ForRow(request.Event.Id),
                        SuppressedNoSpaceCode,
                        suppressionMessage
                    ),
                ],
                measuredFreeWidth
            ),
            null
        );
        bool TryAccept(GanttLabelPosition position, out RectD bounds, out bool truncated)
        {
            bounds = default;
            truncated = false;
            if (position is GanttLabelPosition.None or GanttLabelPosition.Auto)
            {
                return false;
            }

            if (!TryGeometry(
                    position,
                    request.ShapeBounds,
                    metrics,
                    blocked,
                    request.LaneOrder,
                    request.StackIndex,
                    out RectD geometry,
                    out double freeWidth))
            {
                return false;
            }

            // ADR-0035 D1: the free gap is the ONLY width limit. The retired
            // MaximumExternalLabelWidthPt capped this at 144pt by default, so a
            // description with 300pt of free space was refused by the cascade and
            // then ellipsised by the fallback. The product owner ruled that
            // available space alone bounds a label. The absolute cap is retired
            // rather than raised, because raising it would leave the identical
            // defect at a larger width.
            double width = freeWidth;

            // A cascade candidate must hold the *full* text. A position that
            // cannot is rejected so the cascade continues, and truncation happens
            // only in the ADR-0015 widest-gap fallback, which runs after every
            // candidate has been refused. This subsumes the §22 rule that Inside
            // is allowed only when the text fits the inner bounds, so Inside is
            // never truncated into the body either. `truncated` is only ever set
            // by that fallback.
            if (LabelText.Overflows(text, width, request.Metrics))
            {
                return false;
            }

            // The text fits, so the box hugs the measured text rather than
            // stretching across the whole free gap. Left stays anchored at the
            // shape's near edge and Right at its far edge; Inside is the one
            // position §22 describes as centred, and it centres the fitted text
            // inside the shape's own horizontal extent. Above and Below are no
            // longer positions (ADR-0028), so the three-way anchor rule is the
            // whole rule.
            double textWidth = Math.Min(measured.WidthPt, width);
            double left = geometry.X;
            if (position == GanttLabelPosition.Left)
            {
                left = geometry.Right - textWidth;
            }
            else if (position == GanttLabelPosition.Inside)
            {
                left = geometry.X + ((geometry.Width - textWidth) / 2);
            }
            RectD effective = new RectD(left, geometry.Y, textWidth, geometry.Height);

            // Containment is against the chart bounds, which enclose the plot.
            if (!WithinBounds(effective, metrics.ChartBounds) || Blocked(effective, position))
            {
                return false;
            }

            bounds = effective;
            return true;
        }

        bool TryWidestGap(
            string source,
            GanttLabelPosition[] order,
            out RectD widest,
            out GanttLabelPosition widestPosition,
            out string widestText
        )
        {
            widest = default;
            widestPosition = GanttLabelPosition.None;
            widestText = source;
            double best = -1.0;
            RectD bestBounds = default;
            GanttLabelPosition bestPosition = GanttLabelPosition.None;

            foreach (GanttLabelPosition position in order)
            {
                if (!TryGeometry(
                        position,
                        request.ShapeBounds,
                        metrics,
                        blocked,
                        request.LaneOrder,
                        request.StackIndex,
                        out RectD geometry,
                        out double freeWidth))
                {
                    continue;
                }

                // ADR-0035 D1: the free gap is the only width limit, so the
                // fallback truncates against the space it actually measured. The
                // former absolute cap made a long description ellipsise while the
                // gap beside it was wide enough to hold it whole.
                double usable = freeWidth;

                // A gap too small to hold even the ellipsis is not usable: the
                // ADR requires suppression, not a label drawn over an obstruction.
                if (
                    !request.Metrics.TryMeasure(LabelText.Ellipsis.ToString(), out TextMeasurement? marker)
                    || marker is null
                    || marker.WidthPt > usable
                )
                {
                    continue;
                }

                // The same anchor rule as TryAccept: Left is anchored by its right
                // edge to the gap boundary, every other position by its left edge.
                // Without this the truncated Left label would sit `freeWidth -
                // usable` to the left of the boundary the untruncated one uses.
                double left = position == GanttLabelPosition.Left ? geometry.Right - usable : geometry.X;
                RectD candidate = new RectD(left, geometry.Y, usable, geometry.Height);

                // Containment is against the chart bounds, exactly as in TryAccept.
                // The gap measure itself is blind to the chart edges — Above and
                // Below are derived from the shape's own top/bottom and can fall
                // outside the chart — so without this the fallback could place a
                // truncated label beyond the panel the cascade refuses to enter.
                if (!WithinBounds(candidate, metrics.ChartBounds) || Blocked(candidate, position))
                {
                    continue;
                }

                // Ties break on the cascade order, so an equal gap keeps the
                // earlier position and placement is stable across refreshes.
                if (usable > best + GeometryMath.Epsilon)
                {
                    best = usable;
                    bestPosition = position;
                    bestBounds = candidate;
                }
            }

            if (bestPosition == GanttLabelPosition.None)
            {
                return false;
            }

            widest = bestBounds;
            widestPosition = bestPosition;
            widestText = LabelText.Ellipsize(source, best, request.Metrics);
            return true;
        }

        bool Blocked(RectD candidate, GanttLabelPosition position)
        {
            foreach (LabelOccupant occupant in blocked)
            {
                // An Inside label may occupy its own parent rectangle.
                if (position == GanttLabelPosition.Inside && SameRect(occupant.Bounds, request.ShapeBounds))
                {
                    continue;
                }

                // ADR-0033 D2: a stack sibling is not a collision. Two events in one
                // lane occupy DIFFERENT vertical slots of the same row, so their
                // labels are drawn side by side by design; the boxes overlap only
                // because a label box is now a full row tall and centred, which is the
                // owner's ruling rather than a defect. Treating that overlap as a
                // collision sent both through the ADR-0015 widest-gap fallback and
                // ellipsised them to nothing - which is what a stacked lane looked
                // like on screen.
                //
                // The exemption is deliberately narrow. It needs BOTH a matching lane
                // and a DIFFERENT stack index, so a same-slot collision, a
                // cross-lane neighbour, and any occupant whose lane or stack is
                // unknown all still block exactly as before.
                if (occupant.IsStackSiblingOf(request.LaneOrder, request.StackIndex))
                {
                    continue;
                }

                if (candidate.IntersectsWith(occupant.Bounds))
                {
                    return true;
                }
            }

            return false;
        }
    }

    /// <summary>
    /// Maps a resolved label position to the text alignment inside the
    /// already-resolved label box.
    /// </summary>
    /// <remarks>
    /// <para>
    /// Entity guide §22 fixes label <em>box</em> geometry but never states how
    /// text sits inside that box, so this mapping is a product decision rather
    /// than a reading of the guide (product owner, 2026-09-26; ADR-0018 D4).
    /// </para>
    /// <para>
    /// The rule is the §24 "text hugs the line" rule generalised: text is
    /// aligned so that it ends against the shape it belongs to. A label placed
    /// to the shape's <c>Left</c> is right-aligned so it terminates at the
    /// shape's edge; a label placed to the <c>Right</c> starts at that edge.
    /// <c>Inside</c> is §22's centred placement, so its text is centred.
    /// <c>Above</c> and <c>Below</c> no longer exist (ADR-0028), so this is a
    /// three-value rule, not a five-value one.
    /// </para>
    /// <para>
    /// Every member is listed, following the repository's exhaustive-switch
    /// convention. The trailing <c>throw</c> guards the unnamed values a
    /// malformed cast could produce; <c>LabelRequest.ResolvedPosition</c> is
    /// already rejected by <see cref="LabelRefusal.InvalidPosition"/> before
    /// any label is planned, so it is unreachable.
    /// </para>
    /// </remarks>
    private static GanttTextAlignment TextAlignmentFor(GanttLabelPosition position) =>
        position switch
        {
            // Text ends against the shape's left edge.
            GanttLabelPosition.Left => GanttTextAlignment.Right,

            // Centred placements (§22), so their text is centred.
            GanttLabelPosition.Inside => GanttTextAlignment.Centre,

            // Text starts at the shape's right edge.
            GanttLabelPosition.Right => GanttTextAlignment.Left,

            // Unreachable here: `None` and `Auto` never reach a resolved
            // placement, and the remaining members belong to splitters (§10)
            // and delineators (§24), which place their own text.
            GanttLabelPosition.None
            or GanttLabelPosition.Auto
            or GanttLabelPosition.TopLeft
            or GanttLabelPosition.TopRight
            or GanttLabelPosition.BottomLeft
            or GanttLabelPosition.BottomRight
            or GanttLabelPosition.DataPanelLeft
            or GanttLabelPosition.PlotCentre
            or GanttLabelPosition.Both => GanttTextAlignment.Left,

            _ => throw new ArgumentOutOfRangeException(nameof(position)),
        };

    /// <summary>
    /// Builds the candidate geometry for a position and measures the free
    /// horizontal space available to it.
    /// </summary>
    /// <param name="position">The position to measure.</param>
    /// <param name="shape">The owning shape's visible bounds.</param>
    /// <param name="metrics">The plot, chart, gap, and row metrics.</param>
    /// <param name="blocked">The occupants that block a candidate.</param>
    /// <param name="laneOrder">The candidate's lane, when known.</param>
    /// <param name="stackIndex">The candidate's visual slot, when known.</param>
    /// <param name="bounds">The candidate bounds.</param>
    /// <param name="freeWidth">The measured free width at the position.</param>
    /// <returns>Whether the position is a real placement with any free width.</returns>
    /// <remarks>
    /// <para>
    /// Free space is the distance from the shape's edge to the nearest
    /// obstruction, where obstructions are already-placed higher-priority label
    /// bounds and the plot boundary alike (ADR-0015 D4).
    /// </para>
    /// <para>
    /// A stack sibling is not an obstruction. <c>Blocked</c> already
    /// exempts it (ADR-0033 D2): two events in one lane occupy different vertical
    /// slots, and their full-row label boxes overlap horizontally by design. The
    /// gap measure must apply the same exemption, or it reports the sibling's edge
    /// as the end of the available space - a date label beside a stacked planned
    /// and actual pair measured only the 4pt label gap and was suppressed although
    /// the whole rest of the plot was empty.
    /// </para>
    /// </remarks>
    private static bool TryGeometry(
        GanttLabelPosition position,
        RectD shape,
        LabelMetrics metrics,
        IReadOnlyList<LabelOccupant> blocked,
        int? laneOrder,
        int? stackIndex,
        out RectD bounds,
        out double freeWidth
    )
    {
        bounds = default;
        freeWidth = 0;

        // The box is one row tall, less the inset at each edge, and vertically
        // centred on the shape's own band (owner ruling). It was a 10pt single-line
        // box centred on an 8pt bar, so the text sat slightly high and the box was
        // shorter than the row it belonged to. Centring on the SHAPE rather than the
        // lane is deliberate and still correct: a bar, a milestone, and a critical
        // overlay are each built centred on their own slot, so the shape's centre IS
        // the row's centre, and a stacked event still centres on its own slot rather
        // than the whole lane.
        //
        // The inset is what stops the box sharing an edge with the rows above and
        // below it; without it Excel can anchor the shape to the neighbouring row and
        // leave the label behind when an outline group is expanded before the
        // coalesced refresh runs.
        double height = BoxHeightFor(metrics.RowHeightPt);
        double top = ClampInsideChart(
            shape.Top + ((shape.Height - height) / 2),
            height,
            metrics.ChartBounds);

        switch (position)
        {
            case GanttLabelPosition.Right:
                {
                    double left = shape.Right + metrics.LabelGapPt;
                    freeWidth = FreeRight(left, metrics.PlotBounds, blocked, laneOrder, stackIndex);
                    bounds = new RectD(left, top, freeWidth, height);
                    break;
                }

            case GanttLabelPosition.Left:
                {
                    // §22: "Left: label right = shape left − LabelGapPt". The gap
                    // runs leftwards from that edge, so the box is anchored at its
                    // right end; TryAccept then shrinks it to the text width while
                    // keeping that anchor.
                    double right = shape.Left - metrics.LabelGapPt;
                    freeWidth = FreeLeft(right, metrics.PlotBounds, blocked, laneOrder, stackIndex);
                    bounds = new RectD(right - freeWidth, top, freeWidth, height);
                    break;
                }

            case GanttLabelPosition.Inside:
                {
                    // Inside occupies the shape's own interior; the ADR-0015 tie-break
                    // treats it as the narrowest usable position by construction.
                    freeWidth = Math.Max(0, shape.Width);
                    bounds = new RectD(shape.X, top, freeWidth, height);
                    break;
                }

            case GanttLabelPosition.None:
            case GanttLabelPosition.Auto:
            case GanttLabelPosition.TopLeft:
            case GanttLabelPosition.TopRight:
            case GanttLabelPosition.BottomLeft:
            case GanttLabelPosition.BottomRight:
            case GanttLabelPosition.DataPanelLeft:
            case GanttLabelPosition.PlotCentre:
            case GanttLabelPosition.Both:
            default:
                // Every other position is either "no label" (None/Auto, handled by
                // the caller) or belongs to a different entity family: the
                // delineator corners, the splitter placements, and the date-label
                // positions are owned by R3.10 and R3.11 respectively, and are
                // refused here rather than silently rendered as a span label.
                return false;
        }

        return freeWidth > GeometryMath.Epsilon;
    }

    /// <summary>Measures the free space running right from a left edge to the nearest obstruction.</summary>
    /// <param name="left">The candidate's left anchor.</param>
    /// <param name="plot">The plot bounds that cap the run.</param>
    /// <param name="blocked">The occupants that can block the candidate.</param>
    /// <param name="laneOrder">The candidate's lane, when known.</param>
    /// <param name="stackIndex">The candidate's visual slot, when known.</param>
    /// <returns>The free width in points, never negative.</returns>
    private static double FreeRight(
        double left,
        RectD plot,
        IReadOnlyList<LabelOccupant> blocked,
        int? laneOrder,
        int? stackIndex)
    {
        double limit = plot.Right;
        foreach (LabelOccupant occupant in blocked)
        {
            // A stack sibling is not an obstruction, exactly as in Blocked():
            // its box overlaps by design, so it must not end the free run.
            if (occupant.IsStackSiblingOf(laneOrder, stackIndex))
            {
                continue;
            }

            // Only an occupant that starts to the right of the candidate limits
            // it; anything else is irrelevant to this direction.
            if (occupant.Bounds.Left > left + GeometryMath.Epsilon)
            {
                limit = Math.Min(limit, occupant.Bounds.Left);
            }
        }

        return Math.Max(0, limit - left);
    }

    /// <summary>
    /// Returns whether a candidate rectangle lies entirely within the allowed
    /// chart bounds, which is the §22 containment rule.
    /// </summary>
    private static bool WithinBounds(RectD candidate, RectD bounds) =>
        candidate.Left >= bounds.Left - GeometryMath.Epsilon
        && candidate.Top >= bounds.Top - GeometryMath.Epsilon
        && candidate.Right <= bounds.Right + GeometryMath.Epsilon
        && candidate.Bottom <= bounds.Bottom + GeometryMath.Epsilon;

    /// <summary>
    /// Moves a label box vertically so the WHOLE box lies inside the chart bounds,
    /// leaving a box that already fits exactly where it was.
    /// </summary>
    /// <param name="top">The box top, centred on its shape's band.</param>
    /// <param name="height">The box height, which is never altered.</param>
    /// <param name="chart">The chart bounds that must contain the box.</param>
    /// <returns>The box top to use.</returns>
    /// <remarks>
    /// <para>
    /// A one-row box centred on the lowest bar in the chart hangs below
    /// <c>ChartBounds</c>, because that is the plot plus only
    /// <c>ChartOuterPaddingPt</c>. Without this clamp the box was not merely
    /// misplaced — <see cref="WithinBounds"/> refused the candidate, the widest-gap
    /// fallback measured the same out-of-bounds box, and the label was suppressed
    /// with no warning about a vertical cause. The symptom was a missing description
    /// on the bottom row of the chart.
    /// </para>
    /// <para>
    /// <b>The height is a contract, not a variable.</b> The box is one worksheet row
    /// by owner ruling (ADR-0033 D3), so a box that does not fit is not shrunk or
    /// reflowed; only its top moves, and only as far as containment requires. A box
    /// that already fits is returned unchanged, so no existing placement moves.
    /// </para>
    /// <para>
    /// A box taller than the chart cannot be contained by moving it, so it is left
    /// where the centring rule put it and the existing containment check refuses it as
    /// before — inventing a clamp here would hide the real problem instead.
    /// </para>
    /// </remarks>
    private static double ClampInsideChart(double top, double height, RectD chart)
    {
        if (height > chart.Height + GeometryMath.Epsilon)
        {
            return top;
        }

        double highest = chart.Bottom - height;
        return Math.Clamp(top, chart.Top, highest);
    }

    /// <summary>Measures the free space running left from a right edge to the nearest obstruction.</summary>
    /// <param name="right">The candidate's right anchor.</param>
    /// <param name="plot">The plot bounds that cap the run.</param>
    /// <param name="blocked">The occupants that can block the candidate.</param>
    /// <param name="laneOrder">The candidate's lane, when known.</param>
    /// <param name="stackIndex">The candidate's visual slot, when known.</param>
    /// <returns>The free width in points, never negative.</returns>
    private static double FreeLeft(
        double right,
        RectD plot,
        IReadOnlyList<LabelOccupant> blocked,
        int? laneOrder,
        int? stackIndex)
    {
        double limit = plot.Left;
        foreach (LabelOccupant occupant in blocked)
        {
            // A stack sibling is not an obstruction, exactly as in Blocked():
            // its box overlaps by design, so it must not end the free run.
            if (occupant.IsStackSiblingOf(laneOrder, stackIndex))
            {
                continue;
            }

            if (occupant.Bounds.Right < right - GeometryMath.Epsilon)
            {
                limit = Math.Max(limit, occupant.Bounds.Right);
            }
        }

        return Math.Max(0, right - limit);
    }

    private static bool IsFinite(RectD rect) =>
        double.IsFinite(rect.X) && double.IsFinite(rect.Y) && double.IsFinite(rect.Width) && double.IsFinite(rect.Height);

    private static bool SameRect(RectD left, RectD right) =>
        GeometryMath.ApproximatelyEqual(left.X, right.X)
        && GeometryMath.ApproximatelyEqual(left.Y, right.Y)
        && GeometryMath.ApproximatelyEqual(left.Width, right.Width)
        && GeometryMath.ApproximatelyEqual(left.Height, right.Height);

    private static bool ValidMetrics(LabelMetrics metrics) =>
        IsFinite(metrics.PlotBounds)
        && IsFinite(metrics.ChartBounds)
        && IsFiniteNonNegative(metrics.LabelGapPt)
        && IsFiniteNonNegative(metrics.RowHeightPt);

    private static bool IsFiniteNonNegative(double value) => double.IsFinite(value) && value >= 0;

    private static LabelPlanCreationOutcome Refused(LabelRefusal refusal) => new(null, refusal);
}
