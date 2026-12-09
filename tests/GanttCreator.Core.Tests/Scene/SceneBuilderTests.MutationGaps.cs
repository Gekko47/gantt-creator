using GanttCreator.Core.Scene;

namespace GanttCreator.Core.Tests.Scene;

/// <summary>
/// Mutation-gap facts for the scene label band: the empty-chart condition, the
/// row's own description as a date-label occupant, the one-day full span, and the
/// catalogue stroke dash.
/// </summary>
public sealed partial class SceneBuilderTests
{
    /// <summary>
    /// Kills SceneBuilder.cs:616 (an ordinary scene reports an intentionally empty
    /// chart).
    /// </summary>
    [Fact]
    public void A_drawable_row_does_not_report_an_empty_chart()
    {
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(Request(Event(1)));

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        Assert.DoesNotContain(
            outcome.Result!.Scene.Warnings,
            warning => warning.Code == SceneWarningCodes.EmptyChart);
    }

    /// <summary>
    /// Kills SceneBuilder.cs:1603 (a row's own description is not a date-label
    /// occupant).
    /// </summary>
    [Fact]
    public void A_rows_own_description_blocks_its_start_date_label()
    {
        // "Row 1" is planned to the Left of the bar, and the bar starts far enough
        // into the plot that the start date would fit beside it were the description
        // absent. The description occupies exactly that gap, so the start label is
        // suppressed while the finish label is planned normally.
        GanttEvent @event = Event(
            1,
            start: new DateOnly(2024, 1, 10),
            finish: new DateOnly(2024, 1, 14),
            dateLabelPosition: GanttDateLabelPosition.Both) with
        {
            LabelPosition = GanttLabelPosition.Left,
        };

        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(@event) with { LabelStyle = new SceneStyle("DefaultText") });

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        SceneText label = Assert.Single(DateLabels(outcome));
        Assert.EndsWith(":date-finish", label.PrimitiveId, StringComparison.Ordinal);
        Assert.Contains(
            outcome.Result!.Scene.Warnings,
            warning => warning.Code == DateLabelBuilder.SuppressedNoSpaceCode);
    }

    /// <summary>
    /// Kills SceneBuilder.cs:1690 (a one-day event's full span loses a day).
    /// </summary>
    [Fact]
    public void A_one_day_event_keeps_its_true_full_span_for_the_date_label()
    {
        // Start and finish are the same day, so the full span is one day wide and
        // equals the visible bar. The span is not clipped, and the start label is
        // planned against a positive width; subtracting the day instead of adding
        // it yields a zero width, which the date-label builder refuses outright.
        GanttEvent @event = Event(
            1,
            start: new DateOnly(2024, 1, 16),
            finish: new DateOnly(2024, 1, 16),
            dateLabelPosition: GanttDateLabelPosition.Both) with
        {
            LabelPosition = GanttLabelPosition.Right,
        };

        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(@event) with { LabelStyle = new SceneStyle("DefaultText") });

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        SceneText label = Assert.Single(DateLabels(outcome));
        Assert.EndsWith(":date-start", label.PrimitiveId, StringComparison.Ordinal);
        Assert.DoesNotContain(
            outcome.Result!.Scene.Warnings,
            warning => warning.Code == "DateLabelRefused");
    }

    /// <summary>
    /// Kills SceneBuilder.cs:1814 and :1815 (a definition's stroke dash is replaced
    /// by the preset's).
    /// </summary>
    [Fact]
    public void A_user_styles_stroke_dash_reaches_the_scene_style()
    {
        // A definition that names a dash is the authority for the resolved scene
        // style; the code-owned preset for the same key carries Solid and must not
        // win. Both the definition branch and its null-coalescing operand are
        // pinned by the emitted bar's own style.
        GanttEvent @event = Event(1, styleKey: "AsPlannedActivity");
        GanttStyleRegistry registry = new(
            [Style("AsPlannedActivity", 8) with { StrokeDash = GanttStrokeDash.Dash }]);

        SceneBuildOutcome outcome = SceneBuilder.TryBuild(RequestWith(registry, @event));

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        SceneRect bar = Assert.Single(
            outcome.Result!.Scene.Primitives.OfType<SceneRect>(),
            primitive => primitive.PrimitiveId
                == ScenePrimitive.CreateId(SceneOwnerId.ForRow(@event.Id), "bar"));
        Assert.Equal(GanttStrokeDash.Dash, bar.Style.StrokeDash);
    }
}
