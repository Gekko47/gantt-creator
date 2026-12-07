using GanttCreator.Core.Scene;

namespace GanttCreator.Core.Tests.Scene;

/// <summary>
/// Tests for the R3.12 orchestrator. Every refusal in
/// <see cref="SceneBuilderRefusal"/> has a positive test here that constructs the
/// bad input and asserts the error path fires, because a validator without a
/// positive test is how a refusal silently stops working.
/// </summary>
public sealed partial class SceneBuilderTests
{
    private static readonly DateOnly _plotStart = new(2024, 1, 1);
    private static readonly DateOnly _plotFinish = new(2024, 1, 31);
    private static readonly ITextMetrics _metrics = new FakeTextMetrics(_ => 8.0, 10.0);
    private static readonly LaneLayoutMetrics _laneMetrics = new(18, 3, 3, 2, 18, 9);

    // A panel at 0..200 and a plot at 200..500 inside a 0..520 chart, so the plot
    // is inside the chart by construction and every default is already coherent.
    // The plot top is 60 because the three header bands total 14 + 16 + 20 = 50pt
    // and are placed above the plot: with a smaller top the period band would be
    // emitted above the chart's own top edge (see the R3.5 finding in the work item).
    private static readonly RectD _plotBounds = new(200, 60, 300, 140);

    /// <summary>
    /// The major-boundary width every request in this file passes (ADR-0038 D2), named
    /// so the closing-boundary arithmetic is asserted from one place.
    /// </summary>
    private const double MajorBoundaryPt = 1;

    /// <summary>
    /// The reserved anchor row's default height (ADR-0038 D1). Used to state the
    /// expected closing boundary as <c>anchor + w/2</c> rather than as a literal, so
    /// the arithmetic is pinned and not the constant that satisfies it today.
    /// </summary>
    private const double AnchorRowPt = 0.25;

    /// <summary>
    /// The header-row overlap the plot-spanning shapes are lifted by (ADR-0037 D1).
    /// </summary>
    /// <remarks>
    /// Named so the delineator's lifted top is asserted as the computed overlap rather
    /// than as a literal that happens to match today. The delineator's top was left
    /// unlifted until a live probe on 2026-10-04 showed it sliding where the bands
    /// beside it stretched.
    /// </remarks>
    private const double TopOverlapPt = 0.5;

    /// <summary>
    /// A span style carrying a forward-diagonal hatch and an optional pattern
    /// background (ADR-0077).
    /// </summary>
    private static GanttStyleDefinition HatchedStyle(string key, string? hatchBackground) =>
        Style(key, 8) with
        {
            HatchPattern = GanttHatchPattern.ForwardDiagonal,
            HatchBackgroundColour = hatchBackground,
        };

    private static GanttStyleDefinition Style(string key, double height, string textColour = "#000000") =>
        new(
            key,
            new HashSet<GanttLabelPosition>
            {
                GanttLabelPosition.Inside,
                GanttLabelPosition.Left,
                GanttLabelPosition.Right,
                GanttLabelPosition.Auto,
            },
            EntityColourCapability.Fill | EntityColourCapability.Stroke,
            GanttLabelPosition.Inside,
            "#92D050",
            "#404040",
            textColour,
            GanttHatchPattern.None,
            0,
            0,
            0.5,
            height,
            8);

    /// <summary>
    /// A user-authored style with its own milestone size. A user style is
    /// one the workbook's own rows carry, so it is not a code-owned preset:
    /// its milestone size is an override of the chart-wide metric.
    /// </summary>
    private static GanttStyleDefinition UserStyle(string key, double milestoneSizePt) =>
        new(
            key,
            new HashSet<GanttLabelPosition> { GanttLabelPosition.Auto },
            EntityColourCapability.Fill | EntityColourCapability.Stroke,
            GanttLabelPosition.Inside,
            "#92D050",
            "#404040",
            "#000000",
            GanttHatchPattern.None,
            0,
            0,
            0.5,
            8,
            milestoneSizePt);

    private static readonly IReadOnlyList<GanttStyleDefinition> SharedStyles =
    [
        Style("AsPlannedActivity", 8),
        Style("AsBuiltActivity", 8),
        Style("CriticalInterval", 8),
        Style("AsPlannedMilestone", 8),
        Style("CriticalMilestone", 8),
    ];

    private static readonly GanttStyleRegistry _registry = new(SharedStyles);

    /// <summary>
    /// A uniform measured grid carrying exactly one height per projected panel row.
    /// </summary>
    /// <remarks>
    /// The count is the event count because the panel now reproduces every source
    /// row, and the measured heights are positional. A fixture that supplied one
    /// height for many rows would now be refused, which is the intended behaviour
    /// rather than an obstacle to work around.
    /// </remarks>
    private static PanelCellGrid Grid(int rowCount) =>
        PanelCellGrid.TryCreate(
            [new PanelColumn("Id", 40), new PanelColumn("Description", 160)],
            [.. Enumerable.Repeat(10.0, rowCount)],
            10,
            ["Id", "Description"],
            allowEmptyRows: rowCount == 0).Grid!;

    private static FrameBandsTheme FrameTheme() => new(
        new SceneStyle("Background"),
        new SceneStyle("AlternateBand"),
        new SceneStyle("MajorGrid"),
        new SceneStyle("YearHeader"),
        new SceneStyle("PeriodHeader"),
        new SceneStyle("Title"));

    [Fact]
    public void A_delay_label_is_white_inside_its_body_and_black_outside_it()
    {
        // The end-to-end scene proof of entity guide section 17. The planner half is
        // covered in LabelPlannerTests; what this adds is that SceneBuilder actually
        // SUPPLIES the outside style. Before this change both LabelPlanRequest call
        // sites omitted OutsideTextStyle, so the section 17 branch was unreachable
        // and every delay label stayed white wherever it was placed - white on the
        // chart background, which is unreadable.
        //
        // A registry whose DelayEvent carries the real DelayText token, so the
        // white asserted here is the catalogue's value and not a literal.
        var delayRegistry = new GanttStyleRegistry(
        [
            Style("AsPlannedActivity", 8),
            Style("DelayEvent", 8, textColour: "#FFFFFF"),
        ]);

        // Two rows: a wide delay bar that keeps its label inside the red body, and a
        // narrow one whose label cannot fit and is pushed outside it.
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(
                Event(1, GanttEntityType.DelayEvent, new DateOnly(2024, 1, 2), new DateOnly(2024, 1, 20), "DelayEvent"),
                Event(2, GanttEntityType.DelayEvent, new DateOnly(2024, 1, 2), new DateOnly(2024, 1, 3), "DelayEvent"))
            with
            {
                Registry = delayRegistry,
                LabelStyle = new SceneStyle("DefaultText"),
            });

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);

        // Both rows contribute a description label, and the two must disagree on
        // colour: the wide bar's label sits inside the red body, the narrow bar's
        // does not. Asserting both colours are present is the section 17 proof - if
        // the outside style were never supplied, both labels would be white.
        string[] labelColours =
        [
            .. outcome.Result!.Scene.Primitives
                .OfType<SceneText>()
                .Where(text => text.PrimitiveId.EndsWith(":label", StringComparison.Ordinal))
                .Select(text => text.Style.TextColour?.ToString() ?? "(null)"),
        ];

        Assert.Contains("#FFFFFF", labelColours);
        Assert.Contains("#000000", labelColours);
    }

    [Fact]
    public void A_non_delay_label_is_not_recoloured_by_the_outside_style()
    {
        // The control for the row above. A planned activity's label must keep its own
        // style's text colour whether it is placed inside or outside, so the section
        // 17 switch cannot be quietly widened to every entity.
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(Event(1))
            with { LabelStyle = new SceneStyle("DefaultText") });

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);

        SceneText label = Assert.Single(
            outcome.Result!.Scene.Primitives
                .OfType<SceneText>(),
            text => text.OwnerId.Kind == SceneOwnerKind.Row
                && text.PrimitiveId.EndsWith(":label", StringComparison.Ordinal));

        // The shared Style helper gives AsPlannedActivity the #000000 DefaultText
        // value, so the label is black - but it got there through its OWN resolved
        // style, not through the outside style.
        Assert.Equal("#000000", label.Style.TextColour?.ToString());
    }

    [Fact]
    public void A_blank_date_label_selection_renders_no_date_labels()
    {
        // R5.18m (owner ruling 2026-11-13): a blank DateLabelPosition cell, and a
        // stored `Auto`, both resolve to the type default, which is None -- a bar
        // shows no dates until the user asks for them. The label pass requires a
        // resolved LabelStyle, so the request supplies one exactly as the
        // description-label tests do.
        GanttEvent centred = Event(
            1,
            start: new DateOnly(2024, 1, 11),
            finish: new DateOnly(2024, 1, 21))
        with { Description = null };
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(centred) with { LabelStyle = new SceneStyle("DefaultText") });

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        Assert.Empty(DateLabels(outcome));
    }

    [Fact]
    public void A_stored_auto_date_label_selection_renders_no_date_labels()
    {
        // The legacy stored text keeps parsing (no workbook is rewritten), and it
        // now means the type default rather than "both labels".
        GanttEvent centred = Event(
            1,
            start: new DateOnly(2024, 1, 11),
            finish: new DateOnly(2024, 1, 21),
            dateLabelPosition: GanttDateLabelPosition.Auto)
        with { Description = null };
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(centred) with { LabelStyle = new SceneStyle("DefaultText") });

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        Assert.Empty(DateLabels(outcome));
    }

    [Fact]
    public void Both_date_label_selection_renders_both_date_labels()
    {
        // `Both` is the explicit both-dates choice (owner ruling 2026-11-13).
        //
        // The bar is centred mid-month with a blank description. Each date
        // label measures 80pt (10 chars x the 8pt per-character fake
        // advance), so the bar needs ~80pt of plot free on both sides; a
        // description label on either side would collide with one of them,
        // so the description is blanked (the same isolation the milestone
        // date-label test uses). The default 05/01-10/01 bar sits 40pt from
        // the plot's left edge, too narrow for a Left date label.
        GanttEvent centred = Event(
            1,
            start: new DateOnly(2024, 1, 11),
            finish: new DateOnly(2024, 1, 21),
            dateLabelPosition: GanttDateLabelPosition.Both)
        with { Description = null };
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(centred) with { LabelStyle = new SceneStyle("DefaultText") });

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        SceneText[] dateLabels = DateLabels(outcome);
        Assert.Equal(2, dateLabels.Length);
        Assert.Contains(dateLabels, text => text.PrimitiveId.EndsWith(":date-start", StringComparison.Ordinal));
        Assert.Contains(dateLabels, text => text.PrimitiveId.EndsWith(":date-finish", StringComparison.Ordinal));
    }

    [Fact]
    public void Start_date_label_selection_renders_only_the_start_date_label()
    {
        // R5.14: the row's choice selects which date label the scene
        // plans. Start hides the finish label.
        // The same centred, description-less bar as the Auto test, so the
        // one surviving label (Start) has room on its Left side.
        GanttEvent centred = Event(
            1,
            start: new DateOnly(2024, 1, 11),
            finish: new DateOnly(2024, 1, 21),
            dateLabelPosition: GanttDateLabelPosition.Start)
        with { Description = null };
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(centred) with { LabelStyle = new SceneStyle("DefaultText") });

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        SceneText only = Assert.Single(DateLabels(outcome));
        Assert.EndsWith(":date-start", only.PrimitiveId, StringComparison.Ordinal);
    }

    [Fact]
    public void Finish_date_label_selection_renders_only_the_finish_date_label()
    {
        // R5.14: Finish hides the start label. A span is the only kind
        // that may name Finish, so this event keeps its finish date.
        // The same centred, description-less bar as the Auto test, so the
        // one surviving label (Finish) has room on its Right side.
        GanttEvent centred = Event(
            1,
            start: new DateOnly(2024, 1, 11),
            finish: new DateOnly(2024, 1, 21),
            dateLabelPosition: GanttDateLabelPosition.Finish)
        with { Description = null };
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(centred) with { LabelStyle = new SceneStyle("DefaultText") });

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        SceneText only = Assert.Single(DateLabels(outcome));
        Assert.EndsWith(":date-finish", only.PrimitiveId, StringComparison.Ordinal);
    }

    [Fact]
    public void None_date_label_selection_renders_no_date_labels()
    {
        // R5.14 D5 (second owner ruling 2026-10-14): None names
        // no date labels, so the scene plans an empty date-label
        // set -- the build succeeds with no date-start/date-finish
        // primitives and no warning. The same centred,
        // description-less bar as the Auto test, so any label the
        // builder might still plan would have room.
        GanttEvent centred = Event(
            1,
            start: new DateOnly(2024, 1, 11),
            finish: new DateOnly(2024, 1, 21),
            dateLabelPosition: GanttDateLabelPosition.None)
        with { Description = null };
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(centred) with { LabelStyle = new SceneStyle("DefaultText") });

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        Assert.Empty(DateLabels(outcome));
    }

    /// <summary>
    /// The section-23 date labels a scene planned, identified by their
    /// stable role-derived ids (<c>:date-start</c> / <c>:date-finish</c>).
    /// </summary>
    private static SceneText[] DateLabels(SceneBuildOutcome outcome) =>
        [.. outcome.Result!.Scene.Primitives
            .OfType<SceneText>()
            .Where(text => text.PrimitiveId.EndsWith(":date-start", StringComparison.Ordinal)
                || text.PrimitiveId.EndsWith(":date-finish", StringComparison.Ordinal))];

    private static SceneBuildRequest Request(params GanttEvent[] events) =>
        RequestWith(_registry, events);

    /// <summary>
    /// Builds a request whose registry is the one supplied, so a test can
    /// resolve user-authored styles for more than one event.
    /// </summary>
    private static SceneBuildRequest RequestWith(GanttStyleRegistry registry, params GanttEvent[] events) =>
        new()
        {
            Events = events,
            Registry = registry,
            Grid = Grid(events.Length),
            PlotBounds = _plotBounds,
            Metrics = _metrics,
            LaneMetrics = _laneMetrics,
            FrameTheme = FrameTheme(),
            PlotStart = _plotStart,
            PlotFinish = _plotFinish,
            MajorBoundaryPt = 1,
            MilestoneSizePt = 8,
            // Every band height must be strictly positive, and the three bands must
            // fit above the plot: 14 + 16 + 20 = 50, leaving 110 of plot height.
            TitleBandHeightPt = 14,
            YearBandHeightPt = 16,
            PeriodBandHeightPt = 20,
            // §24 delineator tokens, positive so the line builder has a width to use.
            // A request that omits them has no line width, which the builder refuses
            // rather than defaulting.
            DelineatorLinePt = 1,
            DelineatorStackGapPt = 10,
            LabelGapPt = 2,
            RowHeightPt = 8,
            ChartPadding = ChartPaddingPt.Uniform(0),
            MinimumHeaderLabelWidthPt = 0,
        };

    private static GanttEvent Event(
        int row,
        GanttEntityType type = GanttEntityType.AsPlannedActivity,
        DateOnly? start = null,
        DateOnly? finish = null,
        string? styleKey = "AsPlannedActivity",
        bool visible = true,
        GanttRowId? parentId = null,
        GanttDateLabelPosition? dateLabelPosition = null) =>
        new(
            row,
            GanttRowId.New(),
            GanttRowId.New(),
            0,
            type,
            $"Row {row}",
            start ?? new DateOnly(2024, 1, 5),
            finish ?? (type is GanttEntityType.AsPlannedMilestone or GanttEntityType.CustomMilestone
                ? null
                : new DateOnly(2024, 1, 10)),
            parentId,
            styleKey,
            null,
            null,
            null,
            visible,
            null)
        {
            // R5.14: the row's date-label choice is a non-positional
            // init property, so the helper sets it through an object
            // initializer; null (the default) is Auto = both labels.
            DateLabelPosition = dateLabelPosition,
        };


    [Fact]
    public void A_custom_milestone_row_renders_a_diamond()
    {
        // A Custom Milestone row is a milestone row, so it must reach the
        // milestone marker builder. It was missing from that pass, so a
        // custom milestone rendered no diamond at all.
        GanttStyleRegistry registry = new([UserStyle("MyMilestone", 0)]);
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            MilestoneRequest(
                Event(1, GanttEntityType.CustomMilestone, styleKey: "MyMilestone"),
                registry));

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        Assert.Contains(outcome.Result!.Scene.Primitives, p => p.ZLayer == ZLayer.Milestone);
    }

    [Fact]
    public void A_user_authored_style_milestone_size_overrides_the_chart_metric()
    {
        // The style's own size wins when it is greater than zero, so a custom
        // style can carry its own diamond size.
        GanttStyleRegistry registry = new([UserStyle("MyMilestone", 16)]);
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            MilestoneRequest(
                Event(1, GanttEntityType.CustomMilestone, styleKey: "MyMilestone"),
                registry));

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        Assert.Equal(16, DiamondSpan(outcome.Result!), 3);
    }

    [Fact]
    public void A_zero_style_milestone_size_uses_the_chart_metric()
    {
        // Zero means "use the chart's milestone size", so the chart-wide knob
        // stays live for a style that does not set its own.
        GanttStyleRegistry registry = new([UserStyle("MyMilestone", 0)]);
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            MilestoneRequest(
                Event(1, GanttEntityType.CustomMilestone, styleKey: "MyMilestone"),
                registry));

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        Assert.Equal(8, DiamondSpan(outcome.Result!), 3);
    }

    [Fact]
    public void A_built_in_milestone_always_uses_the_chart_metric()
    {
        // A built-in style's row carries the catalogue's token default, not a
        // live value, so honouring it would shadow the chart-wide knob.
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(Event(1, GanttEntityType.AsPlannedMilestone)));

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        Assert.Equal(8, DiamondSpan(outcome.Result!), 3);
    }

    /// <summary>
    /// Builds a request whose registry is the one supplied, so a test can
    /// resolve a user-authored style.
    /// </summary>
    private static SceneBuildRequest MilestoneRequest(
        GanttEvent milestone,
        GanttStyleRegistry registry)
    {
        SceneBuildRequest request = Request(milestone);
        return new SceneBuildRequest
        {
            Events = request.Events,
            Registry = registry,
            Grid = request.Grid,
            PlotBounds = request.PlotBounds,
            Metrics = request.Metrics,
            LaneMetrics = request.LaneMetrics,
            FrameTheme = request.FrameTheme,
            PlotStart = request.PlotStart,
            PlotFinish = request.PlotFinish,
            MajorBoundaryPt = request.MajorBoundaryPt,
            MilestoneSizePt = request.MilestoneSizePt,
            TitleBandHeightPt = request.TitleBandHeightPt,
            YearBandHeightPt = request.YearBandHeightPt,
            PeriodBandHeightPt = request.PeriodBandHeightPt,
            DelineatorLinePt = request.DelineatorLinePt,
            DelineatorStackGapPt = request.DelineatorStackGapPt,
            LabelGapPt = request.LabelGapPt,
            RowHeightPt = request.RowHeightPt,
            ChartPadding = request.ChartPadding,
            MinimumHeaderLabelWidthPt = request.MinimumHeaderLabelWidthPt,
        };
    }

    /// <summary>
    /// Returns the tip-to-tip span of the scene's milestone diamond.
    /// </summary>
    private static double DiamondSpan(SceneBuildResult result)
    {
        ScenePolygon diamond = Assert.IsType<ScenePolygon>(
            Assert.Single(
                result.Scene.Primitives,
                primitive => primitive.ZLayer == ZLayer.Milestone));
        return diamond.Points.Max(point => point.X) - diamond.Points.Min(point => point.X);
    }

    [Fact]
    public void A_valid_request_builds_a_scene_with_the_frame_and_the_bar()
    {
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(Request(Event(1)));

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        // The frame contributes a chart background at Background and the bar sits
        // at ActivityBody, so both layers must be present for a complete scene.
        Assert.Contains(outcome.Result!.Scene.Primitives, p => p.ZLayer == ZLayer.Background);
        Assert.Contains(outcome.Result!.Scene.Primitives, p => p.ZLayer == ZLayer.ActivityBody);
        Assert.Equal(_plotBounds, outcome.Result!.Scene.PlotBounds);
    }

    [Fact]
    public void A_null_request_is_refused()
    {
        Assert.Equal(SceneBuilderRefusal.NullRequest, SceneBuilder.TryBuild(null).Refusal);
    }

    [Fact]
    public void An_empty_event_list_is_refused()
    {
        Assert.Equal(SceneBuilderRefusal.EmptyEvents, SceneBuilder.TryBuild(Request()).Refusal);
    }

    [Fact]
    public void A_null_event_list_is_refused()
    {
        // The guard's FIRST disjunct. Without this fact, deleting the null check makes
        // the builder dereference Events.Count on a null list, and the remaining
        // empty-list facts still pass because they supply an instance.
        Assert.Equal(
            SceneBuilderRefusal.EmptyEvents,
            SceneBuilder.TryBuild(Request(Event(1)) with { Events = null! }).Refusal);
    }

    [Fact]
    public void A_null_event_entry_is_refused()
    {
        // The guard's THIRD disjunct. Nothing else in the suite constructs a list
        // carrying a null entry, so this is the one branch a mutation can delete
        // without a red test - and the one that stops a null reaching lane layout.
        Assert.Equal(
            SceneBuilderRefusal.EmptyEvents,
            SceneBuilder.TryBuild(Request(Event(1)) with { Events = [null!] }).Refusal);
    }

    [Fact]
    public void An_intentionally_empty_live_scene_still_builds_its_frame()
    {
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(Request() with { AllowEmptyEvents = true });

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        Assert.Contains(outcome.Result!.Scene.Primitives, primitive => primitive.PrimitiveId == "chart:background");
        Assert.DoesNotContain(outcome.Result!.Scene.Primitives, primitive => primitive.ZLayer == ZLayer.ActivityBody);
    }

    [Fact]
    public void A_null_text_metrics_seam_is_refused()
    {
        Assert.Equal(
            SceneBuilderRefusal.NullMetrics,
            SceneBuilder.TryBuild(Request(Event(1)) with { Metrics = null }).Refusal);
    }

    [Fact]
    public void A_null_measured_grid_is_refused()
    {
        Assert.Equal(
            SceneBuilderRefusal.NullPanelGrid,
            SceneBuilder.TryBuild(Request(Event(1)) with { Grid = null }).Refusal);
    }

    [Fact]
    public void Null_bounds_are_refused()
    {
        Assert.Equal(SceneBuilderRefusal.NullBounds, SceneBuilder.TryBuild(Request(Event(1)) with { PlotBounds = null }).Refusal);
    }

    [Fact]
    public void The_declared_chart_bounds_equal_the_emitted_chart_background()
    {
        // The regression this item fixes. Entity guide section 2 defines ChartBounds
        // as the union of the title, panel, headers, and plot, so the frame builder
        // derives it; the scene must then be created with that same value. It was
        // previously created with a caller-supplied chart bounds instead, so the
        // scene could declare bounds the chart:background it contained did not have.
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(Request(Event(1)));

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        SceneRect background = Assert.Single(
            outcome.Result!.Scene.Primitives.OfType<SceneRect>(),
            rect => rect.PrimitiveId == "chart:background");
        Assert.Equal(background.Bounds, outcome.Result!.Scene.ChartBounds);
    }

    [Fact]
    public void An_awkward_measured_geometry_still_produces_a_self_consistent_scene()
    {
        // The R3.12 fixture had to place the panel at y=20 and the plot at y=110 to
        // keep the header bands inside its declared chart. With chart bounds derived
        // rather than supplied, that fudge is no longer needed: the bands may extend
        // above the plot and the scene stays coherent, because the chart bounds
        // follow the content instead of constraining it.
        //
        // The profile is named because this fixture's geometry puts the year band
        // ABOVE the origin (20 - 20 - 16 = -16). That is legitimate in the EXPORT
        // coordinate space, which the renderer translates to a zero origin, and it
        // is not legitimate on a live sheet, where nothing can be drawn above row
        // 1 (ADR-0047). The live case has its own test below.
        SceneBuildRequest request = Request(Event(1)) with
        {
            Profile = SceneCompositionProfile.Raster,
            PlotBounds = new RectD(200, 20, 300, 140),
        };

        SceneBuildOutcome outcome = SceneBuilder.TryBuild(request);

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        SceneValidationReport report = SceneValidator.Validate(outcome.Result!.Scene);
        Assert.True(report.IsClean, "Findings: " + string.Join("; ", report.Findings));
    }

    /// <summary>
    /// ADR-0047: a live chart's coordinates are the sheet's own, so content that
    /// would start above row 1 cannot be drawn where the model says. Excel
    /// clamps it instead, which moves the band down over the row it belongs to,
    /// so the build is refused rather than silently misplaced.
    /// </summary>
    [Fact]
    public void A_live_chart_whose_content_would_start_above_the_sheet_is_refused()
    {
        // The same geometry as the awkward case above: the year band's top is
        // 20 - 20 - 16 = -16, which is above the top of the sheet.
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(Event(1)) with
            {
                Profile = SceneCompositionProfile.LiveExcel,
                PlotBounds = new RectD(200, 20, 300, 140),
            });

        Assert.False(outcome.Succeeded, "The build succeeded, so a chart that cannot be drawn was composed.");
        Assert.Equal(SceneBuilderRefusal.ChartAboveSheet, outcome.Refusal);
    }

    [Fact]
    public void A_frame_layout_refusal_that_is_not_sheet_overflow_maps_to_invalid_layout_settings()
    {
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(Event(1)) with
            {
                TitleBandHeightPt = -1,
            });

        Assert.False(outcome.Succeeded);
        Assert.Equal(SceneBuilderRefusal.InvalidLayoutSettings, outcome.Refusal);
    }

    /// <summary>
    /// ADR-0047: the frame's own top margin may reach above the sheet, and is
    /// then clamped - the frame is shortened at the top so that its BOTTOM edge
    /// stays exactly where it belongs. A clamped top with an unchanged height
    /// would move the bottom down, and the chart's background and right edge
    /// would end below the row they belong to.
    /// </summary>
    [Fact]
    public void A_live_frame_whose_top_margin_reaches_above_the_sheet_is_shortened_at_the_top()
    {
        // The content's top is 0 (the year band sits on the sheet's top edge) and
        // the frame's top margin reaches 6pt above it, so the unclamped frame
        // would start at -6.
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(Event(1)) with
            {
                Profile = SceneCompositionProfile.LiveExcel,
                PlotBounds = new RectD(200, 36, 300, 140),
                ChartPadding = new ChartPaddingPt(0, 6, 0, 0),
            });

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        GanttScene scene = outcome.Result!.Scene;

        Assert.Equal(0, scene.ChartBounds.Top, precision: 9);

        // The bottom is where it was: the content's bottom (the plot's, 36 + 140)
        // plus the bottom margin. A clamp that moved the bottom would be the
        // defect this test exists to prevent.
        Assert.Equal(176, scene.ChartBounds.Bottom, precision: 9);

        Assert.Contains(
            scene.Warnings,
            warning => warning.Code == "FrameClampedToSheet");
    }

    /// <summary>
    /// ADR-0048: a live chart's title is an owned textbox placed in the table's own
    /// columns, so the table and the title sit to the LEFT of the plot. The border
    /// must enclose them, or the chart reads as two unrelated objects.
    /// </summary>
    [Fact]
    public void A_live_charts_border_encloses_the_visible_data_table()
    {
        // A grid whose table starts at X=40: a real workbook's table starts after
        // the hidden engine columns, so the origin is a measurement, not a zero.
        PanelCellGrid grid = PanelCellGrid.TryCreate(
            [new PanelColumn("Type", 40), new PanelColumn("Description", 160)],
            [10.0],
            10,
            ["Type", "Description"],
            originTopPt: 60,
            originLeftPt: 40,
            topPaddingHeightPt: 6,
            bottomPaddingHeightPt: 6,
            anchorRowHeightPt: 0.25).Grid!;

        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(Event(1)) with
            {
                Profile = SceneCompositionProfile.LiveExcel,
                Grid = grid,
                PlotBounds = new RectD(300, 60, 300, 140),
            });

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        GanttScene scene = outcome.Result!.Scene;

        // The vertical rule closes on the GUTTER's outer edge - the chart's own left
        // margin - not on the table's first column and not at the plot's left edge (owner
        // ruling 2026-11-16). Its CENTRE sits half the frame stroke INSIDE that edge,
        // because on the live sheet a stroke is drawn inside the rectangle it closes
        // (ADR-0061 D4), so the stroke spans the margin boundary exactly. This grid
        // declares no gutter, so its outer edge and the table's origin are one coordinate.
        const double halfStroke = 0.5;
        SceneLine left = scene.Primitives.OfType<SceneLine>()
            .Single(line => string.Equals(line.PrimitiveId, "chart:frame:left", StringComparison.Ordinal));
        Assert.Equal(grid.PanelLeftPt + halfStroke, left.From!.X, precision: 9);
        Assert.Equal(grid.PanelLeftPt + halfStroke, left.To!.X, precision: 9);

        // The top and bottom rules START at the frame's left edge and run to the plot's
        // right edge, so the frame is ONE rectangle rather than a step.
        SceneLine top = scene.Primitives.OfType<SceneLine>()
            .Single(line => string.Equals(line.PrimitiveId, "chart:frame:top", StringComparison.Ordinal));
        Assert.Equal(grid.PanelLeftPt, top.From!.X, precision: 9);
        Assert.Equal(600, top.To!.X, precision: 9);

        // The BACKGROUND is untouched: a background over the table would paint
        // the user's own cells, so only the border grew.
        SceneRect background = scene.Primitives.OfType<SceneRect>()
            .Single(rect => string.Equals(rect.PrimitiveId, "chart:background", StringComparison.Ordinal));
        Assert.Equal(300, background.Bounds.Left, precision: 9);
    }

    /// <summary>
    /// The live panel rectangle is the measured table, not the plot: its width is the
    /// SUM of every column's measured width and its edges are the table's own.
    /// </summary>
    /// <remarks>
    /// <para>
    /// The rectangle is not emitted as its own primitive. On the live path
    /// <see cref="PanelBuilder"/> is not called at all (the worksheet's own cells are
    /// the panel), so <c>LiveDataPanelBounds</c> reaches the scene only as the union
    /// the outer frame is drawn on, and the frame's edges are what this fact reads.
    /// </para>
    /// <para>
    /// <b>Why two unequal columns, and why the table must extend past the plot.</b> A
    /// one-column grid makes <c>Sum</c> and <c>Max</c> the same number, and a table
    /// narrower than the plot leaves the union's right edge on the plot's, so a
    /// <c>Sum</c> → <c>Max</c> mutation would never reach the frame and the test would
    /// pass for the wrong reason. Here the larger column is 400 while the sum is 600,
    /// and the table spans 30..640 against a plot of 300..600, so both mutated edges
    /// move the frame.
    /// </para>
    /// </remarks>
    [Fact]
    public void The_live_frames_edges_are_the_tables_edges_and_its_width_is_the_summed_columns()
    {
        PanelCellGrid grid = PanelCellGrid.TryCreate(
            [new PanelColumn("Type", 200), new PanelColumn("Description", 400)],
            [10.0],
            10,
            ["Type", "Description"],
            originTopPt: 60,
            originLeftPt: 40,
            leadingGutterPt: 10).Grid!;

        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(Event(1)) with
            {
                Profile = SceneCompositionProfile.LiveExcel,
                Grid = grid,
                PlotBounds = new RectD(300, 60, 300, 140),
            });

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        GanttScene scene = outcome.Result!.Scene;

        // The left edge is the GUTTER's outer edge (30), not the table's origin (40) and not
        // the plot's left edge: the gutter is the chart's left margin and sits INSIDE the
        // frame, so the margin reads the same on all four sides (owner ruling 2026-11-16).
        // As above, the stroke centre sits half a stroke inside the outline it closes.
        const double halfStroke = 0.5;
        SceneLine left = scene.Primitives.OfType<SceneLine>()
            .Single(line => string.Equals(line.PrimitiveId, "chart:frame:left", StringComparison.Ordinal));
        Assert.Equal(grid.PanelLeftPt + halfStroke, left.From!.X, precision: 9);
        Assert.Equal(grid.PanelLeftPt + halfStroke, left.To!.X, precision: 9);
        Assert.Equal(30 + halfStroke, left.From!.X, precision: 9);

        // The right edge is the origin plus the SUM of the measured column widths
        // (40 + 200 + 400). The largest column alone would close the frame at 440,
        // and swapping the subtraction for an addition would put it far past 640.
        SceneLine right = scene.Primitives.OfType<SceneLine>()
            .Single(line => string.Equals(line.PrimitiveId, "chart:frame:right", StringComparison.Ordinal));
        Assert.Equal(640 - halfStroke, right.From!.X, precision: 9);
        Assert.Equal(640 - halfStroke, right.To!.X, precision: 9);
    }

    /// <summary>
    /// A live grid with NO visible columns still builds, and the frame encloses the plot
    /// rather than collapsing onto the zero-width panel (ADR-0065 D4).
    /// </summary>
    [Fact]
    public void A_zero_column_live_grid_still_builds_and_the_frame_encloses_the_plot()
    {
        // The live grid's right edge is the plot anchor's measured left edge; with every
        // table column hidden the probe measured both at the table origin (40 here).
        PanelCellGrid grid = PanelCellGrid.TryCreate(
            [],
            [10.0],
            10,
            [],
            originTopPt: 60,
            originLeftPt: 40,
            leadingGutterPt: 10,
            plotOriginRightPt: 40).Grid!;

        Assert.Empty(grid.Columns);
        Assert.Equal(0d, grid.TotalWidthPt);

        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(Event(1)) with
            {
                Profile = SceneCompositionProfile.LiveExcel,
                Grid = grid,
                PlotBounds = new RectD(300, 60, 300, 140),
            });

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);

        const double halfStroke = 0.5;
        SceneLine left = outcome.Result!.Scene.Primitives.OfType<SceneLine>()
            .Single(line => string.Equals(line.PrimitiveId, "chart:frame:left", StringComparison.Ordinal));
        SceneLine right = outcome.Result.Scene.Primitives.OfType<SceneLine>()
            .Single(line => string.Equals(line.PrimitiveId, "chart:frame:right", StringComparison.Ordinal));

        // The gutter strip is still the left margin, and the plot still closes the right edge:
        // the zero-width panel contributes 30..40, the plot contributes 300..600.
        Assert.Equal(30 + halfStroke, left.From!.X, precision: 9);
        Assert.Equal(600 - halfStroke, right.From!.X, precision: 9);
    }

    /// <summary>
    /// The live frame's LEFT margin reads the measured gutter, the same 4pt the other three
    /// sides take from <c>ChartOuterPaddingPt</c> (owner ruling 2026-11-16).
    /// </summary>
    /// <remarks>
    /// The other three sides are the chart bounds' own margins; the gutter is sized from the
    /// same token (ADR-0061 D3). This pins the coupling rather than the number: whatever the
    /// gutter measures, the frame closes on its OUTER edge, so a frame drawn at the table's
    /// first column - the 2026-11-15 interim state, reported as "the left framing border has
    /// mistakenly been moved inward" - fails here.
    /// </remarks>
    [Fact]
    public void The_live_frames_left_margin_is_the_measured_gutter()
    {
        double gutterPt = GanttCatalogues.MetricDefault("ChartOuterPaddingPt");
        PanelCellGrid grid = PanelCellGrid.TryCreate(
            [new PanelColumn("Type", 120)],
            [10.0],
            10,
            ["Type"],
            originTopPt: 60,
            originLeftPt: 40,
            leadingGutterPt: gutterPt).Grid!;

        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(Event(1)) with
            {
                Profile = SceneCompositionProfile.LiveExcel,
                Grid = grid,
                PlotBounds = new RectD(300, 60, 300, 140),
            });

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        SceneLine left = outcome.Result!.Scene.Primitives.OfType<SceneLine>()
            .Single(line => string.Equals(line.PrimitiveId, "chart:frame:left", StringComparison.Ordinal));

        // The stroke centre is half a stroke inside the outline; the OUTLINE is the margin.
        const double halfStroke = 0.5;
        Assert.Equal(gutterPt, 40 - (left.From!.X - halfStroke), precision: 9);
    }

    /// <summary>
    /// An intentionally empty live chart is built, carries the reason it is empty, and draws
    /// only the chart's own furniture (owner ruling 2026-11-16).
    /// </summary>
    /// <remarks>
    /// The orchestrator used to refuse "no row can be drawn" outright, which raised a modal
    /// error for the normal first-Add step. The scene now reports the state instead, so the
    /// Warnings panel can say why the plot is blank after the refresh has finished.
    /// </remarks>
    [Fact]
    public void An_empty_live_chart_carries_the_reason_it_is_empty()
    {
        GanttEvent removed = Event(1);
        PanelCellGrid grid = PanelCellGrid.TryCreate(
            [new PanelColumn("Type", 120)],
            [10.0],
            10,
            ["Type"],
            originTopPt: 60,
            originLeftPt: 40,
            allowEmptyRows: true).Grid!;

        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(removed) with
            {
                Events = [],
                AllowEmptyEvents = true,
                Profile = SceneCompositionProfile.LiveExcel,
                Grid = grid,
                PlotBounds = new RectD(300, 60, 300, 140),
            });

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        GanttScene scene = outcome.Result!.Scene;

        // Why the plot is blank travels with the scene, not only with a dialog.
        Assert.Contains(scene.Warnings, warning => warning.Code == SceneWarningCodes.EmptyChart);

        // The frame and the period bands are drawn; nothing row-owned is.
        Assert.Contains(scene.Primitives, primitive => primitive.PrimitiveId == "chart:frame:left");
        Assert.DoesNotContain(
            scene.Primitives,
            primitive => primitive.PrimitiveId.StartsWith(removed.Id.Value, StringComparison.Ordinal));
    }

    [Fact]
    public void The_outer_padding_is_included_and_translating_the_chart_to_a_zero_origin_changes_no_relationship()
    {
        // The product decision recorded in entity guide §1: the outer padding is part
        // of the chart bounds, and a renderer places the chart by translating the
        // bounds to a zero origin and carrying one delta. Excel cannot express a
        // negative shape offset, so a negative chart origin is a real placement case,
        // not a hypothetical one - the content union starts at the panel origin here,
        // so the derived bounds start at minus exactly one padding. The panel theme
        // is what supplies that origin: with no panel the union starts at the plot,
        // whose left edge is 200, and the derived bounds are positive.
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(Event(1), Event(2, GanttEntityType.AsPlannedMilestone)) with
            {
                ChartPadding = ChartPaddingPt.Uniform(6),
                Panel = new PanelTheme(
                    new SceneStyle("BodyFill"),
                    new SceneStyle("BodyText"),
                    new SceneStyle("HeaderFill"),
                    new SceneStyle("HeaderText"),
                    new SceneStyle("Border")),
                // A drawn panel belongs to a profile whose destination has no cells of
                // its own. The live profile is refused a panel (R4.8A D4), so a
                // panel-bearing test must name the profile it is really exercising.
                Profile = SceneCompositionProfile.Raster,
            });

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        GanttScene scene = outcome.Result!.Scene;

        // The negative origin is reachable, and negative by exactly one padding, on
        // the axis where the content genuinely extends left of zero: the panel's left
        // edge sits at 0 while the plot's is at 200, so the union starts at 0 and the
        // derived bounds start at minus one padding.
        //
        // The vertical origin is no longer asserted negative. It used to be, but only
        // because the caller supplied a `PanelBounds` whose top happened to be 0 - an
        // arbitrary rectangle, not a measurement. Now that the panel's own bounds are
        // derived, the content's top is the period band and the derived top is
        // positive. The subject of this test is that the translation is lossless, and
        // that holds for a negative origin on either axis.
        Assert.True(scene.ChartBounds.Left < 0, $"Expected a negative origin, got {scene.ChartBounds}.");
        Assert.Equal(-6, scene.ChartBounds.Left, precision: 9);

        // The padding's presence on all four sides is pinned in FrameBandsBuilderTests,
        // where the builder reports the content and title rectangles it derived the
        // bounds from. Here the contract under test is only that the translation is
        // lossless.

        // Now translate the whole scene to a zero origin - the operation a renderer
        // performs - and prove it is lossless. The check is against the ORIGINAL scene,
        // not against arithmetic restated in the test, so a translation that moved
        // only some primitive kinds, or moved a kind's two geometry members by
        // different amounts, would fail here.
        GanttScene placed = Translate(scene, -scene.ChartBounds.Left, -scene.ChartBounds.Top);

        Assert.Equal(0, placed.ChartBounds.Left, precision: 9);
        Assert.Equal(0, placed.ChartBounds.Top, precision: 9);
        Assert.Equal(scene.ChartBounds.Width, placed.ChartBounds.Width, precision: 9);
        Assert.Equal(scene.ChartBounds.Height, placed.ChartBounds.Height, precision: 9);
        Assert.Equal(scene.Primitives.Count, placed.Primitives.Count);

        foreach ((ScenePrimitive before, ScenePrimitive after) in scene.Primitives.Zip(placed.Primitives))
        {
            Assert.Equal(before.PrimitiveId, after.PrimitiveId);
            string which = $"{before.GetType().Name} {before.PrimitiveId}";
            Assert.True(
                GeometryMath.ApproximatelyEqual(LeftOf(before) - scene.ChartBounds.Left, LeftOf(after)),
                $"{which}: left {LeftOf(before)} did not shift by the delta; placed at {LeftOf(after)}.");
            Assert.True(
                GeometryMath.ApproximatelyEqual(TopOf(before) - scene.ChartBounds.Top, TopOf(after)),
                $"{which}: top {TopOf(before)} did not shift by the delta; placed at {TopOf(after)}.");
        }

        // Every kind must actually have been present, or the sweep above would have
        // proved nothing about three of the four geometry shapes.
        Assert.Contains(scene.Primitives, primitive => primitive is SceneRect);
        Assert.Contains(scene.Primitives, primitive => primitive is SceneLine);
        Assert.Contains(scene.Primitives, primitive => primitive is ScenePolygon);
        Assert.Contains(scene.Primitives, primitive => primitive is SceneText);

        // And the decisive one: translating must not change the scene's validity, so a
        // zero origin cannot be what makes a label fit or a plot containment pass.
        Assert.Equal(
            SceneValidator.Validate(scene).IsClean,
            SceneValidator.Validate(placed).IsClean);
    }

    /// <summary>
    /// Gets a primitive's left edge, whichever member holds its geometry.
    /// </summary>
    private static double LeftOf(ScenePrimitive primitive) =>
        primitive switch
        {
            SceneRect rect => rect.Bounds.Left,
            SceneLine line => line.From.X,
            ScenePolygon polygon => polygon.Points.Min(point => point.X),
            SceneText text => text.TextBounds.Left,
            _ => 0,
        };

    /// <summary>Gets a primitive's top edge, whichever member holds its geometry.</summary>
    private static double TopOf(ScenePrimitive primitive) =>
        primitive switch
        {
            SceneRect rect => rect.Bounds.Top,
            SceneLine line => line.From.Y,
            ScenePolygon polygon => polygon.Points.Min(point => point.Y),
            SceneText text => text.TextBounds.Top,
            _ => 0,
        };

    private static ScenePrimitive Shift(ScenePrimitive primitive, double dx, double dy) =>
        primitive switch
        {
            SceneRect rect => new SceneRect(
                rect.PrimitiveId, rect.OwnerId, rect.ZLayer, Shift(rect.Bounds, dx, dy), rect.Style,
                rect.EntityType, rect.LaneOrder, rect.StackIndex, rect.SortOrder),
            SceneLine line => new SceneLine(
                line.PrimitiveId, line.OwnerId, line.ZLayer,
                new PointD(line.From.X + dx, line.From.Y + dy),
                new PointD(line.To.X + dx, line.To.Y + dy),
                line.Style, line.EntityType, line.LaneOrder, line.StackIndex, line.SortOrder),
            ScenePolygon polygon => new ScenePolygon(
                polygon.PrimitiveId, polygon.OwnerId, polygon.ZLayer,
                [.. polygon.Points.Select(point => new PointD(point.X + dx, point.Y + dy))],
                polygon.Style, polygon.EntityType, polygon.LaneOrder, polygon.StackIndex, polygon.SortOrder),
            SceneText text => new SceneText(
                text.PrimitiveId, text.OwnerId, text.ZLayer, text.Text, Shift(text.TextBounds, dx, dy), text.Style, text.Alignment,
                text.EntityType, text.LaneOrder, text.StackIndex, text.SortOrder),
            _ => primitive,
        };

    private static RectD Shift(RectD bounds, double dx, double dy) =>
        new(bounds.X + dx, bounds.Y + dy, bounds.Width, bounds.Height);

    private static GanttScene Translate(GanttScene scene, double dx, double dy)
    {
        List<ScenePrimitive> primitives = [.. scene.Primitives.Select(primitive => Shift(primitive, dx, dy))];
        SceneCreationOutcome outcome = GanttScene.TryCreate(
            Shift(scene.ChartBounds, dx, dy),
            Shift(scene.PlotBounds, dx, dy),
            primitives,
            scene.Warnings);
        Assert.True(outcome.Succeeded, "The translated scene was refused: " + outcome.Refusal);
        return outcome.Scene!;
    }


    [Fact]
    public void A_degenerate_plot_range_is_refused()
    {
        // A finish before the start cannot produce a monotonic scale.
        Assert.Equal(
            SceneBuilderRefusal.InvalidPlotRange,
            SceneBuilder.TryBuild(Request(Event(1)) with { PlotFinish = new DateOnly(2023, 12, 1) }).Refusal);
    }

    [Fact]
    public void Null_lane_metrics_are_refused()
    {
        Assert.Equal(
            SceneBuilderRefusal.InvalidLayoutSettings,
            SceneBuilder.TryBuild(Request(Event(1)) with { LaneMetrics = null }).Refusal);
    }

    [Fact]
    public void Null_frame_theme_is_refused()
    {
        Assert.Equal(
            SceneBuilderRefusal.InvalidLayoutSettings,
            SceneBuilder.TryBuild(Request(Event(1)) with { FrameTheme = null }).Refusal);
    }

    [Fact]
    public void Anchoring_without_a_measured_grid_is_refused_as_a_missing_grid()
    {
        // ADR-0034 D1: a live composition anchors every lane to the worksheet row it
        // renders on. The measured grid is required for the frame regardless, so a
        // request that asks for anchoring and supplies no grid is refused by the
        // MISSING-GRID rule before the anchor-specific one can run - observed here
        // rather than assumed, because the anchor branch is unreachable in that case
        // and its guard is therefore a redundant second check.
        Assert.Equal(
            SceneBuilderRefusal.NullPanelGrid,
            SceneBuilder.TryBuild(Request(Event(1)) with { AnchorLanesToRows = true, Grid = null }).Refusal);
    }


    [Fact]
    public void Custom_activity_resolves_via_builtin_preset_when_style_is_blank()
    {
        // Custom Activity now carries a code-owned DefaultStyleKey and matching
        // built-in preset, so a blank style key resolves through the preset
        // instead of refusing with UnresolvableStyle.
        var result = SceneBuilder.TryBuild(
            Request(Event(1, GanttEntityType.CustomActivity, styleKey: null)));
        Assert.Null(result.Refusal);
    }

    [Fact]
    public void Custom_activity_with_a_deleted_style_renders_a_visible_bar()
    {
        // R5.6a: the user deleted the custom style this row was using. The
        // scene must still produce a RENDERABLE shape -- the earlier preset
        // carried null metrics, which resolved to a zero-height bar that drew
        // nothing and could be refused mid-refresh. The height must come from
        // the code-owned preset's ActivityHeightPt token.
        var result = SceneBuilder.TryBuild(
            Request(Event(1, GanttEntityType.CustomActivity, styleKey: "DeletedCustomStyle")));

        Assert.Null(result.Refusal);
        SceneRect bar = Assert.Single(
            result.Result!.Scene.Primitives.OfType<SceneRect>(),
            candidate => candidate.Style?.StyleKey == "CustomActivity");
        Assert.True(bar.Bounds.Height > 0, "The healed bar must have a real height.");
        Assert.NotNull(bar.Style!.FillColour);
    }

    [Fact]
    public void A_hidden_only_event_list_is_refused_because_nothing_can_render()
    {
        Assert.Equal(
            SceneBuilderRefusal.EmptyEvents,
            SceneBuilder.TryBuild(Request(Event(1, visible: false))).Refusal);
    }

    [Fact]
    public void A_delineator_only_scene_is_not_empty_because_a_delineator_renders()
    {
        // §24 makes a Delineator a full-height plot line that consumes no lane. It is
        // therefore absent from the lane participants, and treating "no lane-bound
        // event" as "empty scene" refused a chart that has a line to draw.
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(Event(1, GanttEntityType.Delineator, styleKey: null, start: new DateOnly(2024, 1, 8), finish: null)));

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        SceneLine line = Assert.Single(
            outcome.Result!.Scene.Primitives.OfType<SceneLine>(),
            candidate => candidate.ZLayer == ZLayer.Delineator);
        Assert.Equal(_plotBounds.Top - TopOverlapPt, line.From.Y);
        Assert.Equal(_plotBounds.Bottom + AnchorRowPt + (MajorBoundaryPt / 2), line.To.Y);
    }

    /// <summary>
    /// The delineator's top lift is INDEPENDENT of the anchor row, and both ends are
    /// asserted together (ADR-0037 D1 / ADR-0038 D2).
    /// </summary>
    /// <remarks>
    /// <para>
    /// This is the test for the asymmetry, which is the finding most likely to be
    /// re-broken by a well-meaning cleanup. The two ends work for DIFFERENT reasons
    /// and are therefore configured by DIFFERENT tokens: the top reaches into an
    /// existing header row and needs no reservation, while the bottom needs the
    /// reserved anchor row because only a reserved row can create the cell anchor
    /// below the insert point.
    /// </para>
    /// <para>
    /// <b>The zero-anchor-row case is the load-bearing half.</b> It sets the anchor row
    /// to zero -- removing the bottom extension entirely -- and asserts the top is
    /// STILL lifted. A "symmetrisation" that tied the top to the anchor row, or a
    /// builder that simply extended the plot box at both ends, would leave the
    /// delineator sliding again the moment the anchor row is configured away, which is
    /// the opposite of what that token is for.
    /// </para>
    /// <para>
    /// The label corners are asserted NOT to move with the line: §22/§24 place them
    /// against <c>PlotBounds</c>, so widening the plot box to carry the overhang would
    /// drag every corner label with it.
    /// </para>
    /// </remarks>
    [Fact]
    public void The_delineator_lifts_into_the_header_independently_of_the_anchor_row()
    {
        GanttEvent only = Event(
            1,
            GanttEntityType.Delineator,
            new DateOnly(2024, 1, 8),
            null,
            styleKey: null);

        // No anchor row: the bottom extension is off entirely. The
        // label style is supplied because the label-corner assertion
        // below reads the delineator label, and the label is gated on
        // the resolved label style exactly as every other
        // description-label pass is (the R5.14 tests do the same).
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(only) with { ChartAnchorRowHeightPt = 0, LabelStyle = new SceneStyle("DefaultText") });
        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);

        SceneLine line = Assert.Single(
            outcome.Result!.Scene.Primitives.OfType<SceneLine>(),
            candidate => candidate.PrimitiveId.EndsWith(":delineator", StringComparison.Ordinal));

        // The TOP is lifted even with no anchor row -- this is the assertion that
        // fails if the two ends are ever coupled.
        Assert.Equal(_plotBounds.Y - TopOverlapPt, line.From.Y, precision: 9);

        // ...and the bottom is back on the plot's own edge, because the anchor row
        // that would have carried it past is not there.
        Assert.Equal(_plotBounds.Bottom, line.To.Y, precision: 9);

        // The closing line is not emitted either, so the two switch off as a package.
        Assert.DoesNotContain(
            outcome.Result.Scene.Primitives.OfType<SceneLine>(),
            candidate => string.Equals(candidate.PrimitiveId, "chart:plot-closing", StringComparison.Ordinal));

        // The label corner stays against PlotBounds: a lifted TOP must not drag it up.
        SceneText label = Assert.Single(
            outcome.Result.Scene.Primitives.OfType<SceneText>(),
            candidate => candidate.PrimitiveId.EndsWith(":delineator-label", StringComparison.Ordinal));
        Assert.Equal(_plotBounds.Y, label.TextBounds.Y, precision: 9);
    }


    [Fact]
    public void A_delineator_style_the_registry_supplies_is_preferred_over_the_catalogue_fallback()
    {
        // P1-4: the delineator fallback used to restate the stroke colour as a literal,
        // making the token table and SceneBuilder two sources of truth. Both paths now
        // read the catalogue, so a registry that supplies its own style wins and the
        // fallback agrees with it rather than overriding it.
        GanttStyleDefinition registryDelineator = new(
            "DefaultDelineator",
            new HashSet<GanttLabelPosition> { GanttLabelPosition.Auto, GanttLabelPosition.None },
            EntityColourCapability.Stroke,
            GanttLabelPosition.Auto,
            null,
            "#FF00FF",
            "#000000",
            GanttHatchPattern.None,
            0,
            0,
            0.5,
            0,
            8);
        GanttStyleRegistry registryWithDelineator = new(SharedStyles.Append(registryDelineator));

        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(Event(1, GanttEntityType.Delineator, styleKey: null, start: new DateOnly(2024, 1, 8), finish: null))
                with { Registry = registryWithDelineator });

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        SceneLine line = Assert.Single(
            outcome.Result!.Scene.Primitives.OfType<SceneLine>(),
            candidate => candidate.ZLayer == ZLayer.Delineator);
        Assert.Equal(ColourHex.Parse("#FF00FF"), line.Style.StrokeColour);
    }

    [Fact]
    public void An_unresolvable_delineator_takes_the_catalogue_preset_not_a_restated_literal()
    {
        // The fallback path is proven reachable and proven to read the catalogue: the
        // expected colour is the DelineatorStroke token, never a value written into
        // this test, so a change to the token moves this assertion with it.
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(Event(1, GanttEntityType.Delineator, styleKey: null, start: new DateOnly(2024, 1, 8), finish: null)));

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        SceneLine line = Assert.Single(
            outcome.Result!.Scene.Primitives.OfType<SceneLine>(),
            candidate => candidate.ZLayer == ZLayer.Delineator);
        Assert.Equal(
            ColourHex.Parse(GanttCatalogues.GetPreset("DefaultDelineator").StrokeColour),
            line.Style.StrokeColour);
    }

    [Fact]
    public void A_hatched_style_with_no_stored_background_builds_a_white_pattern_background()
    {
        // ADR-0077: the pattern background is a style property. A hatch with
        // none falls back to white, and a solid fill carries no background at
        // all, so the renderers never have to guess.
        GanttStyleRegistry registry = new([HatchedStyle("Hatched", hatchBackground: null), Style("Solid", 8)]);

        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            RequestWith(
                registry,
                Event(1, GanttEntityType.CustomActivity, styleKey: "Hatched"),
                Event(2, GanttEntityType.CustomActivity, styleKey: "Solid")));

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        SceneRect hatchedBar = Assert.Single(
            outcome.Result!.Scene.Primitives.OfType<SceneRect>(),
            rect => rect.Style.HatchPattern == GanttHatchPattern.ForwardDiagonal);
        Assert.Equal(ColourHex.Parse("#FFFFFF"), hatchedBar.Style.HatchBackgroundColour);

        SceneRect solidBar = Assert.Single(
            outcome.Result.Scene.Primitives.OfType<SceneRect>(),
            rect => rect.Style.HatchPattern == GanttHatchPattern.None && rect.Style.FillColour is not null);
        Assert.Null(solidBar.Style.HatchBackgroundColour);
    }

    [Fact]
    public void A_hatched_style_with_a_stored_background_keeps_that_colour()
    {
        // The fallback must not overwrite a background the workbook stores.
        GanttStyleRegistry registry = new([HatchedStyle("Hatched", "#123456")]);

        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            RequestWith(registry, Event(1, GanttEntityType.CustomActivity, styleKey: "Hatched")));

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        SceneRect bar = Assert.Single(
            outcome.Result!.Scene.Primitives.OfType<SceneRect>(),
            rect => rect.Style.HatchPattern == GanttHatchPattern.ForwardDiagonal);
        Assert.Equal(ColourHex.Parse("#123456"), bar.Style.HatchBackgroundColour);
    }

    [Fact]
    public void Several_delineators_only_scene_builds_one_line_per_resolved_style()
    {
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(
                Event(1, GanttEntityType.Delineator, styleKey: null, start: new DateOnly(2024, 1, 8), finish: null),
                Event(2, GanttEntityType.Delineator, styleKey: null, start: new DateOnly(2024, 1, 20), finish: null)));

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        // Two different dates are two groups, so two lines; neither consumed a lane.
        Assert.Equal(2, outcome.Result!.Scene.Primitives.OfType<SceneLine>()
            .Count(candidate => candidate.ZLayer == ZLayer.Delineator));
    }

    [Fact]
    public void A_splitter_and_spacer_only_scene_builds_the_splitter_band_and_no_spacer_primitive()
    {
        // This test previously asserted EmptyEvents, which encoded the defect as
        // contractual: both rows were dropped before lane layout, so §10/§11 lane
        // geometry was unreachable and a Splitter never rendered. The result is now
        // defined explicitly — a Splitter emits a band, a Spacer emits nothing.
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(
            Request(
                Event(1, GanttEntityType.Splitter, styleKey: null),
                Event(2, GanttEntityType.Spacer, styleKey: null)));

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        // §10: the band, and nothing else (owner ruling 2026-11-27 — no border rules).
        ScenePrimitive band = Assert.Single(
            outcome.Result!.Scene.Primitives,
            candidate => candidate.PrimitiveId.Contains(SplitterBuilder.BandRole, StringComparison.Ordinal));
        _ = Assert.IsType<SceneRect>(band);
        Assert.DoesNotContain(
            outcome.Result.Scene.Primitives,
            candidate => candidate.PrimitiveId.EndsWith(":splitter-band:top", StringComparison.Ordinal)
                || candidate.PrimitiveId.EndsWith(":splitter-band:bottom", StringComparison.Ordinal));
        // §11: "no foreground fill, border, or label" — a Spacer owns no primitive.
        Assert.DoesNotContain(
            outcome.Result.Scene.Primitives,
            candidate => candidate.PrimitiveId.Contains(":spacer", StringComparison.Ordinal));
    }

    [Fact]
    public void A_splitter_between_two_activities_displaces_the_second_by_exactly_the_splitter_height()
    {
        GanttEvent first = Event(1, GanttEntityType.AsPlannedActivity, styleKey: "AsPlannedActivity");
        GanttEvent splitter = Event(2, GanttEntityType.Splitter, styleKey: null);
        GanttEvent second = Event(3, GanttEntityType.AsPlannedActivity, styleKey: "AsPlannedActivity");

        SceneBuildOutcome outcome = SceneBuilder.TryBuild(Request(first, splitter, second));

        Assert.True(outcome.Succeeded, "Scene build refused: " + outcome.Refusal);
        double firstTop = BarTop(outcome, first);
        double secondTop = BarTop(outcome, second);

        // The lone activity lane is LaneHeightPt tall and the splitter is
        // SplitterHeightPt, so the second bar sits exactly one splitter height lower.
        Assert.Equal(_laneMetrics.LaneHeightPt + _laneMetrics.SplitterHeightPt, secondTop - firstTop);
    }

}
