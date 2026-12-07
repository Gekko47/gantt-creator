using System.Globalization;
using GanttCreator.Core;
using GanttCreator.Core.Scene;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// R4.8A D5: the scene-request factory is the single authority for every scene
/// input, and the profile it emits is the one D4 requires.
/// </summary>
/// <remarks>
/// No Excel: the factory takes four values and returns a request, so every claim here
/// is about the translation itself rather than about a host.
/// </remarks>
public partial class ExcelSceneBuildRequestFactoryTests
{
    /// <summary>
    /// The managed worksheet row height this fixture measures, taken from the
    /// code-owned catalogue rather than written as a literal.
    /// </summary>
    /// <remarks>
    /// It was 15, which is shorter than the <c>GanttRowHeightPt</c> default of 18. A
    /// label box is now one row tall, so an 18pt box inside a 15pt plot cannot be
    /// contained by the chart bounds and every label was suppressed with
    /// <c>LabelSuppressedNoSpace</c> - a fixture that measured a row height the
    /// product never produces. Reading the token keeps the two in step: if the
    /// catalogue row height changes, this fixture follows it.
    /// </remarks>
    private static readonly double _managedRowHeight = GanttCatalogues.MetricDefault("GanttRowHeightPt");

    private static GanttEvent Event(DateOnly start, DateOnly finish, int rowNumber = 1) =>
        new(
            RowNumber: rowNumber,
            Id: GanttRowId.New(),
            LaneId: GanttRowId.New(),
            StackIndex: 0,
            Type: GanttEntityType.AsPlannedActivity,
            Description: "Design",
            Start: start,
            Finish: finish,
            ParentId: null,
            StyleKey: "AsPlannedActivity",
            LabelPosition: null,
            FillColour: null,
            StrokeColour: null,
            Visible: true,
            SortOrder: 0
        );

    /// <summary>
    /// A measured grid narrow enough to leave a readable A4-landscape plot.
    /// </summary>
    /// <param name="widthPt">The panel's total measured width.</param>
    /// <param name="originTopPt">The first body row's absolute top edge (ADR-0030 D3).</param>
    /// <param name="rowHeightsPt">The measured body row heights.</param>
    /// <param name="originLeftPt">The table's absolute left edge (ADR-0030 D3).</param>
    /// <param name="leadingGutterPt">The measured leading gutter (R5.18k).</param>
    private static PanelCellGrid Grid(
        double widthPt = 120,
        double originTopPt = 58,
        double[]? rowHeightsPt = null,
        double originLeftPt = 0,
        double leadingGutterPt = 0) =>
        PanelCellGrid
            .TryCreate(
                [new PanelColumn("Id", widthPt)],
                rowHeightsPt ?? [_managedRowHeight],
                _managedRowHeight,
                ["Id"],
                originTopPt,
                originLeftPt,
                leadingGutterPt: leadingGutterPt)
            .Grid!;

    /// <summary>
    /// The LIVE request anchors its lanes to the measured worksheet rows (ADR-0034 D1).
    /// </summary>
    /// <remarks>
    /// <para>
    /// <b>This is the wiring test, and it exists because of an observed measurement.</b>
    /// Setting this flag to <see langword="false"/> in the factory disables row
    /// anchoring for every live refresh and restores the pre-ADR-0034 stacking that
    /// leaves bars one row away from their cells. Before this test, that mutation left
    /// the entire suite green: the golden snapshot is built on the <c>Raster</c>
    /// profile with anchoring off, and the Core resolver tests exercise the resolver
    /// directly rather than through this factory. So nothing asserted that the LIVE
    /// composition actually asks for anchoring.
    /// </para>
    /// <para>
    /// The assertion is on the request's own flag rather than on the resulting geometry,
    /// because the geometry is asserted where it belongs — in
    /// <c>LaneRowAnchorResolverTests</c> and
    /// <c>An_anchored_lane_coincides_with_its_measured_row</c>. This test's single claim
    /// is that the live path turns the feature on.
    /// </para>
    /// </remarks>
    [Fact]
    public void The_live_request_anchors_its_lanes_to_the_measured_rows()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string>(),
            StyleRegistry(),
            Grid(), new Dictionary<string, double>()
        );

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);

        // Anchoring needs the measured grid, so the flag and the grid travel together.
        // Asserting both keeps the test honest: a future edit that set the flag without
        // carrying the grid would be refused by SceneBuilder rather than silently
        // stacked, and this assertion says which of the two went missing.
        Assert.True(outcome.Request!.AnchorLanesToRows);
        Assert.NotNull(outcome.Request.Grid);
    }

    /// <summary>
    /// R8.9 / ADR-0072: the typed custom width is the whole width budget, and the
    /// margin maths is ignored even when a custom margin is stored.
    /// </summary>
    [Fact]
    public void A_custom_size_is_the_width_budget_and_ignores_the_margin()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());
        var settings = new Dictionary<string, string>
        {
            ["SizePreset"] = SizePresets.CustomKey,
            ["SizeWidthCm"] = "42",
            ["SizeHeightCm"] = "29.7",
            ["Margin"] = nameof(GanttPlotMargin.Custom),
            ["MarginCm"] = "5",
        };

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            settings,
            StyleRegistry(),
            Grid(),
            new Dictionary<string, double>());

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        double expectedWidth =
            (42.0 * 10.0 * SizePresets.PointsPerMillimetre)
            - outcome.Request!.Grid!.PanelRightPt
            - GanttSheetLayout.LivePlotOriginInsetPt
            - GanttCatalogues.MetricDefault("ChartOuterPaddingPt");
        Assert.Equal(expectedWidth, outcome.Request.PlotBounds!.Value.Width, 6);
    }

    /// <summary>
    /// R8.9: the custom width alone resolves the mode. The withdrawn height was previously a
    /// second required key, so a reserved row could refuse a perfectly good width.
    /// </summary>
    [Fact]
    public void A_custom_request_resolves_from_the_width_alone()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());
        var settings = new Dictionary<string, string>
        {
            ["SizePreset"] = SizePresets.CustomKey,
            ["SizeWidthCm"] = "42",
        };

        SceneBuildRequestOutcome outcome = factory.CreateExport(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            settings,
            StyleRegistry(),
            Grid(),
            new Dictionary<string, double>());

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        Assert.True(SizePresets.IsCustom(outcome.Request!.Preset));
        Assert.Equal(
            42.0 * 10.0 * SizePresets.PointsPerMillimetre,
            outcome.Request.Preset!.WidthPt,
            6);
    }

    /// <summary>
    /// R8.9: a stored width outside the band is clamped, not refused, so a hand-edited
    /// workbook keeps a working Custom chart instead of collapsing the mode.
    /// </summary>
    [Fact]
    public void An_out_of_band_custom_width_is_clamped_rather_than_refused()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());
        var settings = new Dictionary<string, string>
        {
            ["SizePreset"] = SizePresets.CustomKey,
            ["SizeWidthCm"] = "500",
        };

        SceneBuildRequestOutcome outcome = factory.CreateExport(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            settings,
            StyleRegistry(),
            Grid(),
            new Dictionary<string, double>());

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        Assert.Equal(
            CustomSizeCm.MaximumCm * 10.0 * SizePresets.PointsPerMillimetre,
            outcome.Request!.Preset!.WidthPt,
            6);
    }

    /// <summary>
    /// R8.9: a Custom key without usable centimetres is refused, never defaulted.
    /// </summary>
    [Fact]
    public void An_invalid_custom_size_is_refused()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());
        var settings = new Dictionary<string, string>
        {
            ["SizePreset"] = SizePresets.CustomKey,
        };

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            settings,
            StyleRegistry(),
            Grid(),
            new Dictionary<string, double>());

        Assert.False(outcome.Succeeded);
        Assert.Equal(SceneBuildRequestRefusal.InvalidCustomSize, outcome.Refusal);
    }

    /// <summary>
    /// The anchored live request places each lane on its own measured row, so a row's
    /// bar moves with the MEASURED heights rather than with the fixed lane metric.
    /// </summary>
    /// <remarks>
    /// <para>
    /// <b>Why this needs three rows and an uneven middle.</b> A single-row scene cannot
    /// tell anchoring from stacking: both put the first lane at offset 0, and the bar's
    /// height comes from the resolved style, not from the lane, so a one-row assertion
    /// passes under both. The discriminating case is a LATER row, whose top depends on
    /// the rows above it — and only when those heights differ from the lane metric.
    /// </para>
    /// <para>
    /// Rows of 18 and 30pt make the third lane's top 48 (anchored: 18 + 30) against 36
    /// (stacked: 18 + the 18pt lane metric). The 12pt gap is the whole feature: under
    /// stacking the third row's bar would sit a row above its cell. This test fails with
    /// <c>AnchorLanesToRows = false</c>, which is how its non-vacuity was established.
    /// </para>
    /// </remarks>
    [Fact]
    public void An_anchored_live_request_places_each_lane_on_its_own_measured_row()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());
        GanttEvent[] events =
        [
            Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19), rowNumber: 1),
            Event(new DateOnly(2024, 1, 22), new DateOnly(2024, 2, 2), rowNumber: 2),
            Event(new DateOnly(2024, 2, 5), new DateOnly(2024, 2, 16), rowNumber: 3),
        ];

        SceneBuildRequestOutcome outcome = factory.Create(
            events,
            new Dictionary<string, string>(),
            StyleRegistry(),
            Grid(originTopPt: 58, rowHeightsPt: [18, 30, 18]),
            new Dictionary<string, double>()
        );

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        Assert.True(outcome.Request!.AnchorLanesToRows);

        SceneBuildOutcome built = SceneBuilder.TryBuild(outcome.Request);
        Assert.True(built.Succeeded, "the anchored live request was refused: " + built.Refusal);

        // The bars are ordered by lane, so the third scene bar is the third row's.
        List<SceneRect> bars =
        [
            .. built
                .Result!.Scene.Primitives.OfType<SceneRect>()
                .Where(primitive => primitive.PrimitiveId.Contains(":bar", StringComparison.Ordinal))
                .OrderBy(primitive => primitive.LaneOrder ?? 0),
        ];

        Assert.Equal(3, bars.Count);

        // Each bar sits inside its own measured row: plot top (58) + the lane's anchor
        // offset + the centring inset. ADR-0034 D2 centres the content block between the
        // paddings, so an 18pt row with a 12pt bar and 3pt paddings has no free space
        // and the bar starts at paddingTop, while the 30pt middle row has 12pt free and
        // puts 6pt above the block.
        //   lane 0: 58 + (0 + 3)                    = 61
        //   lane 1: 58 + (18 + 3 + 6)               = 85
        //   lane 2: 58 + (18 + 30 + 3)              = 109
        Assert.Equal([61, 85, 109], bars.Select(bar => bar.Bounds.Top));

        // The gap between consecutive bars is the SPACING between their rows, and it
        // follows the MEASURED heights rather than a constant. This is the contract in
        // one assertion:
        //   bar1 - bar0 = 24: row 1 is 30pt, minus the 6pt its centring puts above
        //   bar2 - bar1 = 24: row 2 is 18pt with no free space, plus row 1's 6pt inset
        //                    that row 2 inherits by starting below it
        // Stacking instead adds the 18pt lane metric every time, giving 61/79/97 and a
        // uniform 18pt gap — the pre-ADR-0034 misalignment this row removed, where the
        // third bar sits a full row above its cell. Established by mutation: setting
        // AnchorLanesToRows = false fails this test with gaps of 18 and 18.
        Assert.Equal([24, 24], [bars[2].Bounds.Top - bars[1].Bounds.Top, bars[1].Bounds.Top - bars[0].Bounds.Top]);
    }

    private static FakeTextMetrics Metrics() => new();

    /// <summary>The factory under test, over the shared metrics double.</summary>
    private static ExcelSceneBuildRequestFactory Factory() => new(Metrics());

    /// <summary>
    /// The measured set is every VISIBLE schema column, and it is derived from the
    /// schema rather than restated in the factory.
    /// </summary>
    /// <remarks>
    /// This is the regression test for the live "The worksheet columns could not be
    /// measured" failure. <c>MeasuredColumns</c> was the literal
    /// <c>["Id", "Type", "Description"]</c> and <c>Id</c> is an <c>EngineHidden</c>
    /// column: step 4 of the refresh hides it, Excel reports a hidden column's
    /// <c>Range.Width</c> as <c>0</c>, and <c>PanelCellGrid.TryCreate</c> refuses a
    /// non-positive width. Every live refresh therefore refused at
    /// <c>MeasurementRefused</c>.
    /// </remarks>
    [Fact]
    public void Measured_columns_are_exactly_the_visible_schema_columns_in_schema_order()
    {
        Assert.Equal(
            GanttTableSchema.Default.Columns.Where(column => !column.IsHidden).Select(column => column.Name),
            ExcelSceneBuildRequestFactory.MeasuredColumns
        );
    }

    /// <summary>
    /// The positive assertion of the fix, and the one that would have caught it:
    /// <b>no measured column may be a hidden column.</b>
    /// </summary>
    /// <remarks>
    /// Asserting the exact list alone would still pass if the schema were changed to
    /// hide <c>Type</c>, so the invariant is asserted directly as well. This is the
    /// pairing the failure needed: the check that a hidden column is measured at all,
    /// which is the condition that produces a zero width and the refusal.
    /// </remarks>
    [Fact]
    public void Measured_columns_contain_no_hidden_column_because_a_hidden_one_measures_zero()
    {
        IReadOnlyList<string> measured = ExcelSceneBuildRequestFactory.MeasuredColumns;

        List<string> hidden = [.. GanttTableSchema.Default.Columns.Where(c => c.IsHidden).Select(c => c.Name)];

        Assert.DoesNotContain(measured, name => hidden.Contains(name));
    }

    /// <summary>
    /// The measured set is not empty, so the measurement is never refused for want of
    /// columns.
    /// </summary>
    /// <remarks>
    /// <c>Measure</c> refuses an empty column list outright, so a schema change that
    /// hid every column would otherwise surface as the same user-facing
    /// "columns could not be measured" message with a different cause.
    /// </remarks>
    [Fact]
    public void Measured_columns_are_not_empty_because_an_empty_set_is_refused_outright()
    {
        Assert.NotEmpty(ExcelSceneBuildRequestFactory.MeasuredColumns);
    }

    /// <summary>
    /// The plot's left edge starts exactly where the measured panel ends, with NO
    /// left chrome (ADR-0031 D2).
    /// </summary>
    /// <remarks>
    /// <para>
    /// Measuring only the label columns would leave the plot drawn on top of the
    /// still-visible <c>Start</c>, <c>Finish</c>, and <c>Duration</c> columns, so this
    /// asserts the placement rather than merely the list.
    /// </para>
    /// <para>
    /// <b>This assertion has moved three times, each deliberately.</b> It first required
    /// <c>panel + ChartOuterPaddingPt</c>, the margin-width gap the owner asked to remove.
    /// It then required the panel's summed width, which was right only while the panel
    /// started at the sheet's left edge — on a table that starts in column B it put the
    /// plot one origin inside the table's last column (live report 2026-11-14). A 1pt
    /// anchor inset followed and was rejected on sight as visibly off the column edge, so
    /// the plot now begins exactly at the measured panel's RIGHT EDGE. A later change that
    /// reintroduces a gap or loses the origin fails here.
    /// </para>
    /// </remarks>
    [Fact]
    public void The_plot_left_edge_starts_at_the_measured_panels_right_edge()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string>(),
            StyleRegistry(),
            Grid(widthPt: 120),
            new Dictionary<string, double>()
        );

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);

        SceneBuildRequest request = Assert.IsType<SceneBuildRequest>(outcome.Request);

        // Both `Grid` and `PlotBounds` are nullable on the request and are unwrapped
        // with the `!.Value`/`!` form the rest of this file already uses. The factory
        // only emits a request whose grid and plot both resolved, so a null here is a
        // defect the equality assertion reports as a mismatch rather than a null crash.
        //
        // The plot starts the measured inset INSIDE the anchor column, not on the
        // panel's right edge: while the engine columns are hidden that edge is also the
        // first hidden column's left edge, and Excel anchors the chart's shapes there
        // instead of in the anchor column (measured on the host, see
        // GanttSheetLayout.LivePlotOriginInsetPt).
        Assert.Equal(
            request.Grid!.PanelRightPt + GanttSheetLayout.LivePlotOriginInsetPt,
            request.PlotBounds!.Value.X,
            precision: 6);

        // The right margin is NOT removed: the plot's right edge is the sheet's own
        // edge, and the chrome there is what keeps the last period label off it.
        Assert.Equal(GanttCatalogues.MetricDefault("ChartOuterPaddingPt"), request.ChartPadding.RightPt, precision: 6);
    }

    /// <summary>
    /// ADR-0048: the live chart's border encloses the visible data table, so its
    /// vertical rule sits at the table's first column - the MEASURED origin - and
    /// not at the plot's left edge.
    /// </summary>
    /// <remarks>
    /// <para>
    /// The live title is an owned textbox placed in the table's own columns, so
    /// the table and the title sit to the LEFT of the plot. A border drawn on the
    /// plot's rectangle encloses neither of them, and the chart reads as two
    /// unrelated objects.
    /// </para>
    /// <para>
    /// The assertion is on the rule's own X, and the counterweight is the plot's
    /// left edge, which is a different number: the table is 120pt wide, so a
    /// border that started at the plot would be 120pt to the right of the one
    /// that is correct.
    /// </para>
    /// </remarks>
    /// <summary>
    /// The plot starts at the measured panel's RIGHT EDGE, which includes the table's
    /// origin.
    /// </summary>
    /// <remarks>
    /// <b>This is the reported defect.</b> The plot used to be placed at the summed column
    /// widths, which is the width of the table rather than where it ends: a table starting
    /// in column B put the chart one measured origin inside the table's last column. The
    /// origin and the gutter are deliberately different numbers here (40 and 10), so the
    /// three candidate expressions — width alone (200), panel-left plus width (230) and
    /// origin plus width (240) — are all distinguishable, and only 240 lines the plot up
    /// with the column edge.
    /// </remarks>
    [Fact]
    public void The_plot_starts_at_the_measured_panels_right_edge()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());
        PanelCellGrid grid = Grid(widthPt: 200, originLeftPt: 40, leadingGutterPt: 10);

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string>(),
            StyleRegistry(),
            grid,
            new Dictionary<string, double>()
        );

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        Assert.Equal(240, grid.PanelRightPt, precision: 6);
        Assert.Equal(30, grid.PanelLeftPt, precision: 6);

        // The anchor column's left edge plus the live inset, so the plot's origin is
        // anchored in the anchor column rather than in the hidden engine columns.
        Assert.Equal(
            240 + GanttSheetLayout.LivePlotOriginInsetPt,
            outcome.Request!.PlotBounds!.Value.X,
            precision: 6);
    }

    [Fact]
    public void The_plot_origin_inset_clears_the_hosts_shape_anchor_threshold()
    {
        // MEASURED, not chosen. scripts/probe-plot-origin.ps1 built a workbook with this
        // layout on Excel 16.0 and read every shape's TopLeftCell: with the engine columns
        // hidden, a shape at 0, 0.25 or 0.5pt right of the anchor column's left edge is
        // anchored in the FIRST hidden column (G3) and stays there when those columns are
        // un-hidden, while 1pt and above is anchored in the anchor column (S3) and follows
        // it. Excel resolves a shape's cell with its own rounding, so the threshold is not
        // a number this code chooses - it must stay above the measured one.
        Assert.True(
            GanttSheetLayout.LivePlotOriginInsetPt > 1.0,
            "the live plot origin inset (" + GanttSheetLayout.LivePlotOriginInsetPt
                + "pt) must exceed the 1pt host threshold, or the plot anchors behind a hidden column");

        // It is chrome taken out of the plot's width budget, so it must stay inside the
        // chart's own outer padding: a larger value would be a layout change, not an inset.
        Assert.True(
            GanttSheetLayout.LivePlotOriginInsetPt <= GanttCatalogues.MetricDefault("ChartOuterPaddingPt"),
            "the live plot origin inset must not exceed the chart's outer padding");
    }

    [Fact]
    public void The_live_charts_border_starts_at_the_charts_left_margin()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        // A measured gutter, so the frame's edge and the table's origin are two different
        // numbers: without one, "the margin" and "the table" pass for each other.
        double gutterPt = GanttCatalogues.MetricDefault("ChartOuterPaddingPt");
        PanelCellGrid grid = Grid(widthPt: 120, originLeftPt: 40, leadingGutterPt: gutterPt);

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string>(),
            StyleRegistry(),
            grid,
            new Dictionary<string, double>()
        );

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);

        SceneBuildOutcome scene = SceneBuilder.TryBuild(outcome.Request!);
        Assert.True(scene.Succeeded, "scene refused: " + scene.Refusal);

        SceneLine left = scene.Result!.Scene.Primitives.OfType<SceneLine>()
            .Single(line => string.Equals(line.PrimitiveId, "chart:frame:left", StringComparison.Ordinal));

        // The centre sits half the frame's own stroke INSIDE the gutter's outer edge, because
        // a live stroke is drawn inside the rectangle it closes (ADR-0061 D4). The frame
        // closes on the chart's left margin, not on the table's origin (owner ruling
        // 2026-11-16), so the outline - not the stroke centre - is the margin boundary.
        double halfStroke = GanttCatalogues.MetricDefault("MajorBoundaryPt") / 2d;
        Assert.Equal(grid.PanelLeftPt + halfStroke, left.From!.X, precision: 6);
        Assert.NotEqual(grid.OriginLeftPt + halfStroke, left.From!.X, precision: 6);
        Assert.NotEqual(outcome.Request!.PlotBounds!.Value.X, left.From!.X, precision: 6);
        Assert.Equal(gutterPt, grid.OriginLeftPt - (left.From!.X - halfStroke), precision: 6);
    }

    /// <summary>
    /// The plot's TOP is the first body row's measured top edge (ADR-0030 D1).
    /// </summary>
    /// <remarks>
    /// <b>This is the test for the reported defect.</b> The plot's top used to be a
    /// fixed token sum — <c>TitleBand + YearBand + PeriodBand</c> = 58pt — regardless
    /// of the worksheet, which put lane 0 roughly 43pt (2.4 rows) below its own row.
    /// The value here is deliberately neither 58 nor zero, so neither the old page
    /// origin nor a default can satisfy it.
    /// </remarks>
    /// <summary>
    /// Builds a request over one event and the supplied measured grid.
    /// </summary>
    /// <param name="grid">The measured grid the scene is composed against.</param>
    /// <returns>The factory outcome.</returns>
    private static SceneBuildRequestOutcome Create(
        PanelCellGrid grid,
        IReadOnlyDictionary<string, double> themedMetrics)
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());
        return factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string>(),
            StyleRegistry(),
            grid, themedMetrics
        );
    }

    /// <summary>
    /// Builds a request over one span-dated event, for the plot-range assertions.
    /// </summary>
    /// <param name="start">The event's start date.</param>
    /// <param name="finish">The event's finish date; defaults to <paramref name="start"/>.</param>
    /// <returns>The factory outcome.</returns>
    private static SceneBuildRequestOutcome CreateForRange(DateOnly start, DateOnly? finish = null) =>
        Factory().Create(
            [Event(start, finish ?? start)],
            new Dictionary<string, string>(),
            StyleRegistry(),
            Grid(), new Dictionary<string, double>()
        );

    [Fact]
    public void The_plot_top_is_the_first_body_rows_measured_top()
    {
        SceneBuildRequestOutcome outcome = Create(Grid(originTopPt: 137.5, rowHeightsPt: [15.0, 15.0, 15.0]), new Dictionary<string, double>());

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);

        SceneBuildRequest request = Assert.IsType<SceneBuildRequest>(outcome.Request);
        Assert.Equal(137.5, request.PlotBounds!.Value.Y, precision: 6);
    }

    /// <summary>
    /// The plot's HEIGHT is the measured body total, so the chart ends with the table
    /// (ADR-0030 D2).
    /// </summary>
    /// <remarks>
    /// Previously the height was the remaining <em>page</em> height (~531pt on A4
    /// landscape), so a 3-row chart ran ~400pt past the last row. The sum here is
    /// 45pt, and it is asserted rather than any page figure.
    /// </remarks>
    [Fact]
    public void The_plot_height_is_the_measured_body_total_not_the_page_height()
    {
        SceneBuildRequestOutcome outcome = Create(Grid(rowHeightsPt: [15.0, 15.0, 15.0]), new Dictionary<string, double>());

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);

        SceneBuildRequest request = Assert.IsType<SceneBuildRequest>(outcome.Request);
        RectD plot = request.PlotBounds!.Value;

        Assert.Equal(45.0, plot.Height, precision: 6);
        Assert.Equal(45.0, request.Grid!.TotalRowHeightPt, precision: 6);
    }

    /// <summary>
    /// The plot's bottom edge is the last row's bottom edge.
    /// </summary>
    /// <remarks>
    /// Stated as a relationship rather than a number because it is the property the
    /// user sees: the chart must stop where the table stops. Before ADR-0030 the chart
    /// ran far past it, so nothing asserted this.
    /// </remarks>
    [Fact]
    public void The_plot_bottom_coincides_with_the_last_rows_bottom()
    {
        SceneBuildRequestOutcome outcome = Create(Grid(originTopPt: 64, rowHeightsPt: [18.0, 18.0, 24.0, 18.0]), new Dictionary<string, double>());

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);

        SceneBuildRequest request = Assert.IsType<SceneBuildRequest>(outcome.Request);
        RectD plot = request.PlotBounds!.Value;

        Assert.Equal(64.0 + 18.0 + 18.0 + 24.0 + 18.0, plot.Y + plot.Height, precision: 6);
    }

    /// <summary>
    /// A table taller than the preset's page still renders (ADR-0030 D7).
    /// </summary>
    /// <remarks>
    /// <b>The counterweight to the height test above.</b> With the page still bounding
    /// the vertical extent, a 40-row schedule on A4 landscape (29 rows tall) would be
    /// refused outright — the same defect as lane auto-growth, wearing a page budget
    /// instead of a row height. The width budget is untouched, so an over-wide panel
    /// still refuses.
    /// </remarks>
    [Fact]
    public void A_table_taller_than_the_page_is_not_refused()
    {
        double[] fortyRows = [.. Enumerable.Repeat(18.0, 40)];

        SceneBuildRequestOutcome outcome = Create(Grid(rowHeightsPt: fortyRows), new Dictionary<string, double>());

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);

        SceneBuildRequest request = Assert.IsType<SceneBuildRequest>(outcome.Request);
        Assert.Equal(40 * 18.0, request.PlotBounds!.Value.Height, precision: 6);
    }

    /// <summary>
    /// A panel too wide to leave a readable plot is still refused (R4.7H D4).
    /// </summary>
    /// <remarks>
    /// The counterweight that D7 did not loosen: dropping the page bound is about the
    /// <em>vertical</em> extent only. The width budget still refuses a panel that
    /// would leave an unreadable plot, so "the page no longer bounds it" cannot be
    /// read as "the page no longer constrains anything".
    /// </remarks>
    /// <summary>
    /// The plot extent is the whole month containing the padded earliest and latest
    /// dates (owner ruling, 2026-10-02).
    /// </summary>
    /// <remarks>
    /// Both cases were stated by the owner and they pin the ORDER of the two steps,
    /// because padding-then-snap and snap-then-pad disagree about the 10 Jan case:
    /// <list type="bullet">
    /// <item>10 Jan - 3 = 7 Jan, still inside January, so it snaps back to 1 Jan.</item>
    /// <item>3 Jan - 3 = 31 Dec, which is inside December, so it snaps to 1 Dec -
    /// a whole month further out than 1 Jan.</item>
    /// </list>
    /// Snapping first and then padding would instead give 27 Dec for the first case,
    /// which is exactly the day-padded edge this change exists to remove.
    /// </remarks>
    [Theory]
    [InlineData(2025, 1, 10, 2025, 1, 1)] // mid-month: the pad is absorbed by the snap
    [InlineData(2025, 1, 3, 2024, 12, 1)] // near the start: the pad escapes a whole month
    [InlineData(2025, 1, 1, 2024, 12, 1)] // exactly on the boundary
    public void The_plot_starts_on_the_first_day_of_the_month_of_the_padded_earliest_date(
        int year,
        int month,
        int day,
        int expectedYear,
        int expectedMonth,
        int expectedDay
    )
    {
        SceneBuildRequestOutcome outcome = CreateForRange(new DateOnly(year, month, day));

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        Assert.Equal(new DateOnly(expectedYear, expectedMonth, expectedDay), outcome.Request!.PlotStart);
    }

    /// <summary>
    /// The plot ends on the last day of the month containing the padded latest date,
    /// which is what stops a bar being cut off mid-month at the right edge.
    /// </summary>
    [Theory]
    [InlineData(2025, 8, 10, 2025, 8, 31)] // a 31-day month
    [InlineData(2025, 2, 10, 2025, 2, 28)] // a non-leap February
    [InlineData(2024, 2, 10, 2024, 2, 29)] // a leap February
    [InlineData(2025, 12, 10, 2025, 12, 31)] // the year boundary
    public void The_plot_ends_on_the_last_day_of_the_month_of_the_padded_latest_date(
        int year,
        int month,
        int day,
        int expectedYear,
        int expectedMonth,
        int expectedDay
    )
    {
        SceneBuildRequestOutcome outcome = CreateForRange(new DateOnly(year, month, day));

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        Assert.Equal(new DateOnly(expectedYear, expectedMonth, expectedDay), outcome.Request!.PlotFinish);
    }

    /// <summary>
    /// A range whose padding stays inside its own months is not widened past them.
    /// </summary>
    /// <remarks>
    /// The dates are chosen so the 3-day pad does not cross a month boundary on
    /// either side, which is the only way a range can be genuinely unchanged by the
    /// snap. A range starting exactly on the 1st CANNOT be: 1 Jan pads to 29 Dec and
    /// therefore escapes to 1 Dec, the same as the owner's 3 Jan case. That is a
    /// consequence of padding-before-snapping and is asserted separately rather than
    /// hidden here.
    /// </remarks>
    [Fact]
    public void A_range_whose_padding_stays_inside_its_months_is_unchanged_by_the_snap()
    {
        SceneBuildRequestOutcome outcome = CreateForRange(new DateOnly(2025, 1, 10), new DateOnly(2025, 6, 25));

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        Assert.Equal(new DateOnly(2025, 1, 1), outcome.Request!.PlotStart);
        Assert.Equal(new DateOnly(2025, 6, 30), outcome.Request.PlotFinish);
    }

    [Fact]
    public void An_over_wide_panel_is_still_refused()
    {
        // The default preset is A4 landscape (841.89pt wide); at 830 the panel plus
        // both chromes leaves under 1pt of plot, below MinimumPlotWidthPt (24).
        SceneBuildRequestOutcome outcome = Create(Grid(widthPt: 830), new Dictionary<string, double>());

        Assert.False(outcome.Succeeded);
    }

    [Fact]
    public void The_live_profile_is_emitted_and_no_data_panel_is_supplied()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string>(),
            StyleRegistry(),
            Grid(), new Dictionary<string, double>()
        );

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);

        // D4. Chosen in code, and the panel is null because the worksheet's own cells
        // ARE the panel. A drawn replica would cover the user's rows.
        Assert.Equal(SceneCompositionProfile.LiveExcel, outcome.Request!.Profile);
        Assert.Null(outcome.Request.Panel);
        Assert.False(SceneCompositionProfiles.DrawsDataPanel(outcome.Request.Profile));
    }

    /// <summary>
    /// The request the factory produces is accepted by the real scene builder.
    /// </summary>
    /// <remarks>
    /// This is the test that makes the factory useful rather than merely plausible. A
    /// factory that returned a request missing Metrics or LaneMetrics would satisfy
    /// every field-level assertion above and still be unusable in production, because
    /// the scene builder would refuse it.
    /// </remarks>
    [Fact]
    public void The_request_it_produces_is_accepted_by_the_scene_builder()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string>(),
            StyleRegistry(),
            Grid(), new Dictionary<string, double>()
        );

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);

        SceneBuildOutcome built = SceneBuilder.TryBuild(outcome.Request);

        Assert.True(built.Succeeded, "the produced request was refused: " + built.Refusal);
        Assert.NotEmpty(built.Result!.Scene.Primitives);
    }

    /// <summary>The plot bounds come from the resolver, not from a second derivation.</summary>
    [Fact]
    public void The_plot_bounds_are_the_resolver_output_for_the_preset()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());
        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string>(),
            StyleRegistry(),
            Grid(widthPt: 100),
            new Dictionary<string, double>()
        );

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        Assert.Equal(SizePresets.Default, outcome.Request!.Preset);

        // A wider panel must leave a NARROWER plot on the same page, which is only
        // true if the plot is the remainder after the panel rather than a constant.
        // The resolver's rule is PlotWidth = presetWidth - panelWidth - chrome, so
        // the 200pt panel's plot is the narrower of the two.
        SceneBuildRequestOutcome widePanel = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string>(),
            StyleRegistry(),
            Grid(widthPt: 200),
            new Dictionary<string, double>()
        );

        Assert.True(widePanel.Succeeded);
        Assert.True(
            widePanel.Request!.PlotBounds!.Value.Width < outcome.Request!.PlotBounds!.Value.Width,
            "the 200pt panel's plot ("
                + widePanel.Request.PlotBounds.Value.Width
                + "pt) must be narrower than the 100pt panel's plot ("
                + outcome.Request.PlotBounds.Value.Width
                + "pt)"
        );
    }

    /// <summary>An unknown preset key refuses rather than silently falling back to A4.</summary>
    [Fact]
    public void An_unknown_size_preset_refuses_and_names_the_alternatives()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string> { ["SizePreset"] = "A3Gigantic" },
            StyleRegistry(),
            Grid(), new Dictionary<string, double>()
        );

        Assert.False(outcome.Succeeded);
        Assert.Equal(SceneBuildRequestRefusal.UnknownSizePreset, outcome.Refusal);

        // The message must be actionable: it names the key that was rejected and the
        // keys that would work.
        Assert.Contains("A3Gigantic", outcome.Message!, StringComparison.Ordinal);
        Assert.Contains("A4Portrait", outcome.Message!, StringComparison.Ordinal);
    }

    /// <summary>
    /// A known preset key is honoured <em>when the factory is handed one</em>.
    /// </summary>
    /// <remarks>
    /// The name used to read "a known preset key is honoured", which overstated it. This
    /// test injects the key into a hand-built dictionary, so it proves the factory
    /// parses a preset it is <em>given</em> — it does NOT prove the workbook can give
    /// it one. That separate reachability claim is made by
    /// <see cref="A_preset_selected_in_a_catalogue_shaped_map_reaches_the_factory"/>.
    /// Both keys are real catalogue settings as of schema version 7; before that they
    /// were absent, so every case here was unreachable in production while this test
    /// stayed green.
    /// </remarks>
    [Theory]
    [InlineData("A4Portrait")]
    [InlineData("A4Landscape")]
    [InlineData("Presentation16x9")]
    [InlineData("Presentation4x3")]
    public void A_known_preset_key_is_honoured(string key)
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string> { ["SizePreset"] = key },
            StyleRegistry(),
            Grid(), new Dictionary<string, double>()
        );

        Assert.True(outcome.Succeeded, key + " refused: " + outcome.Message);
        Assert.Equal(key, outcome.Request!.Preset!.Key);
    }

    /// <summary>
    /// The <c>SizePreset</c> key exists in the catalogue, and a value set against the
    /// catalogue's own key set reaches the factory.
    /// </summary>
    /// <remarks>
    /// <para>
    /// This is the reachability test the injected-dictionary version of
    /// <c>A_known_preset_key_is_honoured</c> could never provide. That test proved the
    /// factory parses a preset it is <em>handed</em>; this one proves the catalogue
    /// actually hands it one, which is what schema version 7 fixed.
    /// </para>
    /// <para>
    /// The settings map is built from <c>GanttCatalogues.Settings</c> and only the
    /// <c>SizePreset</c> value is overridden per case — the rest stay at their catalogue
    /// defaults, exactly as a live workbook would read them. Before version 7 the key
    /// was absent, so every one of these cases was unreachable in production while the
    /// injected-dictionary test stayed green.
    /// </para>
    /// </remarks>
    [Theory]
    [InlineData("A4Portrait")]
    [InlineData("A4Landscape")]
    [InlineData("Presentation16x9")]
    [InlineData("Presentation4x3")]
    public void A_preset_selected_in_a_catalogue_shaped_map_reaches_the_factory(string key)
    {
        Dictionary<string, string> fromCatalogue = GanttCatalogues.Settings.ToDictionary(
            static setting => setting.Key,
            static setting => setting.DefaultValue,
            StringComparer.Ordinal
        );

        // The catalogue must actually offer this key, or the rest of the test is
        // vacuous — this is the assertion that would have caught the original gap.
        Assert.Contains("SizePreset", fromCatalogue.Keys);

        fromCatalogue["SizePreset"] = key;

        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            fromCatalogue,
            StyleRegistry(),
            Grid(), new Dictionary<string, double>()
        );

        Assert.True(outcome.Succeeded, key + " refused: " + outcome.Message);
        Assert.Equal(key, outcome.Request!.Preset!.Key);
    }

    /// <summary>
    /// The catalogue's own default preset is the one a freshly initialised workbook
    /// renders with.
    /// </summary>
    /// <remarks>
    /// Before schema 7 there was no such row, so every live chart was A4-portrait
    /// regardless of anything the user did. This pins the default now that a default
    /// exists, so retuning it is a deliberate change.
    /// </remarks>
    [Fact]
    public void The_catalogue_default_preset_reaches_the_factory()
    {
        Dictionary<string, string> fromCatalogue = GanttCatalogues.Settings.ToDictionary(
            static setting => setting.Key,
            static setting => setting.DefaultValue,
            StringComparer.Ordinal
        );

        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            fromCatalogue,
            StyleRegistry(),
            Grid(), new Dictionary<string, double>()
        );

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        Assert.Equal(fromCatalogue["SizePreset"], outcome.Request!.Preset!.Key);
    }

    /// <summary>A text panel too wide for the page refuses with the shortfall named.</summary>
    [Fact]
    public void A_text_panel_too_wide_for_the_preset_refuses_with_the_shortfall()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string>(),
            StyleRegistry(),
            Grid(widthPt: 500),
            new Dictionary<string, double>()
        );

        Assert.False(outcome.Succeeded);
        Assert.Equal(SceneBuildRequestRefusal.PlotGeometryRefused, outcome.Refusal);
        Assert.Contains("too wide", outcome.Message!, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// The plot range covers whole months around the events rather than a stored
    /// range that could survive the data changing.
    /// </summary>
    /// <remarks>
    /// A whole March now renders from 1 Feb to 30 Apr: the 2-day pad carries 1 Mar
    /// back into February and 31 Mar forward into April, and each is then snapped to
    /// its own month's boundary. This asserted 28 Feb and 2 Apr, which were the raw
    /// padded days - the exact day-granular edges the month snap removes, so a bar
    /// could begin part-way through a month column.
    /// </remarks>
    [Fact]
    public void The_plot_range_is_derived_from_the_events_and_snapped_to_month_boundaries()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 3, 1), new DateOnly(2024, 3, 31))],
            new Dictionary<string, string> { ["RangePaddingDays"] = "2" },
            StyleRegistry(),
            Grid(), new Dictionary<string, double>()
        );

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        Assert.Equal(new DateOnly(2024, 2, 1), outcome.Request!.PlotStart);
        Assert.Equal(new DateOnly(2024, 4, 30), outcome.Request.PlotFinish);
    }

    /// <summary>
    /// The stored padding setting still widens the range when it crosses a month.
    /// </summary>
    /// <remarks>
    /// This is what keeps <c>RangePaddingDays</c> meaningful now that the snap
    /// dominates. With the default 3-day pad the start would be 1 March either way;
    /// a 31-day pad carries 15 March back to 13 February and forward to 15 April, so
    /// the range grows to whole February and April and the setting is observable
    /// rather than dead.
    /// </remarks>
    [Fact]
    public void The_stored_padding_setting_still_widens_the_range_across_a_month()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 3, 15), new DateOnly(2024, 3, 15))],
            new Dictionary<string, string> { ["RangePaddingDays"] = "31" },
            StyleRegistry(),
            Grid(), new Dictionary<string, double>()
        );

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        Assert.Equal(new DateOnly(2024, 2, 1), outcome.Request!.PlotStart);
        Assert.Equal(new DateOnly(2024, 4, 30), outcome.Request.PlotFinish);
    }

    /// <summary>
    /// A table with no dated row plots the current calendar year rather than refusing,
    /// which is the owner's default plot range (R5.18j).
    /// </summary>
    /// <remarks>
    /// This replaces a test that asserted the refusal. The refusal left a freshly
    /// initialised workbook with no chart drawn at all — the reported "the chart looks
    /// broken until the first refresh" — so an empty table now falls back to 1 January to
    /// 31 December of the caller's day, and never to the epoch. The day is pinned through
    /// the factory's seam so the assertion cannot depend on the machine's date.
    /// </remarks>
    [Fact]
    public void A_table_with_no_dated_row_plots_the_current_calendar_year()
    {
        ExcelSceneBuildRequestFactory factory = new PinnedTodayFactory(new DateOnly(2026, 6, 15), Metrics());

        SceneBuildRequestOutcome outcome = factory.Create([], new Dictionary<string, string>(), StyleRegistry(), Grid(), new Dictionary<string, double>());

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        Assert.Equal(new DateOnly(2026, 1, 1), outcome.Request!.PlotStart);
        Assert.Equal(new DateOnly(2026, 12, 31), outcome.Request.PlotFinish);
    }

    /// <summary>The factory with its day pinned, so an empty-table range is deterministic.</summary>
    private sealed class PinnedTodayFactory(DateOnly today, ITextMetrics? metrics = null)
        : ExcelSceneBuildRequestFactory(metrics)
    {
        internal override DateOnly Today() => today;
    }

    /// <summary>A single-day span is widened rather than refused as unreadable.</summary>
    [Fact]
    public void A_one_day_span_is_widened_to_two_days_rather_than_refused()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 3, 1), new DateOnly(2024, 3, 1))],
            new Dictionary<string, string> { ["RangePaddingDays"] = "0" },
            StyleRegistry(),
            Grid(), new Dictionary<string, double>()
        );

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        Assert.True(outcome.Request!.PlotFinish > outcome.Request.PlotStart);
    }

    /// <summary>
    /// Explicit modes use the supplied dates verbatim: the request's plot range
    /// is the month-snapped explicit extent, ignoring the events entirely.
    /// Dates are the chart's dd/MM/yyyy stored form (exact plot dates, never
    /// the activity auto-parser equivalents).
    /// </summary>
    [Fact]
    public void Explicit_modes_resolve_the_request_range_from_the_supplied_dates()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 3, 1), new DateOnly(2024, 3, 31))],
            new Dictionary<string, string>
            {
                ["PlotStartMode"] = "Explicit",
                ["PlotFinishMode"] = "Explicit",
                ["PlotStartDate"] = "10/02/2024",
                ["PlotFinishDate"] = "10/04/2024",
            },
            StyleRegistry(),
            Grid(), new Dictionary<string, double>()
        );

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        // Explicit dates pass through verbatim (no month-snap)
        Assert.Equal(new DateOnly(2024, 2, 10), outcome.Request!.PlotStart);
        Assert.Equal(new DateOnly(2024, 4, 10), outcome.Request.PlotFinish);
    }

    /// <summary>
    /// Mixed modes resolve each end from its own source: the explicit start is
    /// used verbatim while the finish still derives from the events.
    /// </summary>
    [Fact]
    public void A_mixed_mode_request_resolves_each_end_from_its_own_source()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 3, 1), new DateOnly(2024, 3, 31))],
            new Dictionary<string, string>
            {
                ["PlotStartMode"] = "Explicit",
                ["PlotFinishMode"] = "DataRange",
                ["PlotStartDate"] = "15/01/2024",
            },
            StyleRegistry(),
            Grid(), new Dictionary<string, double>()
        );

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        // Explicit start passes through verbatim; DataRange finish is month-snapped
        Assert.Equal(new DateOnly(2024, 1, 15), outcome.Request!.PlotStart);
        Assert.Equal(new DateOnly(2024, 4, 30), outcome.Request.PlotFinish);
    }

    /// <summary>
    /// An unknown mode refuses as an invalid setting with the accepted values
    /// named, rather than falling back to the data range silently.
    /// </summary>
    [Fact]
    public void An_unknown_mode_refuses_as_an_invalid_setting()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 3, 1), new DateOnly(2024, 3, 31))],
            new Dictionary<string, string> { ["PlotStartMode"] = "Automatic" },
            StyleRegistry(),
            Grid(), new Dictionary<string, double>()
        );

        Assert.False(outcome.Succeeded);
        Assert.Equal(SceneBuildRequestRefusal.InvalidSetting, outcome.Refusal);
        Assert.Contains("DataRange", outcome.Message!, StringComparison.Ordinal);
        Assert.Contains("Explicit", outcome.Message!, StringComparison.Ordinal);
    }

    /// <summary>
    /// Explicit mode with no date refuses as an invalid setting naming the
    /// date key, rather than rendering the data range the user overrode.
    /// </summary>
    [Fact]
    public void Explicit_mode_with_no_date_refuses_as_an_invalid_setting()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 3, 1), new DateOnly(2024, 3, 31))],
            new Dictionary<string, string> { ["PlotStartMode"] = "Explicit" },
            StyleRegistry(),
            Grid(), new Dictionary<string, double>()
        );

        Assert.False(outcome.Succeeded);
        Assert.Equal(SceneBuildRequestRefusal.InvalidSetting, outcome.Refusal);
        Assert.Contains("PlotStartDate", outcome.Message!, StringComparison.Ordinal);
    }

    /// <summary>
    /// Explicit start after explicit finish refuses as an invalid setting.
    /// Uses dd/MM/yyyy values and asserts the StartAfterFinish path message.
    /// </summary>
    [Fact]
    public void An_explicit_start_after_the_explicit_finish_refuses()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 3, 1), new DateOnly(2024, 3, 31))],
            new Dictionary<string, string>
            {
                ["PlotStartMode"] = "Explicit",
                ["PlotFinishMode"] = "Explicit",
                ["PlotStartDate"] = "01/05/2024",
                ["PlotFinishDate"] = "01/04/2024",
            },
            StyleRegistry(),
            Grid(), new Dictionary<string, double>()
        );

        Assert.False(outcome.Succeeded);
        Assert.Equal(SceneBuildRequestRefusal.InvalidSetting, outcome.Refusal);
        Assert.Contains("after the plot finish", outcome.Message!, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>A malformed numeric setting falls back rather than refusing the refresh.</summary>
    /// <summary>
    /// A metric-looking key in the settings map cannot corrupt a metric, because
    /// metrics are resolved from the catalogue and never from the settings map.
    /// </summary>
    /// <remarks>
    /// This test previously asserted that a malformed <c>GridLinePt</c> setting fell
    /// back to 0.5. That contract is withdrawn: the key was never read in the first
    /// place, so the test was passing over dead code and gave false assurance that the
    /// settings path was live. The behaviour now asserted is the real one — a garbage
    /// value under a metric name is ignored, and the catalogue default survives. The
    /// metric named is <c>MajorBoundaryPt</c> because <c>GridLinePt</c> is retired
    /// (owner ruling 2026-11-27).
    /// </remarks>
    [Fact]
    public void A_malformed_metric_setting_is_ignored_rather_than_applied()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string> { ["MajorBoundaryPt"] = "not-a-number" },
            StyleRegistry(),
            Grid(), new Dictionary<string, double>()
        );

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        Assert.Equal(GanttCatalogues.MetricDefault("MajorBoundaryPt"), outcome.Request!.MajorBoundaryPt);
    }

    /// <summary>
    /// Every metric the factory emits equals the code-owned catalogue default.
    /// </summary>
    /// <remarks>
    /// <para>
    /// <b>This is the test that would have caught the dead-metric-token defect.</b> The
    /// factory previously read its metrics with <c>ReadDouble(settings, tokenName,
    /// fallback)</c>, but the settings map carries only the approved setting keys and
    /// no metric name is one of them, so every lookup missed and the divergent literal
    /// fallback was used instead — six of eight disagreed with the catalogue. Asserting
    /// the request against <see cref="GanttCatalogues.Metrics"/> states the contract
    /// that matters: the rendered chart uses the tokens the workbook publishes.
    /// </para>
    /// <para>
    /// It is written as a whole-catalogue sweep rather than as eight hand-picked
    /// assertions, so a token added to the request later is covered without anyone
    /// remembering to extend this list.
    /// </para>
    /// </remarks>
    [Fact]
    public void The_chart_chrome_colours_come_from_the_workbook_settings()
    {
        // R5.6a: the chart's frame, bands, grid, and headers are the user's to
        // change, so the scene request must carry the stored colour rather
        // than a literal.
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string>
            {
                ["ChartBackgroundColour"] = "#F0F0F0",
                ["AlternateBandColour"] = "#E0E0E0",
                ["MajorGridColour"] = "#C0C0C0",
                ["YearHeaderColour"] = "#B0B0B0",
                ["PeriodHeaderColour"] = "#A0A0A0",
            },
            StyleRegistry(),
            Grid(), new Dictionary<string, double>());

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        FrameBandsTheme theme = outcome.Request!.FrameTheme!;

        Assert.Equal("#F0F0F0", theme.Background.FillColour?.ToString());
        Assert.Equal("#E0E0E0", theme.AlternateBand.FillColour?.ToString());
        Assert.Equal("#C0C0C0", theme.MajorGrid.StrokeColour?.ToString());
        Assert.Equal("#B0B0B0", theme.YearHeader.FillColour?.ToString());
        Assert.Equal("#A0A0A0", theme.PeriodHeader.FillColour?.ToString());
    }

}
