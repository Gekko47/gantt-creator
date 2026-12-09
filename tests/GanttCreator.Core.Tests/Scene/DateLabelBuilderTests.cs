using System.Globalization;
using GanttCreator.Core.Scene;

namespace GanttCreator.Core.Tests.Scene;

public sealed class DateLabelBuilderTests
{
    private static readonly ITextMetrics _metrics = new FakeTextMetrics(_ => 10.0, 10.0);
    private static readonly SceneStyle _style = new("DefaultText", fontFamily: "Aptos", fontSizePt: 8.0);
    private static readonly LabelMetrics _labelMetrics = new(
        new RectD(0.0, 0.0, 400.0, 200.0),
        new RectD(-10.0, -10.0, 420.0, 220.0),
        4.0,
        10.0);

    [Fact]
    public void A_span_emits_both_labels_with_the_stable_role_derived_ids()
    {
        // The expected ids come from the request that was actually built, not
        // from a second Row(): GanttRowId.New() mints a distinct id per call, so
        // a separately built event would never match.
        DateLabelRequest request = Request();
        DateLabelResult result = DateLabelBuilder.TryBuild(request).Result!;
        var row = request.Event.Id.Value;

        Assert.Equal(
            [$"{row}:date-start", $"{row}:date-finish"],
            [.. result.Primitives.Select(label => label.PrimitiveId)]);
    }

    [Fact]
    public void The_start_label_anchors_left_and_the_finish_label_right()
    {
        DateLabelResult result = Build().Result!;

        // Section 23: start anchors Left of the visible bar, finish Right.
        SceneText start = result.Primitives[0];
        SceneText finish = result.Primitives[1];
        Assert.True(start.TextBounds.Right <= Visible().Left, "the start label should sit left of the bar");
        Assert.True(finish.TextBounds.Left >= Visible().Right, "the finish label should sit right of the bar");
    }

    [Fact]
    public void A_date_label_box_is_inset_one_point_from_its_row_at_each_edge()
    {
        // The bar is 12pt tall and the row metrics are 10pt, so the box is centred on
        // the bar at 100 + (12 - 8) / 2 = 102 and is 8pt tall, not the whole 10pt row.
        // The height comes from LabelPlanner.BoxHeightFor, so a date box and a
        // description box on the same row cannot disagree.
        SceneText start = Build().Result!.Primitives[0];

        Assert.Equal(102.0, start.TextBounds.Top);
        Assert.Equal(8.0, start.TextBounds.Height);
    }

    [Fact]
    public void A_clipped_date_labels_fallback_box_carries_the_same_inset()
    {
        // The never-suppress fallback (a clipped bar) computes its own box rather than
        // going through the planner, so it needs the same height authority. Without
        // this pin the fallback would keep the full-row box and reintroduce the shared
        // edge on exactly the rows that sit against a plot edge.
        DateLabelResult result = Build(
            visible: new RectD(200.0, 100.0, 12.0, 12.0),
            full: new RectD(200.0, 100.0, 40.0, 12.0)).Result!;

        Assert.All(result.Primitives, label => Assert.Equal(8.0, label.TextBounds.Height));
    }

    [Fact]
    public void The_dates_render_in_the_approved_invariant_format()
    {
        CultureInfo original = CultureInfo.CurrentCulture;
        try
        {
            string[][] observed = [.. _cultures.Select(culture =>
            {
                CultureInfo.CurrentCulture = new CultureInfo(culture);
                return Build().Result!.Primitives.Select(label => label.Text).ToArray();
            })];

            Assert.All(observed, texts => Assert.Equal(_expectedDates, texts));
        }
        finally
        {
            CultureInfo.CurrentCulture = original;
        }
    }

    private static readonly string[] _cultures = ["en-GB", "en-US"];

    private static readonly string[] _expectedDates = ["05/01/2024", "09/01/2024"];

    [Fact]
    public void Visibility_is_independent_so_finish_can_be_hidden_while_start_shows()
    {
        // The positive independent-visibility pin: one flag off, the other on.
        DateLabelResult result = Build(showFinish: false).Result!;

        SceneText only = Assert.Single(result.Primitives);
        Assert.EndsWith(":date-start", only.PrimitiveId, StringComparison.Ordinal);
        Assert.Empty(result.Suppressed);
    }

    [Fact]
    public void A_point_event_never_gets_a_finish_date_label()
    {
        // Section 23: no start/finish label for a field the event type does not
        // use. A milestone's Finish is null, so the rule needs no lookup.
        DateLabelResult result = Build(hasFinish: false).Result!;

        SceneText only = Assert.Single(result.Primitives);
        Assert.EndsWith(":date-start", only.PrimitiveId, StringComparison.Ordinal);
    }

    [Fact]
    public void A_non_clipped_date_label_that_cannot_be_placed_is_suppressed_with_a_warning()
    {
        // The bar fills the plot and a blocking occupant covers the only candidate gap.
        // This is not a clipped/off-plot case, so the label is suppressed but must be explained.
        DateLabelRequest request = Request() with
        {
            VisibleBounds = new RectD(0.0, 100.0, 400.0, 12.0),
            FullBounds = new RectD(0.0, 100.0, 400.0, 12.0),
            Occupants = [new LabelOccupant(new RectD(-10.0, -10.0, 420.0, 220.0))],
        };

        DateLabelResult result = DateLabelBuilder.TryBuild(request).Result!;

        Assert.Empty(result.Primitives);
        Assert.Contains(DateLabelBuilder.StartRole, result.Suppressed);
        Assert.Contains(result.Warnings, warning => warning.Code == DateLabelBuilder.SuppressedNoSpaceCode);
    }

    [Fact]
    public void A_stack_sibling_label_does_not_shrink_a_date_labels_free_gap()
    {
        // The live defect this pins: Blocked() exempts a label in the same lane's
        // other slot (ADR-0033 D2), but the free-gap measure counted it. A date label
        // with the whole plot on its side therefore measured only the 4pt label gap
        // and was suppressed. Both directions are exercised: the start label is
        // limited from the left, the finish label from the right, and each limiting
        // box belongs to the sibling slot.
        DateLabelRequest request = Request() with
        {
            LaneOrder = 1,
            StackIndex = 0,
            Occupants =
            [
                new LabelOccupant(new RectD(140.0, 100.0, 52.0, 8.0), LaneOrder: 1, StackIndex: 1),
                new LabelOccupant(new RectD(248.0, 100.0, 52.0, 8.0), LaneOrder: 1, StackIndex: 1),
            ],
        };

        DateLabelResult result = DateLabelBuilder.TryBuild(request).Result!;

        Assert.Empty(result.Suppressed);
        Assert.Equal(2, result.Primitives.Count);
        Assert.Contains(result.Primitives, label => label.PrimitiveId.EndsWith(":date-start", StringComparison.Ordinal));
        Assert.Contains(result.Primitives, label => label.PrimitiveId.EndsWith(":date-finish", StringComparison.Ordinal));
    }

    [Fact]
    public void A_suppressed_date_label_warning_names_the_measured_gap()
    {
        // "No space" alone cannot be diagnosed, which is the live report this
        // answers. The same blocking occupant suppresses the label; the message must
        // now carry the width measured at the requested side, so a reader can tell a
        // closed gap (0pt) from a gap that is wide but still refused.
        DateLabelRequest request = Request() with
        {
            VisibleBounds = new RectD(0.0, 100.0, 400.0, 12.0),
            FullBounds = new RectD(0.0, 100.0, 400.0, 12.0),
            Occupants = [new LabelOccupant(new RectD(-10.0, -10.0, 420.0, 220.0))],
        };

        DateLabelResult result = DateLabelBuilder.TryBuild(request).Result!;

        SceneWarning warning = Assert.Single(result.Warnings);
        Assert.Equal(DateLabelBuilder.SuppressedNoSpaceCode, warning.Code);
        Assert.Contains("of space was available", warning.Message, StringComparison.Ordinal);

        // The message stays a sentence a user can act on, not a diagnostic dump:
        // the lane, slot and rectangle numbers belong to the log, not the panel.
        Assert.DoesNotContain("lane ", warning.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("slot ", warning.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Suppressed_date_label_warning_is_emitted_once_per_owner()
    {
        DateLabelRequest request = Request() with
        {
            VisibleBounds = new RectD(0.0, 100.0, 400.0, 12.0),
            FullBounds = new RectD(0.0, 100.0, 400.0, 12.0),
            Occupants = [new LabelOccupant(new RectD(-10.0, -10.0, 420.0, 220.0))],
        };

        DateLabelResult result = DateLabelBuilder.TryBuild(request).Result!;

        Assert.Contains(DateLabelBuilder.StartRole, result.Suppressed);
        Assert.Contains(DateLabelBuilder.FinishRole, result.Suppressed);
        SceneWarning warning = Assert.Single(result.Warnings);
        Assert.Equal(DateLabelBuilder.SuppressedNoSpaceCode, warning.Code);
    }

    [Fact]
    public void Suppressed_date_label_warning_is_emitted_per_owner()
    {
        DateLabelRequest blocked = Request() with
        {
            VisibleBounds = new RectD(0.0, 100.0, 400.0, 12.0),
            FullBounds = new RectD(0.0, 100.0, 400.0, 12.0),
            Occupants = [new LabelOccupant(new RectD(-10.0, -10.0, 420.0, 220.0))],
        };

        DateLabelResult first = DateLabelBuilder.TryBuild(blocked).Result!;
        DateLabelResult second = DateLabelBuilder.TryBuild(blocked with { Event = Row(_start, _finish) with { Id = GanttRowId.Parse("G-00000000000000000000000000000002") } }).Result!;

        SceneWarning firstWarning = Assert.Single(first.Warnings);
        SceneWarning secondWarning = Assert.Single(second.Warnings);
        Assert.NotEqual(firstWarning.OwnerId, secondWarning.OwnerId);
    }

    [Fact]
    public void A_clipped_event_still_shows_its_true_off_plot_date()
    {
        // D-G11: a plot-clipped event always displays the true date and the
        // off-plot date is never suppressed. Visible must be *narrower* than Full
        // -- the builder derives "clipped" by comparing the two, so passing the
        // same rectangle twice would leave clipped false and this test would
        // never reach the clipped path it names. The label text is the real date,
        // not a clamped one.
        DateLabelResult result = Build(full: new RectD(150.0, 100.0, 180.0, 12.0)).Result!;

        Assert.Empty(result.Suppressed);
        Assert.Equal(2, result.Primitives.Count);
        Assert.Equal("05/01/2024", result.Primitives[0].Text);
    }

    [Fact]
    public void A_clipped_event_whose_label_cannot_be_placed_is_still_emitted()
    {
        // The never-suppress fallback: a bar hard against the chart's left edge
        // leaves no room outside it, so the planner declines, but the date must
        // still be emitted rather than dropped.
        RectD pinned = new(LabelEdge().Left, 100.0, 40.0, 12.0);
        DateLabelResult result = DateLabelBuilder
            .TryBuild(Request(visible: pinned, full: new RectD(-500.0, 100.0, 600.0, 12.0)))
            .Result!;

        Assert.Empty(result.Suppressed);
        Assert.Equal(2, result.Primitives.Count);
    }

    [Fact]
    public void An_unclipped_fallback_label_stays_inside_the_chart_bounds()
    {
        // §24 requires a label box to be "contained within chart bounds" and §22
        // makes containment a condition of acceptance. A bar pinned hard against
        // the chart's left edge has no room for a Left box, so the fallback used to
        // emit one starting left of the chart -- a label no renderer can draw,
        // which is the same as suppressing it while claiming never to suppress.
        // The box is still emitted (the rule holds); it is only kept on the chart.
        RectD chart = LabelEdge();
        RectD pinned = new(chart.Left, 100.0, 40.0, 12.0);
        DateLabelResult result = DateLabelBuilder
            .TryBuild(Request(visible: pinned, full: new RectD(-500.0, 100.0, 600.0, 12.0)))
            .Result!;

        Assert.Empty(result.Suppressed);
        Assert.Equal(2, result.Primitives.Count);
        foreach (SceneText label in result.Primitives)
        {
            Assert.True(
                label.TextBounds.Left >= chart.Left && label.TextBounds.Right <= chart.Right
                && label.TextBounds.Top >= chart.Top && label.TextBounds.Bottom <= chart.Bottom,
                $"The {label.PrimitiveId} fallback box {label.TextBounds} escapes the chart {chart}.");
        }
    }

    [Fact]
    public void An_unclipped_fallback_keeps_the_true_date_rather_than_fitting_it_to_the_chart()
    {
        // The counterpart to the containment rule: bringing the box inside the chart
        // must not shorten the text. §23 and D-G11 require the *true* date, and an
        // ellipsised "05/01/20…" is a plausible-looking wrong date, so the fallback
        // shifts the box and keeps every character.
        RectD chart = LabelEdge();
        RectD pinned = new(chart.Left, 100.0, 40.0, 12.0);
        DateLabelResult result = DateLabelBuilder
            .TryBuild(Request(visible: pinned, full: new RectD(-500.0, 100.0, 600.0, 12.0)))
            .Result!;

        Assert.All(result.Primitives, label => Assert.DoesNotContain('…', label.Text));
        Assert.Contains(result.Primitives, label => label.Text == "05/01/2024");
    }

    [Fact]
    public void An_unclipped_fallback_records_a_position_it_could_not_keep()
    {
        // A position the caller never asked for must be visible in the scene rather
        // than inferable only from the geometry. Without this the fallback could
        // flip a date to the opposite side of a clipped bar and nothing in the
        // emitted scene would say so.
        RectD chart = LabelEdge();
        RectD pinned = new(chart.Left, 100.0, 40.0, 12.0);
        DateLabelResult result = DateLabelBuilder
            .TryBuild(Request(visible: pinned, full: new RectD(-500.0, 100.0, 600.0, 12.0)))
            .Result!;

        Assert.Contains(result.Warnings, warning => warning.Code == DateLabelBuilder.PositionChangedCode);
    }

    [Fact]
    public void A_clipped_fallback_that_keeps_the_requested_position_still_reports_the_fallback()
    {
        // The control on the warning above: a fallback that honoured the position it
        // was asked for must not claim the side changed. It must still say the
        // fallback box was used, because the planner declined the placement -- the
        // alternative is a clamped label that appears at the requested side with no
        // record of why its geometry is the fallback's rather than a measured gap's.
        // The occupant is what makes the planner decline; the fallback ignores
        // occupants and measures only containment, so the requested side is kept.
        DateLabelResult result = DateLabelBuilder
            .TryBuild(Request(full: new RectD(150.0, 100.0, 180.0, 12.0)) with
            {
                Occupants = [new LabelOccupant(new RectD(-10.0, -10.0, 420.0, 220.0))],
            })
            .Result!;

        Assert.DoesNotContain(result.Warnings, warning => warning.Code == DateLabelBuilder.PositionChangedCode);
        Assert.Contains(result.Warnings, warning => warning.Code == DateLabelBuilder.FallbackUsedCode);
    }

    /// <summary>
    /// Above and Below were retired by owner ruling 2026-09-30, so the date
    /// label's vertical cases are gone. Every remaining external position routes
    /// through the left/right cascade, which is what this pins: a stored
    /// "Above" no longer resolves to a bespoke vertical box, and cannot silently
    /// keep producing one.
    /// </summary>
    [Fact]
    public void A_retired_vertical_date_position_is_not_constructible()
    {
        // The enum member is gone, so the old assertion cannot even be written.
        // This is the compile-time half of the contract, expressed at runtime so
        // a re-introduction is a failing test rather than a silent capability.
        Assert.False(Enum.TryParse("Above", ignoreCase: false, out GanttLabelPosition _));
        Assert.False(Enum.TryParse("Below", ignoreCase: false, out GanttLabelPosition _));

        // And the surviving positions all reach the builder.
        foreach (GanttLabelPosition position in new[]
        {
            GanttLabelPosition.Left,
            GanttLabelPosition.Right,
            GanttLabelPosition.Inside,
        })
        {
            DateLabelResult outcome = DateLabelBuilder
                .TryBuild(Request(full: new RectD(150.0, 100.0, 180.0, 12.0)) with
                {
                    StartPosition = position,
                    FinishPosition = position,
                })
                .Result!;

            Assert.Equal(2, outcome.Primitives.Count);
        }
    }

    [Fact]
    public void An_explicit_inside_date_label_position_is_not_routed_through_the_left_branch()
    {
        // Inside is the third §22 position with its own geometry: the label is
        // centred on the visible rectangle. The old two-case branch sent it to the
        // left of the bar, which is exactly the position §22's Inside exists to
        // distinguish, so centring on the bar's centre is the property under test.
        //
        // The box is wider than the 40pt bar because the measured date is 100pt and
        // §23 forbids suppressing it. §22 allows an Inside label only when the text
        // fits the inner bounds, so containment within the bar is NOT asserted here
        // -- what must hold is that the box is centred on the bar rather than
        // displaced beside it.
        RectD visible = Visible();
        DateLabelResult result = DateLabelBuilder
            .TryBuild(Request(full: new RectD(150.0, 100.0, 180.0, 12.0)) with
            {
                StartPosition = GanttLabelPosition.Inside,
                FinishPosition = GanttLabelPosition.Inside,
            })
            .Result!;

        var centre = visible.Left + (visible.Width / 2);
        foreach (SceneText label in result.Primitives)
        {
            Assert.Equal(centre, label.TextBounds.Left + (label.TextBounds.Width / 2));
            Assert.False(
                label.TextBounds.Right <= visible.Left,
                $"The {label.PrimitiveId} Inside label sits left of the bar rather than on it.");
        }
    }

    [Fact]
    public void A_same_date_start_and_finish_resolve_deterministically()
    {
        // One request, built once: Row() mints a new id per call, so rebuilding
        // the request per run would compare three different entities and prove
        // nothing about determinism.
        DateLabelRequest request = Request(start: new DateOnly(2024, 1, 5), finish: new DateOnly(2024, 1, 5));
        string[][] runs =
        [
            .. Enumerable.Range(0, 3).Select(_ => DateLabelBuilder.TryBuild(request).Result!.Primitives
                .Select(label => $"{label.PrimitiveId}@{label.TextBounds}")
                .ToArray()),
        ];

        Assert.Equal(runs[0], runs[1]);
        Assert.Equal(runs[0], runs[2]);
        Assert.Equal(2, runs[0].Length);
        Assert.Contains(
            $"{request.Event.Id.Value}:date-start",
            runs[0][0],
            StringComparison.Ordinal);
    }

    [Fact]
    public void The_placed_start_label_blocks_the_finish_label()
    {
        // The finish label is planned after the start label, so the start label's
        // placed box must be an occupant. The default Left/Right anchors point
        // away from each other and could never collide, which would make the
        // assertion vacuous, so both roles are given the same explicit position:
        // without the registration the two land on the identical box.
        // The start label takes the box; the finish label is then planned against
        // it, finds that position occupied, and is declined rather than drawn on
        // top. One primitive and one suppressed role is the correct outcome.
        DateLabelResult result = DateLabelBuilder
            .TryBuild(Request() with
            {
                StartPosition = GanttLabelPosition.Right,
                FinishPosition = GanttLabelPosition.Right,
            })
            .Result!;

        SceneText start = Assert.Single(result.Primitives);
        Assert.EndsWith(":date-start", start.PrimitiveId, StringComparison.Ordinal);
        Assert.Equal([DateLabelBuilder.FinishRole], result.Suppressed);
    }

    [Fact]
    public void A_caller_supplied_occupant_blocks_a_date_label()
    {
        // The Occupants member carries the bounds every other LabelPlanner caller
        // passes -- here the row's own description label. An occupant sitting
        // exactly where the start label would go must stop it being placed there.
        DateLabelRequest bare = new(
            Row(_start, _finish),
            Visible(),
            Full(),
            _labelMetrics,
            new FakeTextMetrics(_ => 10.0, 10.0),
            GanttDateDisplayFormat.DdMMyyyy,
            _style,
            ShowFinish: false);

        // Where the start label lands with nothing to avoid, established from the
        // same request so the occupant is the real planned box.
        SceneText unblocked = Assert.Single(DateLabelBuilder.TryBuild(bare).Result!.Primitives);

        // With that box occupied, the only §22 position for a start date is
        // blocked, so the planner declines and the role is reported suppressed
        // rather than a second label being drawn on top of the occupant.
        DateLabelResult blocked = DateLabelBuilder.TryBuild(bare with { Occupants = [unblocked.TextBounds] }).Result!;

        Assert.Empty(blocked.Primitives);
        Assert.Equal([DateLabelBuilder.StartRole], blocked.Suppressed);
    }

    [Fact]
    public void A_truncated_date_is_never_emitted_as_a_plausible_wrong_date()
    {
        // D-G11 and §23 require the *true* date. The planner's widest-gap
        // fallback truncates with an ellipsis, which would render "05/01/20…"
        // -- a plausible-looking wrong date that reads as a real date. A
        // truncated result must therefore take the declined path, never the
        // emitted one.
        //
        // The advance table makes every date character wide (the 10-character
        // date needs 400pt, far past the 120pt of free space on the chosen side)
        // while the ellipsis stays 2pt, so the gap holds the ellipsis and the
        // planner truncates rather than declining outright. That is the only path
        // that produces a truncated result, so it is the path under test.
        var metrics = new LabelMetrics(
            new RectD(0.0, 0.0, 400.0, 200.0),
            new RectD(-10.0, -10.0, 420.0, 220.0),
            4.0,
            10.0);
        var wide = new FakeTextMetrics(c => c == '…' ? 2.0 : 40.0, 10.0);
        var request = Request() with { TextMetrics = wide, Metrics = metrics };

        // The planner really does offer a truncated label for these inputs, or
        // this test would be asserting nothing.
        LabelPlanCreationOutcome plan = LabelPlanner.TryPlan(
            new LabelRequest(
                request.Event,
                "05/01/2024",
                GanttLabelPosition.Left,
                request.VisibleBounds,
                request.TextStyle,
                wide,
                Role: DateLabelBuilder.StartRole),
            metrics);
        Assert.True(plan.Result!.WasTruncated, "the fixture must reach the truncation path");

        DateLabelResult result = DateLabelBuilder.TryBuild(request).Result!;

        Assert.DoesNotContain(
            result.Primitives,
            label => label.Text.Contains('…', StringComparison.Ordinal));
        Assert.Equal(
            [DateLabelBuilder.StartRole, DateLabelBuilder.FinishRole],
            result.Suppressed);
    }

    [Fact]
    public void The_off_plot_fallback_centres_the_date_box_on_the_visible_bar_and_anchors_each_side_by_the_gap()
    {
        // The plot is only as wide as the sliver of the clipped bar, so the planner
        // has no free space on either side and §23's never-suppress rule falls
        // through to the fallback box in the chart's outer padding.
        RectD visible = new(100, 100, 40, 12);
        var metrics = new LabelMetrics(
            new RectD(100, 100, 40, 12),
            new RectD(40, 60, 200, 100),
            3.0,
            18.0);

        DateLabelResult result = DateLabelBuilder.TryBuild(
            Request(visible: visible, full: new RectD(60, 100, 80, 12)) with
            {
                Metrics = metrics,
                TextMetrics = new FakeTextMetrics(_ => 4.0, 10.0),
            }).Result!;

        // The never-suppress rule emits both dates. Neither box was moved to the
        // other side, so no position change is reported; the fallback itself is
        // still reported once for the row, because the planner declined both
        // placements and a silent fallback is what hid the cause before.
        Assert.Empty(result.Suppressed);
        SceneWarning fallback = Assert.Single(result.Warnings);
        Assert.Equal(DateLabelBuilder.FallbackUsedCode, fallback.Code);

        SceneText start = result.Primitives[0];
        SceneText finish = result.Primitives[1];

        // One worksheet row less the 1pt inset at each edge, centred on the bar.
        Assert.Equal(98.0, start.TextBounds.Top);
        Assert.Equal(16.0, start.TextBounds.Height);
        Assert.Equal(98.0, finish.TextBounds.Top);

        // Start ends one gap left of the bar and finish starts one gap right of
        // it. A 10-character date is 40pt wide at 4pt per character.
        Assert.Equal(57.0, start.TextBounds.Left);
        Assert.Equal(97.0, start.TextBounds.Right);
        Assert.Equal(143.0, finish.TextBounds.Left);
        Assert.Equal(183.0, finish.TextBounds.Right);

        Assert.Equal(GanttTextAlignment.Right, start.Alignment);
        Assert.Equal(GanttTextAlignment.Left, finish.Alignment);
    }

    [Fact]
    public void The_off_plot_fallback_centres_an_inside_date_box_on_the_visible_bar()
    {
        // An explicit Inside position reaches the same fallback when the date is
        // wider than the sliver it would sit in: the box is centred on the visible
        // bar, and §22's centred alignment follows the placement.
        RectD visible = new(100, 100, 40, 12);
        var metrics = new LabelMetrics(
            new RectD(100, 100, 40, 12),
            new RectD(40, 60, 200, 100),
            3.0,
            18.0);

        DateLabelResult result = DateLabelBuilder.TryBuild(
            Request(visible: visible, full: new RectD(60, 100, 80, 12), showFinish: false) with
            {
                Metrics = metrics,
                StartPosition = GanttLabelPosition.Inside,
            }).Result!;

        SceneText start = Assert.Single(result.Primitives);
        Assert.Equal(70.0, start.TextBounds.Left);
        Assert.Equal(GanttTextAlignment.Centre, start.Alignment);
    }

    [Fact]
    public void A_null_request_is_refused() =>
        Assert.Equal(DateLabelRefusal.NullRequest, DateLabelBuilder.TryBuild(null).Refusal);

    [Fact]
    public void A_null_event_is_refused() =>
        Assert.Equal(DateLabelRefusal.NullEvent, DateLabelBuilder.TryBuild(Request() with { Event = null! }).Refusal);

    [Fact]
    public void Null_metrics_are_refused()
    {
        Assert.Equal(DateLabelRefusal.NullMetrics, DateLabelBuilder.TryBuild(Request() with { Metrics = null! }).Refusal);
        Assert.Equal(DateLabelRefusal.NullTextMetrics, DateLabelBuilder.TryBuild(Request() with { TextMetrics = null! }).Refusal);
    }

    [Fact]
    public void A_null_text_style_is_refused() =>
        Assert.Equal(DateLabelRefusal.NullTextStyle, DateLabelBuilder.TryBuild(Request() with { TextStyle = null! }).Refusal);

    [Fact]
    public void An_undefined_entity_type_is_refused() =>
        Assert.Equal(
            DateLabelRefusal.InvalidEntityType,
            DateLabelBuilder.TryBuild(Request() with { Event = Row(_start, _finish) with { Type = (GanttEntityType)99 } }).Refusal);

    [Fact]
    public void Zero_extent_bounds_are_refused() =>
        Assert.Equal(
            DateLabelRefusal.InvalidBounds,
            DateLabelBuilder.TryBuild(Request() with { VisibleBounds = new RectD(100.0, 100.0, 0.0, 12.0) }).Refusal);

    [Fact]
    public void A_planner_refusal_is_surfaced_rather_than_reported_as_a_missing_date()
    {
        // A broken dependency must not look like a placement decision, or a
        // missing date would read as an ordinary suppression.
        Assert.Equal(
            DateLabelRefusal.PlannerRefused,
            DateLabelBuilder.TryBuild(Request() with { TextMetrics = new FakeTextMetrics(_ => double.NaN, 10.0) }).Refusal);
    }

    [Fact]
    public void A_blank_role_is_refused_by_the_planner()
    {
        // The new LabelRequest.Role guard: a blank role would emit a primitive
        // whose ID ends in a bare separator.
        LabelPlanCreationOutcome outcome = LabelPlanner.TryPlan(
            new LabelRequest(Row(_start, _finish), "x", GanttLabelPosition.Left, Visible(), _style, _metrics, Role: "  "),
            _labelMetrics);

        Assert.Equal(LabelRefusal.BlankRole, outcome.Refusal);
    }

    /// <summary>
    /// Kills DateLabelBuilder.cs:335 (a second fallback is skipped once any warning
    /// exists) and :351 (the fallback box is not registered as an occupant).
    /// </summary>
    [Fact]
    public void A_start_fallback_blocks_the_finish_label_and_each_fallback_is_reported()
    {
        // The 200pt visible bar is clipped from a 420pt span, so its Left box escapes
        // the chart and the fallback moves the start label to the right. That box
        // leaves the finish label no gap, so the finish label falls back too: the
        // start reports the side change and the finish reports the fallback.
        DateLabelOutcome outcome = Build(
            visible: new RectD(90.0, 100.0, 200.0, 12.0),
            full: new RectD(0.0, 100.0, 420.0, 12.0));

        Assert.Null(outcome.Refusal);
        DateLabelResult result = outcome.Result!;
        Assert.Equal(2, result.Primitives.Count);
        Assert.Contains(result.Warnings, warning => warning.Code == DateLabelBuilder.PositionChangedCode);
        Assert.Contains(result.Warnings, warning => warning.Code == DateLabelBuilder.FallbackUsedCode);
        Assert.Equal(new RectD(294.0, 102.0, 100.0, 8.0), result.Primitives[0].TextBounds);
        Assert.Equal(new RectD(294.0, 102.0, 100.0, 8.0), result.Primitives[1].TextBounds);
    }

    /// <summary>
    /// Kills DateLabelBuilder.cs:362 (the truncated width is dropped), :363 (the
    /// truncated branch is not consulted), and :364 (the role name is fixed or
    /// blanked) - five mutants.
    /// </summary>
    [Fact]
    public void A_suppressed_finish_label_names_its_role_and_the_measured_gap()
    {
        // The 186pt visible bar leaves exactly 10pt to the plot's right edge: enough
        // for the marker but not for the true date. A truncated date is declined, so
        // the finish label is suppressed naming the finish role and the 10pt gap.
        DateLabelOutcome outcome = Build(visible: new RectD(200.0, 100.0, 186.0, 12.0));

        Assert.Null(outcome.Refusal);
        DateLabelResult result = outcome.Result!;
        Assert.Single(result.Primitives);
        SceneWarning warning = Assert.Single(result.Warnings);
        Assert.Equal(DateLabelBuilder.SuppressedNoSpaceCode, warning.Code);
        Assert.Equal(
            "The finish date label could not be placed; 10pt of space was available.",
            warning.Message);
    }

    /// <summary>
    /// Kills DateLabelBuilder.cs:363 (an untruncated suppression ignores its
    /// measured gap).
    /// </summary>
    [Fact]
    public void A_suppressed_label_without_truncation_reports_its_measured_gap()
    {
        // An occupant 2pt to the right of the bar leaves a gap narrower than the
        // marker, so no truncated placement exists and the measurement is the only
        // width to report. The warning must state 2pt, not claim nothing was drawn.
        DateLabelOutcome outcome = DateLabelBuilder.TryBuild(
            Request() with { Occupants = [new LabelOccupant(new RectD(246.0, 102.0, 50.0, 8.0))] });

        Assert.Null(outcome.Refusal);
        SceneWarning warning = Assert.Single(outcome.Result!.Warnings);
        Assert.Equal(DateLabelBuilder.SuppressedNoSpaceCode, warning.Code);
        Assert.Equal(
            "The finish date label could not be placed; 2pt of space was available.",
            warning.Message);
    }

    /// <summary>
    /// Kills DateLabelBuilder.cs:369 (the no-measurement message is blanked).
    /// </summary>
    [Fact]
    public void A_suppressed_role_without_a_measurement_says_no_label_was_drawn()
    {
        DateLabelOutcome outcome = DateLabelBuilder.TryBuild(
            Request() with { StartPosition = GanttLabelPosition.None });

        Assert.Null(outcome.Refusal);
        SceneWarning warning = Assert.Single(outcome.Result!.Warnings);
        Assert.Equal(DateLabelBuilder.SuppressedNoSpaceCode, warning.Code);
        Assert.Equal(
            "The start date label could not be placed, so no label was drawn.",
            warning.Message);
    }

    /// <summary>
    /// Kills DateLabelBuilder.cs:443 and :464 (the clipped Auto switches miss Auto).
    /// </summary>
    [Fact]
    public void A_clipped_auto_label_falls_back_to_the_left_box()
    {
        // Every planner candidate is blocked, so the clipped start label takes the
        // never-suppress fallback. Auto resolves to the Left box: neither switch may
        // treat Auto as an unnamed value.
        DateLabelOutcome outcome = DateLabelBuilder.TryBuild(
            Request(
                visible: new RectD(200.0, 100.0, 40.0, 12.0),
                full: new RectD(0.0, 100.0, 420.0, 12.0)) with
            {
                StartPosition = GanttLabelPosition.Auto,
                Occupants = [new LabelOccupant(new RectD(0.0, 0.0, 400.0, 200.0))],
            });

        Assert.Null(outcome.Refusal);
        SceneText start = Assert.Single(
            outcome.Result!.Primitives,
            primitive => primitive.PrimitiveId.EndsWith(":date-start", StringComparison.Ordinal));
        Assert.Equal(new RectD(96.0, 102.0, 100.0, 8.0), start.TextBounds);
        Assert.Contains(
            outcome.Result.Warnings,
            warning => warning.Code == DateLabelBuilder.FallbackUsedCode);
    }

    /// <summary>
    /// Kills DateLabelBuilder.cs:514 (a Left fallback box on the chart's left edge
    /// is rejected).
    /// </summary>
    [Fact]
    public void A_left_fallback_box_exactly_on_the_chart_edge_is_emitted()
    {
        // The visible bar starts at 94, so the Left box begins at -10, the chart's
        // own left edge. Containment allows a box that touches the edge; moving the
        // epsilon to the wrong side would reject it and flip the label right.
        DateLabelOutcome outcome = Build(
            visible: new RectD(94.0, 100.0, 40.0, 12.0),
            full: new RectD(0.0, 100.0, 420.0, 12.0));

        Assert.Null(outcome.Refusal);
        Assert.Equal(
            DateLabelBuilder.FallbackUsedCode,
            Assert.Single(outcome.Result!.Warnings).Code);
        Assert.Equal(new RectD(-10.0, 102.0, 100.0, 8.0), outcome.Result.Primitives[0].TextBounds);
    }

    /// <summary>
    /// Kills DateLabelBuilder.cs:516 (a Right fallback box on the chart's right edge
    /// is rejected).
    /// </summary>
    [Fact]
    public void A_right_fallback_box_exactly_on_the_chart_edge_is_emitted()
    {
        // The finish label's Right box ends at 410, the chart's own right edge.
        // Moving the epsilon to the wrong side would reject it and place the label
        // on the bar's left, where the start label already sits.
        DateLabelOutcome outcome = Build(
            visible: new RectD(266.0, 100.0, 40.0, 12.0),
            full: new RectD(0.0, 100.0, 420.0, 12.0));

        Assert.Null(outcome.Refusal);
        Assert.Equal(
            DateLabelBuilder.FallbackUsedCode,
            Assert.Single(outcome.Result!.Warnings).Code);
        Assert.Equal(new RectD(310.0, 102.0, 100.0, 8.0), outcome.Result.Primitives[1].TextBounds);
    }

    /// <summary>
    /// Kills DateLabelBuilder.cs:525 and :526 (each clamp's upper bound becomes the
    /// lower one, or uses addition instead of subtraction) - four mutants.
    /// </summary>
    [Fact]
    public void A_fallback_box_that_fits_nowhere_is_clamped_inside_both_chart_edges()
    {
        // The visible bar lies past the chart's right and bottom edges, so neither
        // external side contains its 100x8 box. The clamp shifts it inside on both
        // axes: 320 becomes the right edge less the width (310), and 215 becomes the
        // bottom edge less the height (202).
        DateLabelOutcome outcome = Build(
            visible: new RectD(424.0, 213.0, 40.0, 12.0),
            full: new RectD(0.0, 100.0, 420.0, 12.0));

        Assert.Null(outcome.Refusal);
        Assert.Equal(
            DateLabelBuilder.FallbackUsedCode,
            Assert.Single(outcome.Result!.Warnings).Code);
        Assert.Equal(new RectD(310.0, 202.0, 100.0, 8.0), outcome.Result.Primitives[0].TextBounds);
    }

    /// <summary>
    /// Kills DateLabelBuilder.cs:534 (a zero-height bound is treated as positive).
    /// </summary>
    [Fact]
    public void A_zero_height_visible_bound_is_refused() =>
        Assert.Equal(
            DateLabelRefusal.InvalidBounds,
            DateLabelBuilder.TryBuild(
                Request() with { VisibleBounds = new RectD(100.0, 100.0, 40.0, 0.0) }).Refusal);

    private static DateLabelOutcome Build(
        DateOnly? start = null,
        DateOnly? finish = null,
        bool hasFinish = true,
        bool showFinish = true,
        RectD? visible = null,
        RectD? full = null) =>
        DateLabelBuilder.TryBuild(Request(start, finish, hasFinish, showFinish, visible, full));

    private static readonly DateOnly _start = new(2024, 1, 5);

    private static readonly DateOnly _finish = new(2024, 1, 9);

    private static DateLabelRequest Request(
        DateOnly? start = null,
        DateOnly? finish = null,
        bool hasFinish = true,
        bool showFinish = true,
        RectD? visible = null,
        RectD? full = null) =>
        new(
            Row(start ?? _start, hasFinish ? finish ?? _finish : null),
            visible ?? Visible(),
            full ?? Full(),
            _labelMetrics,
            _metrics,
            GanttDateDisplayFormat.DdMMyyyy,
            _style,
            ShowFinish: showFinish);

    private static GanttEvent Row(DateOnly start, DateOnly? finish) =>
        new(
            1,
            GanttRowId.New(),
            null,
            null,
            GanttEntityType.AsPlannedActivity,
            "Activity",
            start,
            finish,
            null,
            null,
            null,
            null,
            null,
            true,
            null);

    private static RectD Visible() => new(200.0, 100.0, 40.0, 12.0);

    private static RectD Full() => Visible();

    private static RectD LabelEdge() => _labelMetrics.ChartBounds;
}
