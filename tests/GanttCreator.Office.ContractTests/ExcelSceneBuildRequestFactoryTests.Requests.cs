using System.Globalization;
using GanttCreator.Core;
using GanttCreator.Core.Scene;

namespace GanttCreator.Office.ContractTests;
public partial class ExcelSceneBuildRequestFactoryTests
{
    [Fact]
    public void The_chart_chrome_colours_fall_back_to_the_approved_token_values()
    {
        // A workbook whose settings carry no chrome colour renders the
        // approved token values, not a literal: the token table is the single
        // authority for what the chart looks like by default.
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string>(),
            StyleRegistry(),
            Grid(), new Dictionary<string, double>());

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        FrameBandsTheme theme = outcome.Request!.FrameTheme!;

        Assert.Equal(
            GanttChartChrome.DefaultHexFor(GanttChartChromeRole.Background),
            theme.Background.FillColour?.ToString());
        Assert.Equal(
            GanttChartChrome.DefaultHexFor(GanttChartChromeRole.MajorGrid),
            theme.MajorGrid.StrokeColour?.ToString());
    }

    [Fact]
    public void Every_chart_border_is_one_uniform_soft_grey()
    {
        // Owner ruling 2026-10-20: the chart's borders are one uniform soft grey. The
        // plot frame, the plot's four sides, the header cell edges and the table's own
        // borders all read the same token, so the two authorities must agree. The
        // minor-grid role is retired (owner ruling 2026-11-27), so the comparison is
        // between the major-grid token and the table-border token.
        Assert.Equal(
            GanttTableAppearance.BorderColour.ToString(),
            GanttChartChrome.DefaultHexFor(GanttChartChromeRole.MajorGrid));

        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string>(),
            StyleRegistry(),
            Grid(), new Dictionary<string, double>());

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        FrameBandsTheme theme = outcome.Request!.FrameTheme!;

        Assert.Equal(
            GanttTableAppearance.BorderColour.ToString(),
            theme.MajorGrid.StrokeColour?.ToString());
    }

    [Fact]
    public void The_major_boundary_width_comes_from_the_themed_metric()
    {
        // The "Major boundary width" control named a metric that nothing consumed:
        // the width was a literal in the frame theme. It now reaches the render, and
        // it is the only width metric left now that the plot grid is retired.
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string>(),
            StyleRegistry(),
            Grid(),
            new Dictionary<string, double>
            {
                ["MajorBoundaryPt"] = 2.5,
            });

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        FrameBandsTheme theme = outcome.Request!.FrameTheme!;

        Assert.Equal(2.5, theme.MajorGrid.OutlineWidthPt);
    }

    [Fact]
    public void Every_emitted_metric_equals_the_catalogue_default()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string>(),
            StyleRegistry(),
            Grid(), new Dictionary<string, double>()
        );

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        SceneBuildRequest request = outcome.Request!;

        (string Token, double Actual)[] emitted =
        [
            ("TitleBandHeightPt", request.TitleBandHeightPt),
            ("YearBandHeightPt", request.YearBandHeightPt),
            ("PeriodBandHeightPt", request.PeriodBandHeightPt),
            ("MinimumHeaderLabelWidthPt", request.MinimumHeaderLabelWidthPt),
            ("MajorBoundaryPt", request.MajorBoundaryPt),
            ("MilestoneSizePt", request.MilestoneSizePt),
            ("DelineatorLinePt", request.DelineatorLinePt),
            ("LabelGapPt", request.LabelGapPt),
            // The label box is one worksheet row tall (owner ruling), so the member is
            // fed by the row-height token rather than the retired LabelHeightPt.
            ("GanttRowHeightPt", request.RowHeightPt),
            ("LanePaddingTopPt", request.LaneMetrics!.LanePaddingTopPt),
            ("LanePaddingBottomPt", request.LaneMetrics.LanePaddingBottomPt),
            ("StackGapPt", request.LaneMetrics.StackGapPt),
            ("SplitterHeightPt", request.LaneMetrics.SplitterHeightPt),
            ("SpacerHeightPt", request.LaneMetrics.SpacerHeightPt),
        ];

        foreach ((string token, double actual) in emitted)
        {
            double expected = GanttCatalogues.MetricDefault(token);
            Assert.True(
                Math.Abs(expected - actual) < 1e-9,
                $"Metric '{token}' was emitted as {actual} but the catalogue default is {expected}."
            );
        }

        // ADR-0031 D1: the padding is per-side, so it cannot ride in the sweep above.
        // Its right side is the chrome token and is still a catalogue value; its top
        // and bottom are MEASURED padding rows and its left is deliberately zero, so
        // asserting a single number against a single token would assert something
        // that is no longer true of any side.
        Assert.Equal(GanttCatalogues.MetricDefault("ChartOuterPaddingPt"), request.ChartPadding.RightPt);
        Assert.Equal(0, request.ChartPadding.LeftPt);
    }

    /// <summary>
    /// Themed metrics from the workbook override code-owned catalogue defaults.
    /// </summary>
    [Fact]
    public void Themed_metrics_override_code_defaults()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        var themedMetrics = new Dictionary<string, double>(StringComparer.Ordinal)
        {
            ["MajorBoundaryPt"] = 2.0,
            ["SplitterHeightPt"] = 9.0,
        };

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string>(),
            StyleRegistry(),
            Grid(),
            themedMetrics);

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        SceneBuildRequest request = outcome.Request!;

        Assert.Equal(2.0, request.MajorBoundaryPt);
        Assert.Equal(9.0, request.LaneMetrics!.SplitterHeightPt);

        // Non-themed metrics still fall back to catalogue defaults.
        Assert.Equal(GanttCatalogues.MetricDefault("DelineatorLinePt"), request.DelineatorLinePt);
        Assert.Equal(GanttCatalogues.MetricDefault("LabelGapPt"), request.LabelGapPt);
    }

    /// <summary>
    /// A metric name is never read from the settings map, so editing a settings cell
    /// cannot move a metric the catalogue owns.
    /// </summary>
    /// <remarks>
    /// The defect was a lookup against the wrong table: the key was always absent, so
    /// the branch that consumed it was dead. This asserts the absence directly — the
    /// setting is supplied, and the emitted value is still the catalogue default. Under
    /// the old code this returned 0.5 from the fallback and would still have passed for
    /// <c>GridLinePt</c>, so the token chosen here is one whose old fallback differed
    /// from its catalogue default (<c>TitleBandHeightPt</c>: 14 against 24).
    /// </remarks>
    [Fact]
    public void A_metric_setting_is_not_read_from_the_settings_map()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string> { ["TitleBandHeightPt"] = "999", ["ChartPadding"] = "999" },
            StyleRegistry(),
            Grid(), new Dictionary<string, double>()
        );

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        Assert.Equal(GanttCatalogues.MetricDefault("TitleBandHeightPt"), outcome.Request!.TitleBandHeightPt);

        // ADR-0031 D1: this used to assert one ChartOuterPaddingPt figure on every
        // side. The live profile now pads per side -- measured rows top and bottom,
        // nothing on the left -- so the token survives only on the right, and the left
        // is asserted as the deliberate zero the owner asked for.
        Assert.Equal(GanttCatalogues.MetricDefault("ChartOuterPaddingPt"), outcome.Request.ChartPadding.RightPt);
        Assert.Equal(0, outcome.Request.ChartPadding.LeftPt);
    }

    /// <summary>
    /// The catalogue accessor itself refuses an unknown token name rather than
    /// inventing a value.
    /// </summary>
    /// <remarks>
    /// The positive test for the validator: a bad token name must produce the error
    /// path. Without it, a typo in one of the factory's token constants would resolve
    /// to nothing and the metric would silently disappear from the chart.
    /// </remarks>
    [Fact]
    public void An_unknown_metric_token_is_refused_by_the_catalogue()
    {
        Assert.Throws<ArgumentException>(() => GanttCatalogues.MetricDefault("NoSuchTokenPt"));
        Assert.False(GanttCatalogues.IsMetricToken("NoSuchTokenPt"));
        Assert.False(GanttCatalogues.IsMetricToken(null));
        Assert.True(GanttCatalogues.IsMetricToken("TitleBandHeightPt"));
    }

    /// <summary>
    /// Every setting key the factory reads is a key the configuration reader can
    /// actually return.
    /// </summary>
    /// <remarks>
    /// <para>
    /// <b>This is the test that would have caught the key-name mismatches.</b> The
    /// factory read <c>"DateFormat"</c> while the catalogue key is
    /// <c>DateDisplayFormat</c>, and read <c>"DelineatorStackGapPt"</c> while the
    /// metric token is <c>StackGapPt</c>. Both lookups always missed. Their tests
    /// passed because each injected the key straight into a hand-built dictionary,
    /// so the suite proved the factory honours a key it was handed — never that the
    /// workbook can hand it one.
    /// </para>
    /// <para>
    /// Asserting against <see cref="GanttCatalogues.Settings"/> closes that gap: a key
    /// that is not in the approved set is now a failing test rather than a silently
    /// dead branch. The <c>SizePreset</c> and <c>RangePaddingDays</c> keys were the
    /// two that were missing for a long time; they are now real catalogue settings,
    /// pinned by <see cref="The_size_preset_keys_are_now_catalogue_settings"/> rather
    /// than recorded as a known gap here.
    /// </para>
    /// </remarks>
    [Fact]
    public void Every_setting_key_the_factory_reads_exists_in_the_catalogue()
    {
        HashSet<string> approved = new(GanttCatalogues.Settings.Select(static setting => setting.Key), StringComparer.Ordinal);

        // The keys the factory reads as *settings*. Each was read by literal string in
        // the pre-fix code; DateFormat is listed because it is the name the factory
        // used and the catalogue does NOT carry it, so this assertion is what turns
        // the rename into a test failure rather than a silent behaviour change.
        string[] read =
        [
            "ChartTitle",
            "AlternateBanding",
            "TimeScale",
            "PeriodLabelFormat",
            "DateDisplayFormat",
        ];

        foreach (string key in read)
        {
            Assert.True(approved.Contains(key), $"The factory reads setting '{key}', which the catalogue does not define.");
        }

        // The retired spelling must be gone, or the guard above would still pass on a
        // rename that left the old name in place as a second, dead read.
        Assert.DoesNotContain("DateFormat", approved);
    }

    /// <summary>
    /// The two settings R4.7H and the plot-range padding need are now real catalogue
    /// keys, so the factory's reads of them can actually be satisfied.
    /// </summary>
    /// <remarks>
    /// <para>
    /// This test previously asserted the <em>opposite</em>: that <c>SizePreset</c> and
    /// <c>RangePaddingDays</c> were absent from the catalogue, which recorded a known
    /// gap so it could not be closed silently. The owner's ruling permitted the schema
    /// bump that adding a key requires, so the gap is closed and the assertion is
    /// inverted — the keys must now be present, or the factory reads them from a map
    /// that can never supply them and the presets fall back silently again.
    /// </para>
    /// <para>
    /// Both defaults are asserted, not just membership: a present key carrying a value
    /// the factory cannot parse would pass a membership check and still be dead.
    /// </para>
    /// </remarks>
    [Fact]
    public void The_size_preset_keys_are_now_catalogue_settings()
    {
        HashSet<string> approved = new(GanttCatalogues.Settings.Select(static setting => setting.Key), StringComparer.Ordinal);

        Assert.Contains("SizePreset", approved);
        Assert.Contains("RangePaddingDays", approved);

        // The stored defaults must be values the factory accepts: a preset key that
        // `SizePresets.ByKey` rejects would be rejected at render time on a freshly
        // initialised workbook.
        GanttSettingDefinition preset = GanttCatalogues.Settings.First(s => s.Key == "SizePreset");
        Assert.NotNull(SizePresets.ByKey(preset.DefaultValue));

        GanttSettingDefinition padding = GanttCatalogues.Settings.First(s => s.Key == "RangePaddingDays");
        Assert.True(
            int.TryParse(padding.DefaultValue, CultureInfo.InvariantCulture, out int days) && days >= 0,
            $"RangePaddingDays default '{padding.DefaultValue}' is not a non-negative integer."
        );
    }

    /// <summary>
    /// A live request carries a date-label style, so §23 start/finish dates are
    /// actually emitted (ADR-0032 D2).
    /// </summary>
    /// <remarks>
    /// <b>The regression this pins.</b> The factory never assigned
    /// <c>LabelStyle</c>, and <c>SceneBuilder</c> skips the ENTIRE date-label pass
    /// when it is null - with a bare <c>return</c>, not a warning. So every live
    /// activity bar rendered with no start or finish date and nothing in the scene
    /// recorded why. A delineator label kept appearing because it is built on a
    /// different path with its own metrics, which is precisely the reported symptom:
    /// "only delineator labels generate". Asserting the property is non-null is the
    /// narrowest statement of the fix; the test below asserts the consequence.
    /// </remarks>
    [Fact]
    public void The_live_request_carries_the_date_label_style()
    {
        SceneBuildRequestOutcome outcome = Create(Grid(), new Dictionary<string, double>());

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        Assert.NotNull(outcome.Request!.LabelStyle);
    }

    /// <summary>
    /// The label style carries the font family and size the scene MEASURED the label
    /// text with, so the host renders the font the box was sized for.
    /// </summary>
    /// <remarks>
    /// <para>
    /// <b>Found live, and my first diagnosis of it was wrong.</b> The reported symptom
    /// was that label text clipped and that the box did not hug the text. I first
    /// concluded the width formula was at fault and that the box could not be too
    /// narrow because <c>LabelPlanner</c> sizes it with
    /// <c>Math.Min(measured.WidthPt, width)</c>. That reasoning only holds if the
    /// MEASURED font is the RENDERED font, and it was not: <c>AptosTextMetrics</c>
    /// measured at 8pt while this style carried no <c>fontSizePt</c>, so
    /// <c>ExcelShapeWriter</c>'s <c>if (request.FontSizePt is { } size)</c> never ran,
    /// the host rendered its own default, and the box sized from the 8pt measurement
    /// could not contain the text actually drawn.
    /// </para>
    /// <para>
    /// The assertion is that both values equal the catalogue token, not that they are
    /// 8pt. A test pinning the literal would keep passing if the token and the
    /// measuring seam drifted apart again, which is the defect this one exists to stop.
    /// </para>
    /// </remarks>
    [Fact]
    public void The_live_label_style_carries_the_measured_font_family_and_size()
    {
        SceneBuildRequestOutcome outcome = Create(Grid(), new Dictionary<string, double>());

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        SceneStyle? labelStyle = outcome.Request!.LabelStyle;

        Assert.NotNull(labelStyle);
        Assert.Equal(GanttCatalogues.LabelFontFamily, labelStyle!.FontFamily);
        Assert.Equal(GanttCatalogues.LabelBodyFontSizePt, labelStyle.FontSizePt);
    }

    /// <summary>
    /// The measuring seam and the emitting style resolve the SAME size, which is the
    /// invariant the clipping defect actually broke.
    /// </summary>
    /// <remarks>
    /// The counterweight to the property assertion above, and the test that would have
    /// caught the defect at its source rather than at the style. Either value alone
    /// could be correct while the other drifted: a style carrying 11pt with an 8pt
    /// measuring seam still under-measures, and an 11pt seam with a null style still
    /// renders at the host default. Only the equality states the contract the renderer
    /// depends on — the box is sized from the same font the host draws.
    /// </remarks>
    [Fact]
    public void The_measuring_seam_and_the_label_style_agree_on_the_font_size()
    {
        var metrics = new AptosTextMetrics();

        SceneBuildRequestOutcome outcome = Create(Grid(), new Dictionary<string, double>());

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);

        double configuredFromSeam = metrics.FontSizePt;

        Assert.Equal(GanttCatalogues.LabelBodyFontSizePt, configuredFromSeam, precision: 10);
        Assert.Equal(outcome.Request!.LabelStyle!.FontSizePt!.Value, configuredFromSeam, precision: 10);
    }

    /// <summary>
    /// An unknown typography token is refused rather than defaulted, and a malformed
    /// point size is refused rather than becoming a zero-width box.
    /// </summary>
    /// <remarks>
    /// The positive cases for the two new validators in
    /// <see cref="GanttCatalogues.TypographyDefault"/> and
    /// <see cref="GanttCatalogues.TypographyDefaultText"/>, in the same commit as the
    /// validators. A defaulted value here would be a second authority that disagrees
    /// with the catalogue, which is the failure mode the whole change removes.
    /// </remarks>
    [Fact]
    public void An_unknown_or_malformed_typography_token_is_refused_rather_than_defaulted()
    {
        Assert.Throws<ArgumentNullException>(() => GanttCatalogues.TypographyDefault(null!));
        Assert.Throws<ArgumentException>(() => GanttCatalogues.TypographyDefault("NoSuchTokenPt"));

        // The catalogue's own values parse, which is what makes the two refusals above
        // refusals rather than a parser that rejects everything.
        Assert.Equal(8d, GanttCatalogues.LabelBodyFontSizePt);
        Assert.Equal("Aptos", GanttCatalogues.LabelFontFamily);
    }

    /// <summary>
    /// A built live scene emits the §23 start/finish date labels and reports no
    /// <c>DateLabelRefused</c> warning.
    /// </summary>
    /// <remarks>
    /// The counterweight to the property assertion above. <c>LabelStyle</c> could be
    /// non-null and still not produce labels - the builder also needs a measurable
    /// text metric, a resolvable position, and a style that survives the Inside/Outside
    /// split - so this asserts the OBSERVABLE outcome rather than the input. It is
    /// what would have caught the original defect, and it fails if a future change
    /// nulls the style again somewhere downstream of the factory.
    ///
    /// The row names <c>Both</c> explicitly: since R5.18m (owner ruling 2026-11-13) a
    /// blank cell resolves to the type default (<c>None</c>), so a fixture that wants
    /// §23 date labels on the scene must ask for them.
    /// </remarks>
    [Fact]
    public void A_built_live_scene_emits_date_labels_for_an_activity()
    {
        SceneBuildRequestOutcome outcome = new ExcelSceneBuildRequestFactory(Metrics()).Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19)) with { DateLabelPosition = GanttDateLabelPosition.Both }],
            new Dictionary<string, string>(),
            StyleRegistry(),
            Grid(),
            new Dictionary<string, double>());

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        SceneBuildOutcome built = SceneBuilder.TryBuild(outcome.Request!);

        Assert.True(built.Succeeded, "scene refused: " + built.Refusal);
        Assert.DoesNotContain(built.Result!.Scene.Warnings, w => w.Code == "DateLabelRefused");

        // Count only THIS ROW's date labels, not every text primitive in the scene.
        // The month and year band labels are SceneText too, so a scene that emitted
        // ZERO date labels would still satisfy ">= 2". A mutation that removed the
        // LabelStyle assignment proved exactly that: the property test failed and
        // this one passed. Chart-owned band labels are excluded by ownership kind.
        int dateLabels = built.Result.Scene.Primitives.OfType<SceneText>().Count(text => text.OwnerId.Kind == SceneOwnerKind.Row);

        Assert.True(
            dateLabels >= 2,
            $"Expected a start and a finish date label, but the scene emitted {dateLabels} row-owned text primitive(s)."
        );
    }

    /// <summary>A null collaborator is refused rather than dereferenced.</summary>
    [Fact]
    public void Null_inputs_are_refused()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        Assert.Throws<ArgumentNullException>(() => factory.Create(null!, new Dictionary<string, string>(), StyleRegistry(), Grid(), new Dictionary<string, double>()));
    }

    /// <summary>
    /// R5.2: the plot margin is resolved once from the Margin/MarginCm settings and
    /// subtracted twice from the width budget. This is the contract test for the
    /// factory's own reading of the two keys, not for the resolver's arithmetic
    /// (which is pinned in PlotGeometryResolverTests).
    /// </summary>
    [Fact]
    public void The_factory_subtracts_the_margin_twice_from_the_plot_width_budget()
    {
        // Narrow (0.635cm/side) vs Normal (1.78cm/side): the difference is exactly
        // 2 x (1.78 - 0.635)cm in points, because the margin rides on the RIGHT
        // chrome only and is applied to BOTH sides of the layout width.
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome narrow = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string> { ["Margin"] = "Narrow", ["MarginCm"] = "0.635" },
            StyleRegistry(),
            Grid(), new Dictionary<string, double>());
        SceneBuildRequestOutcome normal = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string> { ["Margin"] = "Normal", ["MarginCm"] = "1.78" },
            StyleRegistry(),
            Grid(), new Dictionary<string, double>());

        Assert.True(narrow.Succeeded, "refused: " + narrow.Message);
        Assert.True(normal.Succeeded, "refused: " + normal.Message);

        double differencePt = (1.78 - 0.635) * 10.0 * SizePresets.PointsPerMillimetre * 2;
        Assert.Equal(
            normal.Request!.PlotBounds!.Value.Width + differencePt,
            narrow.Request!.PlotBounds!.Value.Width,
            precision: 6);
    }

    /// <summary>
    /// The margin is horizontal only and never touches the measured text panel,
    /// so a user's column widths survive every margin choice (R4.7H D3).
    /// </summary>
    [Fact]
    public void The_measured_text_panel_width_is_unchanged_by_the_margin()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());
        PanelCellGrid grid = Grid(widthPt: 400);

        SceneBuildRequestOutcome outcome = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string> { ["Margin"] = "Wide", ["MarginCm"] = "2.54" },
            StyleRegistry(),
            grid, new Dictionary<string, double>());

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        Assert.Equal(grid.Columns[0].WidthPt, outcome.Request!.Grid!.Columns[0].WidthPt, precision: 6);
    }

    /// <summary>
    /// An absent or unknown margin falls back to the Windows "Normal" default,
    /// exactly as the catalogue default, so a workbook that never set a margin
    /// renders identically to a freshly initialised one.
    /// </summary>
    [Fact]
    public void An_absent_margin_falls_back_to_normal()
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());

        SceneBuildRequestOutcome absent = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string>(),
            StyleRegistry(),
            Grid(), new Dictionary<string, double>());
        SceneBuildRequestOutcome explicitNormal = factory.Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string> { ["Margin"] = "Normal", ["MarginCm"] = "1.78" },
            StyleRegistry(),
            Grid(), new Dictionary<string, double>());

        Assert.True(absent.Succeeded, "refused: " + absent.Message);
        Assert.True(explicitNormal.Succeeded, "refused: " + explicitNormal.Message);
        Assert.Equal(
            absent.Request!.PlotBounds!.Value.Width,
            explicitNormal.Request!.PlotBounds!.Value.Width,
            precision: 6);
    }

    /// <summary>
    /// R6.3: the export request pins the live-only members off, in code.
    /// </summary>
    /// <remarks>
    /// Owner ruling 2026-11-19: the export draws the data panel and reproduces the sheet
    /// row for row, so its lanes anchor to the same grid the panel is laid out from. The
    /// earlier rule pinned anchoring OFF because an export has no worksheet rows of its own;
    /// with the panel drawn, stacked lanes left every lane one row above its panel row.
    /// </remarks>
    [Fact]
    public void The_export_request_anchors_its_lanes_and_pins_the_export_profile()
    {
        SceneBuildRequestOutcome outcome = CreateExport(Grid(), new Dictionary<string, double>());

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        SceneBuildRequest request = outcome.Request!;

        Assert.True(request.AnchorLanesToRows);
        Assert.Equal(SceneCompositionProfile.EditableExport, request.Profile);
        Assert.False(request.AllowEmptyEvents);
        Assert.Null(request.Panel);

        // The export geometry rule, pinned from a measured live defect (2026-11-18):
        // composed from the live measured top the chart's bands landed at Y = -28 and
        // the host clamped every one to 0. An export composition starts at the origin,
        // pads uniformly, and leaves room for the bands above the plot.
        Assert.Equal(0, request.Grid!.OriginTopPt, precision: 6);
        Assert.Equal(0, request.Grid.OriginLeftPt, precision: 6);

        double chrome = GanttCatalogues.MetricDefault("ChartOuterPaddingPt");
        Assert.Equal(chrome, request.ChartPadding.LeftPt, precision: 6);
        Assert.Equal(chrome, request.ChartPadding.TopPt, precision: 6);
        Assert.Equal(chrome, request.ChartPadding.RightPt, precision: 6);
        Assert.Equal(chrome, request.ChartPadding.BottomPt, precision: 6);
        Assert.True(
            request.PlotBounds!.Value.Y > 0,
            "The export plot top must leave room for the bands drawn above it.");
    }

    /// <summary>The live request keeps its own pins, so the two modes cannot share one default.</summary>
    [Fact]
    public void The_live_request_keeps_its_anchoring_and_empty_table_fallback()
    {
        SceneBuildRequestOutcome outcome = new ExcelSceneBuildRequestFactory(Metrics()).Create(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string>(),
            StyleRegistry(),
            Grid(),
            new Dictionary<string, double>());

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        SceneBuildRequest request = outcome.Request!;

        Assert.True(request.AnchorLanesToRows);
        Assert.Equal(SceneCompositionProfile.LiveExcel, request.Profile);
        Assert.True(request.AllowEmptyEvents);
    }

    /// <summary>
    /// R6.1's export asymmetry: a chart-only empty composition reaches the scene builder's
    /// own <c>EmptyEvents</c> refusal rather than drawing the live calendar-year fallback.
    /// </summary>
    [Fact]
    public void An_empty_export_composition_reaches_the_scene_builders_empty_events_refusal()
    {
        SceneBuildRequestOutcome outcome = new ExcelSceneBuildRequestFactory(Metrics()).CreateExport(
            [],
            new Dictionary<string, string>(),
            StyleRegistry(),

            // The grid is the measured worksheet, which still exists with no body row;
            // the empty table is the event list, not the measurement.
            Grid(),
            new Dictionary<string, double>());

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);

        ExportBoundsOutcome resolution = ExportBoundsResolver.TryResolve(
            outcome.Request,
            panelTheme: null,
            ExportSelection.ChartOnly);

        Assert.False(resolution.Succeeded);
        Assert.Equal(ExportBoundsRefusal.SceneBuildRefused, resolution.Refusal);
        Assert.Equal(SceneBuilderRefusal.EmptyEvents, resolution.SceneRefusal);
    }

    /// <summary>
    /// R6.3: the export panel theme reads the table-appearance authority rather than
    /// restating a colour, a face, or a size.
    /// </summary>
    [Fact]
    public void The_export_panel_theme_reads_the_table_appearance_authority()
    {
        PanelTheme theme = ExportPanelTheme.Resolve();

        Assert.Equal(GanttTableAppearance.BodyFill, theme.BodyFill.FillColour);
        Assert.Equal(GanttTableAppearance.BodyTextColour, theme.BodyText.TextColour);
        Assert.Equal(GanttTableAppearance.FontFamily, theme.BodyText.FontFamily);
        Assert.Equal(GanttTableAppearance.BodyFontSizePt, theme.BodyText.FontSizePt);

        Assert.Equal(GanttTableAppearance.HeaderFill, theme.HeaderFill.FillColour);
        Assert.Equal(GanttTableAppearance.HeaderFontSizePt, theme.HeaderText.FontSizePt);
        Assert.Equal(GanttTableAppearance.HeaderIsBold, theme.HeaderText.Bold);
        Assert.Equal(GanttTableAppearance.HeaderTextColour, theme.HeaderText.TextColour);

        Assert.Equal(GanttTableAppearance.BorderColour, theme.Border.StrokeColour);
        Assert.Equal(GanttCatalogues.MetricDefault("MajorBoundaryPt"), theme.Border.OutlineWidthPt);
    }

    /// <summary>
    /// The copied panel's border takes the workbook's major-boundary width, so a themed chart
    /// and its copy carry one weight (owner ruling 2026-11-19; the former grid-line width was
    /// retired in ADR-0075 and the label-matched weight moved to `MajorBoundaryPt`).
    /// </summary>
    [Fact]
    public void The_export_panel_border_takes_the_workbooks_major_boundary_width()
    {
        PanelTheme themed = ExportPanelTheme.Resolve(
            new Dictionary<string, double> { ["MajorBoundaryPt"] = 1.5 });
        PanelTheme unusable = ExportPanelTheme.Resolve(
            new Dictionary<string, double> { ["MajorBoundaryPt"] = 0 });

        Assert.Equal(1.5, themed.Border.OutlineWidthPt!.Value, 6);
        Assert.Equal(GanttCatalogues.MetricDefault("MajorBoundaryPt"), unusable.Border.OutlineWidthPt!.Value, 6);
    }

    /// <summary>
    /// The export trims the live anchor row — so the plot-spanning shapes stop on the
    /// copied panel's last row instead of a few points below it — and no title reserves
    /// height above the plot, because the drawn title shares the year band's row
    /// (owner ruling 2026-11-19, superseding ADR-0068 D4).
    /// </summary>
    [Fact]
    public void The_export_request_trims_the_anchor_row_and_reserves_no_title_band()
    {
        PanelCellGrid grid = PanelCellGrid.TryCreate(
            [new PanelColumn("Id", 120)],
            [18.0],
            12.0,
            ["Id"],
            anchorRowHeightPt: 6).Grid!;
        ExcelSceneBuildRequestFactory factory = new(Metrics());
        GanttEvent[] events = [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))];

        SceneBuildRequestOutcome withoutTitle = factory.CreateExport(
            events,
            new Dictionary<string, string>(),
            StyleRegistry(),
            grid,
            new Dictionary<string, double>());
        SceneBuildRequestOutcome withTitle = factory.CreateExport(
            events,
            new Dictionary<string, string> { ["ChartTitle"] = "T" },
            StyleRegistry(),
            grid,
            new Dictionary<string, double>());

        Assert.True(withoutTitle.Succeeded, "Export request refused: " + withoutTitle.Refusal);
        Assert.True(withTitle.Succeeded, "Export request refused: " + withTitle.Refusal);

        SceneBuildRequest request = withoutTitle.Request!;

        // The export has no worksheet rows, so it does not overhang an anchor row.
        Assert.Equal(0, request.ChartAnchorRowHeightPt, 6);

        // ...and the bottom margin is the uniform outer padding, not padding + anchor.
        Assert.Equal(request.ChartPadding.TopPt, request.ChartPadding.BottomPt, 6);

        // The plot and the panel are one row set: their bottoms coincide.
        Assert.Equal(
            request.PlotBounds!.Value.Bottom,
            request.PlotBounds!.Value.Y + request.Grid!.TotalRowHeightPt,
            6);

        // A title adds no height above the plot: both requests place the plot at the same top.
        Assert.Equal(
            withoutTitle.Request!.PlotBounds!.Value.Y,
            withTitle.Request!.PlotBounds!.Value.Y,
            6);
    }

    /// <summary>
    /// The export plot spans the rows the panel reproduces — one per event — not every row the
    /// table measured, so the panel's bottom and the plot's bottom align (owner report
    /// 2026-11-19: a trailing row that yielded no event left the plot one row longer).
    /// </summary>
    [Fact]
    public void The_export_plot_spans_the_rows_the_panel_reproduces()
    {
        PanelCellGrid grid = PanelCellGrid.TryCreate(
            [new PanelColumn("Id", 120)],
            [20.0, 20.0],
            12.0,
            ["Id"]).Grid!;

        SceneBuildRequestOutcome outcome = CreateExport(grid, new Dictionary<string, double>());

        Assert.True(outcome.Succeeded, "refused: " + outcome.Message);
        Assert.Equal(20.0, outcome.Request!.PlotBounds!.Value.Height, 6);
    }

    /// <summary>
    /// The built export scene ends the plot on the panel's last row, so the copied chart
    /// and the copied table share a bottom edge (owner report 2026-11-19). This asserts
    /// the SCENE, not the request: the previous test proves the request's height, while a
    /// panel built from a different row set would still drift.
    /// </summary>
    [Fact]
    public void The_export_scene_ends_the_plot_on_the_panels_last_row()
    {
        PanelCellGrid grid = PanelCellGrid.TryCreate(
            [new PanelColumn("Id", 120)],
            [20.0, 20.0],
            12.0,
            ["Id"],
            anchorRowHeightPt: 6).Grid!;
        ExcelSceneBuildRequestFactory factory = new(Metrics());
        SceneBuildRequestOutcome request = factory.CreateExport(
            [
                Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19), rowNumber: 1),
                Event(new DateOnly(2024, 1, 22), new DateOnly(2024, 2, 2), rowNumber: 2),
            ],
            new Dictionary<string, string>(),
            StyleRegistry(),
            grid,
            new Dictionary<string, double>());
        Assert.True(request.Succeeded, "request refused: " + request.Message);

        ExportBoundsOutcome resolved = ExportBoundsResolver.TryResolve(
            request.Request,
            ExportPanelTheme.Resolve(),
            ExportSelection.TablePlusChart);
        Assert.True(resolved.Succeeded, "scene refused: " + resolved.Refusal + "/" + resolved.SceneRefusal);

        GanttScene scene = resolved.Scene!;
        double panelBottom = scene.Primitives
            .OfType<SceneRect>()
            .Where(rect => rect.PrimitiveId.Contains("panel-cell:", StringComparison.Ordinal))
            .Max(rect => rect.Bounds.Bottom);

        Assert.Equal(scene.PlotBounds.Bottom, panelBottom, 6);

        // No plot-spanning band or grid line reaches below that shared edge...
        Assert.All(
            scene.Primitives.OfType<SceneRect>().Where(rect => rect.PrimitiveId.StartsWith("chart:band:", StringComparison.Ordinal)),
            rect => Assert.True(rect.Bounds.Bottom <= scene.PlotBounds.Bottom + 1e-6, rect.PrimitiveId));
        Assert.All(
            scene.Primitives.OfType<SceneLine>().Where(line => line.PrimitiveId.StartsWith("chart:grid:", StringComparison.Ordinal)),
            line => Assert.True(line.To.Y <= scene.PlotBounds.Bottom + 1e-6, line.PrimitiveId));

        // ...and there is no anchor-row closing line, because the export has no anchor row.
        Assert.DoesNotContain(
            scene.Primitives,
            primitive => string.Equals(primitive.PrimitiveId, "chart:plot-closing", StringComparison.Ordinal));

        // The plot's own bottom border is what closes the copy on that shared edge: without
        // it the copied plot had no bottom rule at all once the anchor row stopped being
        // carried across (owner report 2026-11-19).
        SceneLine plotBottom = Assert.Single(
            scene.Primitives.OfType<SceneLine>(),
            line => string.Equals(line.PrimitiveId, "chart:plot:bottom", StringComparison.Ordinal));
        Assert.Equal(scene.PlotBounds.Bottom, plotBottom.From!.Y, 6);
        Assert.Equal(scene.PlotBounds.Left, plotBottom.From.X, 6);
        Assert.Equal(scene.PlotBounds.Right, plotBottom.To!.X, 6);
    }

    /// <summary>Builds an export request over one event and the supplied measured grid.</summary>
    private static SceneBuildRequestOutcome CreateExport(
        PanelCellGrid grid,
        IReadOnlyDictionary<string, double> themedMetrics)
    {
        ExcelSceneBuildRequestFactory factory = new(Metrics());
        return factory.CreateExport(
            [Event(new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19))],
            new Dictionary<string, string>(),
            StyleRegistry(),
            grid,
            themedMetrics);
    }

    /// <summary>A registry with the one style the fixture events reference.</summary>
    private static GanttStyleRegistry StyleRegistry() =>
        new([
            new GanttStyleDefinition(
                "AsPlannedActivity",
                new HashSet<GanttLabelPosition> { GanttLabelPosition.Inside },
                EntityColourCapability.Fill | EntityColourCapability.Stroke,
                DefaultLabelPosition: GanttLabelPosition.Inside,
                FillColour: "#DDEBF7",
                StrokeColour: "#2E75B6",
                TextColour: "#000000",
                HatchPattern: GanttHatchPattern.None,
                StandardOutlinePt: 1,
                ActivityHeightPt: 12
            ),
        ]);
}
