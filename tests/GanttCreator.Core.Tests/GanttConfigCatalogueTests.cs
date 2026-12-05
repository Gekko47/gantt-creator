using System.Globalization;
using GanttCreator.Core;
using Xunit;

namespace GanttCreator.Core.Tests;

/// <summary>
/// Contract tests for the code-owned configuration catalogue (work item
/// R2.7, ADR-0007, and ADR-0014). The count pins (23/21/6/16/15/12) and the pinned
/// catalogue hash detect any entity-guide drift: the guide remains
/// authoritative, so a changed token is a guide change first and then a
/// deliberate test update in the same commit. Every constructor guard has a
/// positive test that constructs the bad input and asserts the exact
/// exception (AGENTS.md validator rule).
/// </summary>
public class GanttConfigCatalogueTests
{
    // ------------------------------------------------------------------
    // Count pins (entity-guide revision 3, 2026-09-21)
    // ------------------------------------------------------------------

    [Fact]
    public void Metrics_contains_exactly_the_23_entity_guide_tokens() =>
        // R4.7C retired CriticalLinePt (ADR-0027 D4) and renamed LaneHeightPt to
        // GanttRowHeightPt (ADR-0026 D1). A rename keeps the count; the retirement
        // is what took it from 23 to 22.
        // ADR-0031 D2 added ChartPaddingRowHeightPt -- the height of the worksheet
        // rows that form the chart's top and bottom margins -- taking 22 to 23. It
        // is a NEW token rather than a reuse of YearBandHeightPt because a padding
        // row is empty breathing room and a band is drawn content; a user who wants
        // a taller margin should not have to resize the year header to get it.
        // ADR-0035 D1 RETIRED MaximumExternalLabelWidthPt, taking 23 back to 22. It
        // was an absolute cap that truncated a description while the gap beside it
        // was wide enough to hold the text whole; the owner ruled that available
        // space is the only limit. Retiring it rather than raising its ceiling is
        // what makes the defect unrepresentable rather than merely moved.
        // ADR-0037 D1 added PlotBandHeaderOverlapPt, taking 22 to 23. It is the
        // sub-row amount the plot-spanning shapes extend up into the header row so
        // Excel's cell anchoring makes them STRETCH when a row is added at the top,
        // which a top-edge exactly on the header/body boundary does not.
        // ADR-0038 D1 added ChartAnchorRowHeightPt, taking 23 to 24. It is the height of
        // the reserved anchor row below the body that the plot-spanning shapes paint
        // through so Excel's cell anchoring STRETCHES them on a bottom insert, where a
        // sub-row overlap into the header could not.
        // ADR-0041's 2026-11-20 amendment added PeriodLabelReferencePlotWidthPt, taking
        // 24 to 25. It is the plot width a period label's fit is judged against, so the
        // visible column set stops deciding whether every period label exists.
        // R11.2 RETIRED GridLinePt (owner ruling 2026-11-27), taking 25 back to 24: the
        // plot draws no interior lines, so the metric had no consumer left.
        Assert.Equal(24, GanttCatalogues.Metrics.Count);

    /// <summary>
    /// Every contract anchor must leave at least one blank row between the
    /// previous table's full extent and the next anchor cell.
    /// </summary>
    /// <remarks>
    /// <b>The regression this pins (live defect 2026-10-09).</b>
    /// <c>ExcelConfigCatalogueWriter.WriteOrReplaceTable</c> writes a
    /// table's cell values BEFORE creating the ListObject (so a refused add
    /// leaves clearable cells for the rollback). When those values land in
    /// cells directly adjacent to an existing table, Excel's table
    /// auto-expand claims them into that table before the new
    /// <c>ListObjects.Add</c> runs, and the add is refused with "A table
    /// can't overlap another table". R5.2 added the Margin and MarginCm
    /// settings, growing tblGanttSettings from 17 to 19 keys: its extent
    /// reached row 89, making the then-anchor A90 directly adjacent, and
    /// every live Initialise began failing (observed on a fresh fixture
    /// workbook and on the user's F5 runs alike; reproduced by probe:
    /// tblGanttSettings reads A70:B89 after its own add but A70:B94 by the
    /// time the config add is attempted). The blank row is the buffer that
    /// makes auto-expand impossible; this test ties the anchors to the
    /// code-owned catalogue sizes so the next catalogue addition can never
    /// silently consume it again. With ConfigAnchor at A90 this test fails.
    /// </remarks>
    [Fact]
    public void The_contract_anchors_leave_a_blank_row_between_table_extents()
    {
        (string Name, string Anchor, int DataRows)[] tables =
        [
            (GanttCatalogues.TypesTableName, GanttCatalogues.TypesAnchor, GanttCatalogues.TypeRows.Count),
            (GanttCatalogues.StylesTableName, GanttCatalogues.StylesAnchor, GanttCatalogues.StylePresets.Count),
            (GanttCatalogues.MetricsTableName, GanttCatalogues.MetricsAnchor, GanttCatalogues.Metrics.Count),
            (GanttCatalogues.SettingsTableName, GanttCatalogues.SettingsAnchor, GanttCatalogues.Settings.Count),

            // BuildConfigRows emits exactly four rows (schema version,
            // catalogue hash, workbook ID, add-in version); a fifth would
            // need its own line here, which is the point of the pin.
            (GanttCatalogues.ConfigTableName, GanttCatalogues.ConfigAnchor, 4),
        ];

        for (var index = 1; index < tables.Length; index++)
        {
            // The extent's last row: anchor row plus header plus data, minus one.
            var previousEndRow = AnchorRow(tables[index - 1].Anchor) + tables[index - 1].DataRows;
            var blankRows = AnchorRow(tables[index].Anchor) - previousEndRow - 1;
            Assert.True(
                blankRows >= 1,
                $"{tables[index].Name} at {tables[index].Anchor} is adjacent to {tables[index - 1].Name}, "
                + $"whose extent ends at row {previousEndRow}: Excel table auto-expand would claim the new "
                + "table's cells before its add, refusing the write. Leave at least one blank row.");
        }
    }

    /// <summary>
    /// Parses the one-based row from an A1-style anchor (any column letters,
    /// culture-invariant digits) for the blank-row invariant.
    /// </summary>
    /// <param name="anchor">The anchor address, e.g. <c>"A92"</c>.</param>
    /// <returns>The anchor's row number.</returns>
    private static int AnchorRow(string anchor)
    {
        var start = anchor.Length;
        while (start > 0 && char.IsAsciiDigit(anchor[start - 1]))
        {
            start--;
        }

        return int.Parse(anchor[start..], CultureInfo.InvariantCulture);
    }

    /// <summary>
    /// The overlap must be sub-row, or it becomes visible rather than structural.
    /// </summary>
    /// <remarks>
    /// The whole mechanism depends on the overlap being large enough to resolve
    /// <c>TopLeftCell</c> to the header row but far too small to be seen. A value at
    /// or above a body row's height would paint over the header whenever the header's
    /// own z-layer did not cover it, and the ceiling of 4pt is what makes that
    /// unreachable through configuration rather than merely unlikely.
    /// </remarks>
    [Fact]
    public void The_plot_band_header_overlap_is_sub_row()
    {
        GanttMetricToken token = Assert.Single(
            GanttCatalogues.Metrics,
            candidate => string.Equals(candidate.Name, "PlotBandHeaderOverlapPt", StringComparison.Ordinal));

        Assert.Equal(0.5, token.DefaultValue);
        Assert.Equal(0, token.Minimum);
        Assert.True(
            token.Maximum < GanttCatalogues.MetricDefault("GanttRowHeightPt"),
            "The overlap must stay below one body row, or it stops being invisible.");
    }

    /// <summary>
    /// The retired cap must be <b>absent</b>, not merely unused.
    /// </summary>
    /// <remarks>
    /// <para>
    /// A count pin alone would still pass if the token were re-added alongside
    /// another removal, and a commented-out <c>Math.Min</c> would still pass every
    /// geometry assertion while the defect returned. This asserts the two facts that
    /// together make ADR-0035 D1 durable: the token is not in the catalogue, and the
    /// layout request exposes no property that could reintroduce it.
    /// </para>
    /// <para>
    /// This is a positive test for the retirement (AGENTS.md validator rule): it
    /// constructs the lookup the old code performed and asserts it now fails.
    /// </para>
    /// </remarks>
    [Fact]
    public void The_retired_maximum_external_label_width_token_is_absent()
    {
        Assert.DoesNotContain(
            GanttCatalogues.Metrics,
            token => string.Equals(token.Name, "MaximumExternalLabelWidthPt", StringComparison.Ordinal));
        Assert.False(GanttCatalogues.IsMetricToken("MaximumExternalLabelWidthPt"));
        Assert.Throws<ArgumentException>(() => GanttCatalogues.MetricDefault("MaximumExternalLabelWidthPt"));
        Assert.Null(typeof(Core.Scene.SceneBuildRequest).GetProperty("MaximumExternalLabelWidthPt"));
    }

    [Fact]
    public void The_reserved_below_the_body_strip_totals_the_chrome_margin_it_replaced()
    {
        // ADR-0031 D2: the padding ROWS exist to replace the 6pt sub-row sliver of
        // chart chrome with something the user can see. The strip below the body must
        // therefore still be the SAME 6pt the chrome was -- a taller total would be a
        // second, unrequested change to how much breathing room the chart has, wearing
        // the costume of a structural one. The owner corrected an 18pt default to 6pt
        // on exactly this point.
        //
        // ADR-0038 D4 changed the SHAPE of the strip, not its size. It is now two rows
        // -- the anchor row and the padding row -- so the invariant is the SUM, not
        // either token alone. Asserting the padding token against the chrome margin
        // directly would now fail by 0.25pt, which is the arithmetic being corrected
        // here rather than a regression.
        double total =
            GanttCatalogues.MetricDefault("ChartAnchorRowHeightPt")
            + GanttCatalogues.MetricDefault("ChartPaddingRowHeightPt");
        Assert.Equal(GanttCatalogues.MetricDefault("ChartOuterPaddingPt"), total, 6);

        // The two rows are deliberately DISTINCT. An anchor row as tall as the padding
        // row would be a visible strip of blank sheet rather than a sub-row anchor, so
        // this is a relationship rather than a restatement of the sum above.
        Assert.NotEqual(
            GanttCatalogues.MetricDefault("ChartAnchorRowHeightPt"),
            GanttCatalogues.MetricDefault("ChartPaddingRowHeightPt"));

        // A zero is still legal on BOTH, so the margin can be collapsed entirely: each
        // token's minimum is 0 rather than some positive floor.
        GanttMetricToken padding = GanttCatalogues.Metrics
            .First(token => token.Name == "ChartPaddingRowHeightPt");
        Assert.Equal(0d, padding.Minimum);
        Assert.Equal(
            0d,
            GanttCatalogues.Metrics
                .First(token => token.Name == "ChartAnchorRowHeightPt").Minimum);
    }

    /// <summary>
    /// The anchor row must stay sub-row, or it becomes a visible strip of sheet
    /// rather than an invisible anchor (ADR-0038 D1).
    /// </summary>
    /// <remarks>
    /// The ceiling is what makes that structural rather than conventional: it cannot
    /// reach one body row (18pt) even if a user configures it there. The 4pt ceiling
    /// matches the header overlap's for the same reason -- both exist only to resolve a
    /// cell anchor, never to be seen.
    /// </remarks>
    [Fact]
    public void The_anchor_row_height_is_sub_row()
    {
        GanttMetricToken token = Assert.Single(
            GanttCatalogues.Metrics,
            candidate => string.Equals(candidate.Name, "ChartAnchorRowHeightPt", StringComparison.Ordinal));

        // 0.25 is what the live probe measured Excel honouring EXACTLY (read back as
        // written), and it is the value that keeps the reserved strip at 6pt alongside
        // the reduced padding row (D4).
        Assert.Equal(0.25, token.DefaultValue);
        Assert.Equal(0, token.Minimum);
        Assert.True(
            token.Maximum < GanttCatalogues.MetricDefault("GanttRowHeightPt"),
            "The anchor row must stay below one body row, or it stops being invisible.");
    }

    [Fact]
    public void Colours_contains_exactly_the_22_entity_guide_tokens() =>
        // R4.7C added CriticalFill (ADR-0027 D2), taking 21 to 22.
        Assert.Equal(22, GanttCatalogues.Colours.Count);

    [Fact]
    public void Warning_fill_property_is_the_catalogued_warning_token() =>
        Assert.Equal(
            GanttCatalogues.Colours.Single(token => token.Name == "WarningFill").HexValue,
            GanttCatalogues.WarningFill.ToString());

    [Fact]
    public void CriticalLinePt_is_absent_from_the_catalogue()
    {
        // ADR-0027 D4 retires the token. A leftover entry would keep materialising
        // a row on the VeryHidden sheet that nothing consumes, and would leave the
        // CriticalInterval preset resolving a thickness the scene no longer uses.
        Assert.DoesNotContain(GanttCatalogues.Metrics, metric => metric.Name == "CriticalLinePt");
    }

    [Fact]
    public void LaneHeightPt_is_absent_and_replaced_by_GanttRowHeightPt()
    {
        // ADR-0026 D1: one normal-row metric is the authority for both the Excel
        // row height and the Core lane height. Keeping both would restore the
        // two-authority ambiguity ADR-0023 removed for panel bounds.
        Assert.DoesNotContain(GanttCatalogues.Metrics, metric => metric.Name == "LaneHeightPt");

        GanttMetricToken rowHeight = Assert.Single(
            GanttCatalogues.Metrics,
            metric => metric.Name == "GanttRowHeightPt");
        Assert.Equal(18, rowHeight.DefaultValue);
        Assert.True(rowHeight.Minimum > 0);
        Assert.True(rowHeight.Maximum >= rowHeight.DefaultValue);
    }

    [Fact]
    public void CriticalFill_is_present_with_the_specified_red()
    {
        // ADR-0027 D2: same value as CriticalStroke, different role, so the
        // catalogue never carries a stroke token used as a fill.
        GanttColourToken fill = Assert.Single(
            GanttCatalogues.Colours,
            token => token.Name == "CriticalFill");
        Assert.Equal("#FF0000", fill.HexValue);

        GanttColourToken stroke = Assert.Single(
            GanttCatalogues.Colours,
            token => token.Name == "CriticalStroke");
        Assert.Equal(stroke.HexValue, fill.HexValue);
    }

    [Fact]
    public void The_critical_interval_preset_fills_with_CriticalFill_and_carries_no_line_thickness()
    {
        // The preset must resolve: an unknown metric token throws at resolution
        // time, so retiring CriticalLinePt and leaving the preset referencing it
        // would be a runtime failure rather than a compile error.
        GanttStylePreset critical = GanttCatalogues.GetPreset("CriticalInterval");
        Assert.Equal("#FF0000", critical.FillColour);
        Assert.Equal(0, critical.StandardOutlinePt);
        Assert.Equal(8, critical.ActivityHeightPt);
    }

    [Fact]
    public void Typography_contains_exactly_the_6_entity_guide_tokens() =>
        Assert.Equal(6, GanttCatalogues.Typography.Count);

    [Fact]
    public void TypeRows_contains_exactly_the_17_catalogue_entries() =>
        Assert.Equal(17, GanttCatalogues.TypeRows.Count);

    [Fact]
    public void StylePresets_contains_one_row_per_non_empty_DefaultStyleKey()
    {
        var expected = EntityTypeCatalog.Entries
            .Where(entry => entry.DefaultStyleKey.Length > 0)
            .Select(entry => entry.DefaultStyleKey)
            .ToArray();
        Assert.Equal(17, expected.Length);
        Assert.Equal(
            expected,
            GanttCatalogues.StylePresets.Select(preset => preset.StyleKey).ToArray());
    }

    [Fact]
    public void Every_chart_chrome_colour_default_equals_its_approved_token_value()
    {
        // The single-authority pin for R5.6a's chart-chrome colours. The
        // setting's default and the colour token's value are two places the
        // same colour could be written; this test fails the moment they
        // disagree, so a token edited without its setting (or the reverse)
        // cannot ship.
        foreach (GanttChartChromeRole role in GanttChartChrome.Roles)
        {
            string key = GanttChartChrome.SettingKeyFor(role);
            GanttSettingDefinition setting = GanttCatalogues.Settings.Single(
                candidate => candidate.Key == key);

            Assert.Equal(
                GanttChartChrome.DefaultHexFor(role),
                setting.DefaultValue);
            Assert.Equal(
                GanttChartChrome.DefaultHexFor(role),
                GanttCatalogues.Colours
                    .Single(token => token.Name == GanttChartChrome.TokenNameFor(role))
                    .HexValue);
        }
    }

    [Fact]
    public void Every_chart_chrome_colour_key_is_a_distinct_setting()
    {
        // Two roles sharing a key would make one colour unreachable and let
        // an edit to one silently rewrite the other.
        var keys = GanttChartChrome.Roles
            .Select(GanttChartChrome.SettingKeyFor)
            .ToArray();

        Assert.Equal(keys.Length, keys.Distinct(StringComparer.Ordinal).Count());
        foreach (string key in keys)
        {
            Assert.Contains(GanttCatalogues.Settings, setting => setting.Key == key);
            Assert.True(GanttChartChrome.IsColourSettingKey(key));
        }
    }

    [Fact]
    public void Settings_contains_exactly_the_32_approved_keys()
    {
        // R5.6a added the six chart-chrome colour keys (schema version 20),
        // taking 19 to 25. ADR-0055 added ProtectGanttSheet (schema version
        // 22), taking 25 to 26. R5.18h added HiddenColumns (schema version 24),
        // taking 26 to 27. R5.20 added AutoRefreshEnabled (schema version 25),
        // taking 27 to 28. R8.8 added PngExportTarget and LastPngExportFolder
        // (schema version 28), taking 28 to 30. R8.9 added SizeWidthCm and
        // SizeHeightCm (schema version 29), taking 30 to 32. R11.2 retired
        // ShowMinorGrid, ShowMajorGrid and MinorGridColour (schema version 30),
        // taking 32 back to 29: the plot draws no interior lines and the controls had
        // no consumer left. R5.25 added DurationMode, WorkingDays and
        // WorkingHolidays (schema version 33), taking 29 back to 32.
        Assert.Equal(32, GanttCatalogues.Settings.Count);
        Assert.Equal(
            SettingsKeys,
            GanttCatalogues.Settings.Select(setting => setting.Key).ToArray());
    }

    /// <summary>The approved setting keys, in contract order.</summary>
    private static readonly string[] SettingsKeys =
    [
        "ChartTitle",
        "ShowTitle",
        "TimeScale",
        "PeriodLabelFormat",
        "LegendPosition",
        "ExportIncludeDataPanel",
        "ExportIncludeLegend",
        "PlotStartMode",
        "PlotFinishMode",
        "PlotStartDate",
        "PlotFinishDate",
        "AlternateBanding",
        "DateDisplayFormat",
        "SizePreset",
        "RangePaddingDays",
        "Margin",
        "MarginCm",
        "ChartBackgroundColour",
        "AlternateBandColour",
        "MajorGridColour",
        "YearHeaderColour",
        "PeriodHeaderColour",
        "ProtectGanttSheet",
        "HiddenColumns",
        "AutoRefreshEnabled",
        "PngExportTarget",
        "LastPngExportFolder",
        "SizeWidthCm",
        "SizeHeightCm",
        "DurationMode",
        "WorkingDays",
        "WorkingHolidays",
    ];

    [Fact]
    public void Chart_settings_have_the_approved_defaults_and_compatibility_matrix()
    {
        Assert.Equal("Gantt Chart", GanttCatalogues.Settings.Single(setting => setting.Key == "ChartTitle").DefaultValue);
        Assert.Equal("MMM", GanttCatalogues.Settings.Single(setting => setting.Key == "PeriodLabelFormat").DefaultValue);

        Assert.True(GanttChartSettings.TryParseTimeScale("Month", out GanttTimeScale month));
        Assert.True(GanttChartSettings.TryParsePeriodLabelFormat("MMM", out GanttPeriodLabelFormat mmm));
        Assert.True(GanttChartSettings.IsCompatible(month, mmm));
        Assert.True(GanttChartSettings.TryParseTimeScale("Quarter", out GanttTimeScale quarter));
        Assert.True(GanttChartSettings.TryParsePeriodLabelFormat("Quarter", out GanttPeriodLabelFormat quarterFormat));
        Assert.True(GanttChartSettings.IsCompatible(quarter, quarterFormat));
        Assert.True(GanttChartSettings.TryParseTimeScale("Week", out GanttTimeScale week));
        Assert.True(GanttChartSettings.TryParsePeriodLabelFormat("Week", out GanttPeriodLabelFormat weekFormat));
        Assert.True(GanttChartSettings.IsCompatible(week, weekFormat));

        // The Year scale was removed (R5.2): the upper band is fixed as the year, so
        // a Year lower band would duplicate it. A stored "Year" is now refused rather
        // than silently coerced, and it is no longer compatible with any format.
        Assert.False(GanttChartSettings.TryParseTimeScale("Year", out _));
        Assert.False(GanttChartSettings.TryParsePeriodLabelFormat("Year", out _));
    }

    [Theory]
    [InlineData("Day")]
    [InlineData("month")]
    [InlineData("")]
    public void Chart_settings_reject_unknown_time_scales(string text)
    {
        Assert.False(GanttChartSettings.TryParseTimeScale(text, out _));
    }

    [Theory]
    [InlineData("MMM ")]
    [InlineData("mMM")]
    [InlineData("")]
    public void Chart_settings_reject_unknown_period_formats(string text)
    {
        Assert.False(GanttChartSettings.TryParsePeriodLabelFormat(text, out _));
    }

    [Fact]
    public void Chart_settings_reject_incompatible_scale_and_format_pairs()
    {
        Assert.False(GanttChartSettings.IsCompatible(GanttTimeScale.Month, GanttPeriodLabelFormat.Quarter));
        Assert.False(GanttChartSettings.IsCompatible(GanttTimeScale.Quarter, GanttPeriodLabelFormat.MM));
        Assert.False(GanttChartSettings.IsCompatible(GanttTimeScale.Week, GanttPeriodLabelFormat.MMM));
    }

    // ------------------------------------------------------------------
    // Range and format pins
    // ------------------------------------------------------------------

    [Fact]
    public void Every_metric_default_lies_within_its_range_and_the_range_is_ordered()
    {
        foreach (GanttMetricToken metric in GanttCatalogues.Metrics)
        {
            Assert.True(metric.Minimum <= metric.Maximum, metric.Name);
            Assert.InRange(metric.DefaultValue, metric.Minimum, metric.Maximum);
        }
    }

    [Fact]
    public void Every_colour_value_is_uppercase_rrggbb()
    {
        foreach (GanttColourToken colour in GanttCatalogues.Colours)
        {
            Assert.True(GanttColourToken.IsValidHex(colour.HexValue), colour.Name);
        }
    }

    [Fact]
    public void Token_names_are_unique_within_each_catalogue()
    {
        Assert.Equal(
            GanttCatalogues.Metrics.Count,
            GanttCatalogues.Metrics.Select(metric => metric.Name).Distinct(StringComparer.Ordinal).Count());
        Assert.Equal(
            GanttCatalogues.Colours.Count,
            GanttCatalogues.Colours.Select(colour => colour.Name).Distinct(StringComparer.Ordinal).Count());
        Assert.Equal(
            GanttCatalogues.Typography.Count,
            GanttCatalogues.Typography.Select(token => token.Name).Distinct(StringComparer.Ordinal).Count());
    }

    [Fact]
    public void TypeRows_pin_each_DisplayName_and_DefaultStyleKey_pair_against_the_catalogue()
    {
        Assert.Equal(
            EntityTypeCatalog.Entries.Select(entry => (entry.DisplayName, entry.DefaultStyleKey)).ToArray(),
            GanttCatalogues.TypeRows.Select(row => (row.DisplayName, row.DefaultStyleKey)).ToArray());
    }

    [Fact]
    public void TypeRows_project_the_catalogue_contract_metadata_exactly()
    {
        for (var index = 0; index < EntityTypeCatalog.Entries.Count; index++)
        {
            EntityTypeDefinition entry = EntityTypeCatalog.Entries[index];
            GanttTypeCatalogueRow row = GanttCatalogues.TypeRows[index];
            Assert.Equal(entry.Type.ToString(), row.TypeName);
            Assert.Equal(entry.Kind.ToString(), row.Kind);
            Assert.Equal(entry.DateMode.ToString(), row.DateMode);
            Assert.Equal(entry.RequiresStyleKey ? "TRUE" : "FALSE", row.RequiresStyleKey);
        }
    }

    [Fact]
    public void Representative_style_presets_resolve_the_entity_guide_token_defaults()
    {
        // As-built activity: ActualFill / ActualOutline (guide §16 default style).
        GanttStylePreset asBuilt = GanttCatalogues.GetPreset("AsBuiltActivity");
        Assert.Equal("#00B0F0", asBuilt.FillColour);
        Assert.Equal("#0070C0", asBuilt.StrokeColour);
        Assert.Equal(GanttHatchPattern.None, asBuilt.HatchPattern);
        Assert.Equal(8, asBuilt.ActivityHeightPt);
        Assert.Equal(0.75, asBuilt.StandardOutlinePt);
        Assert.Equal(0, asBuilt.MilestoneSizePt);

        // Delay event: DelayFill / CriticalOutline with DelayText.
        GanttStylePreset delay = GanttCatalogues.GetPreset("DelayEvent");
        Assert.Equal("#FF0000", delay.FillColour);
        Assert.Equal("#C00000", delay.StrokeColour);
        Assert.Equal("#FFFFFF", delay.TextColour);

        // Procurement: forward diagonal hatch on the planned colours.
        GanttStylePreset procurement = GanttCatalogues.GetPreset("AsPlannedProcurement");
        Assert.Equal("#92D050", procurement.FillColour);
        Assert.Equal(GanttHatchPattern.ForwardDiagonal, procurement.HatchPattern);
        Assert.Equal(4, procurement.HatchPitchPt);
        Assert.Equal(0.5, procurement.HatchLinePt);

        // Critical milestone: CriticalStroke / CriticalOutline (guide §21).
        GanttStylePreset criticalMilestone = GanttCatalogues.GetPreset("CriticalMilestone");
        Assert.Equal("#FF0000", criticalMilestone.FillColour);
        Assert.Equal("#C00000", criticalMilestone.StrokeColour);
        Assert.Equal(8, criticalMilestone.MilestoneSizePt);

        // Delineator: stroke only, full height (no height token).
        GanttStylePreset delineator = GanttCatalogues.GetPreset("DefaultDelineator");
        Assert.Equal(string.Empty, delineator.FillColour);
        Assert.Equal("#404040", delineator.StrokeColour);
        Assert.Equal(0.75, delineator.StandardOutlinePt);
        Assert.Equal(0, delineator.ActivityHeightPt);

        // Splitter: fill band only.
        GanttStylePreset splitter = GanttCatalogues.GetPreset("Splitter");
        Assert.Equal("#FFE699", splitter.FillColour);
        Assert.Equal(string.Empty, splitter.StrokeColour);
        Assert.Equal(18, splitter.ActivityHeightPt);
    }
    [Fact]
    public void Style_presets_project_label_and_colour_capabilities_from_the_type_catalogue()
    {
        GanttStylePreset splitter = GanttCatalogues.GetPreset("Splitter");
        Assert.Equal(GanttLabelPosition.PlotCentre, splitter.DefaultLabelPosition);
        Assert.Equal(EntityColourCapability.Fill, splitter.ColourCapability);

        GanttStylePreset spacer = GanttCatalogues.GetPreset("Spacer");
        Assert.Equal(GanttLabelPosition.None, spacer.DefaultLabelPosition);
        Assert.Equal(EntityColourCapability.None, spacer.ColourCapability);

        GanttStylePreset critical = GanttCatalogues.GetPreset("CriticalInterval");
        Assert.Equal(GanttLabelPosition.None, critical.DefaultLabelPosition);
        Assert.Equal(EntityColourCapability.Fill | EntityColourCapability.Stroke, critical.ColourCapability);

        GanttStylePreset delay = GanttCatalogues.GetPreset("DelayEvent");
        Assert.Equal(GanttLabelPosition.Inside, delay.DefaultLabelPosition);

        GanttStylePreset procurement = GanttCatalogues.GetPreset("AsPlannedProcurement");
        Assert.Equal(
            EntityColourCapability.Hatch | EntityColourCapability.Stroke,
            procurement.ColourCapability);
        Assert.Contains(GanttLabelPosition.Inside, procurement.AllowedLabelPositions);

        GanttStylePreset milestone = GanttCatalogues.GetPreset("AsBuiltMilestone");
        Assert.Equal(GanttLabelPosition.Auto, milestone.DefaultLabelPosition);
        Assert.DoesNotContain(GanttLabelPosition.Inside, milestone.AllowedLabelPositions);
    }



    // ------------------------------------------------------------------
    // Catalogue hash (ADR-0007 D6)
    // ------------------------------------------------------------------

    [Fact]
    public void The_catalogue_hash_is_64_lowercase_hex_characters()
    {
        var hash = GanttCatalogues.ComputeCatalogueHash();
        Assert.Equal(64, hash.Length);
        Assert.All(hash.ToCharArray(), c => Assert.True(
            c is (>= '0' and <= '9') or (>= 'a' and <= 'f'),
            $"Hash character '{c}' is not lowercase hex."));
    }

    [Fact]
    public void The_catalogue_hash_is_deterministic_across_calls() =>
        Assert.Equal(GanttCatalogues.ComputeCatalogueHash(), GanttCatalogues.ComputeCatalogueHash());

    [Fact]
    public void The_catalogue_hash_is_stable_across_host_cultures()
    {
        var reference = GanttCatalogues.ComputeCatalogueHash();
        foreach (var cultureName in new[] { "tr-TR", "de-DE" })
        {
            var culture = new CultureInfo(cultureName);
            CultureInfo original = CultureInfo.CurrentCulture;
            CultureInfo originalUi = CultureInfo.CurrentUICulture;
            try
            {
                CultureInfo.CurrentCulture = culture;
                CultureInfo.CurrentUICulture = culture;
                Assert.Equal(reference, GanttCatalogues.ComputeCatalogueHash());
            }
            finally
            {
                CultureInfo.CurrentCulture = original;
                CultureInfo.CurrentUICulture = originalUi;
            }
        }
    }

    // ------------------------------------------------------------------
    // Guard positive tests (AGENTS.md validator rule)
    // ------------------------------------------------------------------

    [Fact]
    public void Metric_token_rejects_an_empty_name() =>
        Assert.Throws<ArgumentException>(
            () => _ = new GanttMetricToken(string.Empty, 1, 0, 2));

    [Fact]
    public void Metric_token_rejects_a_null_name() =>
        Assert.Throws<ArgumentNullException>(
            () => _ = new GanttMetricToken(null!, 1, 0, 2));

    [Fact]
    public void Metric_token_rejects_a_non_finite_default() =>
        Assert.Throws<ArgumentException>(
            () => _ = new GanttMetricToken("Bad", double.NaN, 0, 2));

    [Fact]
    public void Metric_token_rejects_an_infinite_minimum() =>
        Assert.Throws<ArgumentException>(
            () => _ = new GanttMetricToken("Bad", 1, double.PositiveInfinity, 2));

    [Fact]
    public void Metric_token_rejects_an_inverted_range() =>
        Assert.Throws<ArgumentException>(
            () => _ = new GanttMetricToken("Bad", 1, 3, 2));

    [Fact]
    public void Metric_token_rejects_a_default_outside_the_range() =>
        Assert.Throws<ArgumentException>(
            () => _ = new GanttMetricToken("Bad", 9, 0, 2));

    [Fact]
    public void Colour_token_rejects_a_lower_case_hex_value() =>
        Assert.Throws<ArgumentException>(
            () => _ = new GanttColourToken("Bad", "#00b0f0"));

    [Fact]
    public void Colour_token_rejects_a_hex_value_without_the_hash_prefix() =>
        Assert.Throws<ArgumentException>(
            () => _ = new GanttColourToken("Bad", "00B0F0"));

    [Fact]
    public void Colour_token_rejects_a_non_hex_value() =>
        Assert.Throws<ArgumentException>(
            () => _ = new GanttColourToken("Bad", "#GGGGGG"));

    [Fact]
    public void Colour_token_rejects_a_null_value() =>
        Assert.Throws<ArgumentNullException>(
            () => _ = new GanttColourToken("Bad", null!));

    [Fact]
    public void IsValidHex_accepts_only_exact_uppercase_rrggbb()
    {
        Assert.True(GanttColourToken.IsValidHex("#00B0F0"));
        Assert.False(GanttColourToken.IsValidHex(null!));
        Assert.False(GanttColourToken.IsValidHex(string.Empty));
        Assert.False(GanttColourToken.IsValidHex("#00B0F"));
        Assert.False(GanttColourToken.IsValidHex("#00B0F00"));
        Assert.False(GanttColourToken.IsValidHex("00B0F0"));
        Assert.False(GanttColourToken.IsValidHex("#00b0f0"));
    }

    [Fact]
    public void Typography_token_rejects_an_empty_value() =>
        Assert.Throws<ArgumentException>(
            () => _ = new GanttTypographyToken("FontFamily", string.Empty, isBold: false));

    [Fact]
    public void Typography_token_rejects_a_null_name() =>
        Assert.Throws<ArgumentNullException>(
            () => _ = new GanttTypographyToken(null!, "Aptos", isBold: false));

    [Fact]
    public void Setting_definition_rejects_an_empty_key() =>
        Assert.Throws<ArgumentException>(
            () => _ = new GanttSettingDefinition(string.Empty, "TRUE"));

    [Fact]
    public void Setting_definition_rejects_a_null_value() =>
        Assert.Throws<ArgumentNullException>(
            () => _ = new GanttSettingDefinition("Key", null!));

    [Fact]
    public void Style_preset_rejects_a_bad_fill_colour() =>
        Assert.Throws<ArgumentException>(
            () => _ = new GanttStylePreset("Bad", "Bad", "red", string.Empty,
                GanttHatchPattern.None, 4, 0.5, "#000000", 0.75, 8, 0,
                GanttLabelPosition.Auto,
                new HashSet<GanttLabelPosition> { GanttLabelPosition.Auto },
                EntityColourCapability.Fill));

    [Fact]
    public void Style_preset_rejects_a_negative_metric() =>
        Assert.Throws<ArgumentException>(
            () => _ = new GanttStylePreset("Bad", "Bad", string.Empty, string.Empty,
                GanttHatchPattern.None, -1, 0.5, "#000000", 0.75, 8, 0,
                GanttLabelPosition.Auto,
                new HashSet<GanttLabelPosition> { GanttLabelPosition.Auto },
                EntityColourCapability.Fill));

    [Fact]
    public void Style_preset_rejects_a_null_style_key() =>
        Assert.Throws<ArgumentNullException>(
            () => _ = new GanttStylePreset(null!, "Bad", string.Empty, string.Empty,
                GanttHatchPattern.None, 4, 0.5, "#000000", 0.75, 8, 0,
                GanttLabelPosition.Auto,
                new HashSet<GanttLabelPosition> { GanttLabelPosition.Auto },
                EntityColourCapability.Fill));

    [Fact]
    public void GetPreset_rejects_an_unknown_style_key() =>
        Assert.Throws<ArgumentOutOfRangeException>(
            () => _ = GanttCatalogues.GetPreset("NotABuiltInKey"));

    [Fact]
    public void Style_preset_rejects_null_allowed_label_positions()
    {
        Assert.Throws<ArgumentNullException>(() => _ = new GanttStylePreset(
            "Bad", "Bad", string.Empty, string.Empty,
            GanttHatchPattern.None, 4, 0.5, "#000000", 0.75, 8, 0,
            GanttLabelPosition.Auto,
            allowedLabelPositions: null!,
            EntityColourCapability.Fill));
    }

    [Fact]
    public void Style_preset_rejects_an_empty_allowed_label_position_set()
    {
        Assert.Throws<ArgumentException>(() => _ = NewStylePreset(
            allowedLabelPositions: new HashSet<GanttLabelPosition>()));
    }

    [Fact]
    public void Style_preset_rejects_an_undefined_allowed_label_position()
    {
        Assert.Throws<ArgumentException>(() => _ = NewStylePreset(
            allowedLabelPositions: new HashSet<GanttLabelPosition> { (GanttLabelPosition)999 }));
    }

    [Fact]
    public void Style_preset_rejects_an_undefined_default_label_position()
    {
        Assert.Throws<ArgumentOutOfRangeException>(() => _ = NewStylePreset(
            defaultLabelPosition: (GanttLabelPosition)999));
    }

    [Fact]
    public void Style_preset_rejects_a_default_label_position_outside_the_allowed_set()
    {
        Assert.Throws<ArgumentException>(() => _ = NewStylePreset(
            defaultLabelPosition: GanttLabelPosition.Inside,
            allowedLabelPositions: new HashSet<GanttLabelPosition> { GanttLabelPosition.Auto }));
    }

    [Fact]
    public void Style_preset_rejects_an_unknown_colour_capability()
    {
        Assert.Throws<ArgumentOutOfRangeException>(() => _ = NewStylePreset(
            colourCapability: (EntityColourCapability)16));
    }

    private static GanttStylePreset NewStylePreset(
        GanttLabelPosition defaultLabelPosition = GanttLabelPosition.Auto,
        IReadOnlySet<GanttLabelPosition>? allowedLabelPositions = null,
        EntityColourCapability colourCapability = EntityColourCapability.Fill) =>
        new(
            "TestStyle",
            "Test Style",
            string.Empty,
            string.Empty,
            GanttHatchPattern.None,
            4,
            0.5,
            "#000000",
            0.75,
            8,
            0,
            defaultLabelPosition,
            allowedLabelPositions
                ?? new HashSet<GanttLabelPosition> { GanttLabelPosition.Auto },
            colourCapability);

    [Fact]
    public void GetPreset_rejects_a_null_style_key() =>
        Assert.Throws<ArgumentNullException>(
            () => _ = GanttCatalogues.GetPreset(null!));

    // ------------------------------------------------------------------
    // Pinned first-release hash (ADR-0007 D6 drift detection)
    // ------------------------------------------------------------------

    /// <summary>
    /// The pinned hash of the current schema-v3 catalogue as transcribed from
    /// the entity guide, ADR-0014, and ADR-0016. The hash changes whenever any
    /// code-owned catalogue value changes — that is the drift-detection
    /// contract (ADR-0007 D6): a failing pin means a deliberate catalogue
    /// change, which must first be an entity-guide change and a
    /// schema-version decision, then a deliberate pin update in the same
    /// commit.
    /// </summary>
    /// <remarks>
    /// Advanced from the schema-v2 pin by R2.7d: ADR-0016 D2 adds the
    /// <c>DateDisplayFormat</c> setting and D6 advances the schema version, so
    /// the hash change here is the recorded, expected consequence of that ADR
    /// rather than unapproved catalogue drift.
    /// <para>
    /// Advanced again by R4.7A: the hash's first line is
    /// <c>schema|{CurrentSchemaVersion}</c>, so the 3 -&gt; 4 bump for the
    /// <c>SiblingOrder</c> column changes it necessarily. This test failing on the
    /// version bump is the guard working, not a regression -- it is the mechanism
    /// that makes an unrecorded schema change visible.
    /// Advanced again by R4.7C: the 4 -&gt; 5 bump for the <c>Duration</c> column
    /// changes it necessarily, as do the <c>GanttRowHeightPt</c> rename, the
    /// retired <c>CriticalLinePt</c>, and the added <c>CriticalFill</c>. This test
    /// failing on those changes is the guard working, not a regression -- it is
    /// the mechanism that makes an unrecorded schema change visible.
    /// Advanced again by R4.7E: granting <c>CriticalInterval</c> the
    /// <c>Fill</c> colour capability (ADR-0027 D5) changes the type catalogue
    /// and therefore this hash. A user workbook written before this change
    /// carries the older hash, which <c>ExcelConfigCatalogueReader</c> reports
    /// as an actionable mismatch rather than silently rendering a Critical
    /// Interval the validator would now accept a fill for.
    /// Advanced again to 8 by R4.7I: the reserved title row moves
    /// <c>tblGanttData</c>'s header from worksheet row 1 to row 2 and moves the
    /// plot anchor with it (ADR-0030 D4/D5). The hash includes the schema
    /// version by design (<c>ComputeCatalogueHash</c> seeds its canonical
    /// serialisation with it), so a version bump MUST move this pin. That is the
    /// pin doing its job rather than drifting: a workbook written at version 7
    /// carries the old hash and is reported as a mismatch, which is what stops
    /// the anchor repair from "fixing" a version-7 anchor onto row 2 while its
    /// header is still on row 1.
    /// Advanced again to 9 by ADR-0031 D1: the chart's top and bottom padding
    /// become real worksheet rows, so the header moves from row 2 to row 3 and the
    /// plot anchor moves with it, and <c>ChartPaddingRowHeightPt</c> joins the
    /// metric catalogue. The same mechanism applies: a version-8 workbook carries
    /// the older hash and is reported as a mismatch, which is what stops the anchor
    /// repair from writing a version-9 anchor onto a version-8 sheet whose header
    /// is still on row 2.
    /// </para>
    /// <para>
    /// <b>Advanced again to 10 by ADR-0035</b>: the metric catalogue loses
    /// <c>MaximumExternalLabelWidthPt</c> (D1) and the workbook's structural
    /// contract gains a reserved bottom padding row (D2), so the hash and the
    /// schema version move together. A version-9 workbook reports a mismatch and
    /// the remedy is Initialise (ADR-0029 D6, no migration).
    /// </para>
    /// <para>
    /// <b>Advanced again to 12 by ADR-0038</b>: the metric catalogue gains
    /// <c>ChartAnchorRowHeightPt</c> and <c>ChartPaddingRowHeightPt</c> changes
    /// from 6 to 5.75, and the workbook's structural contract gains a SECOND
    /// reserved row below the body -- the anchor row -- so the padding row the
    /// add-in writes to and measures is no longer the row directly under the
    /// table. Both move the hash, because the hash covers the catalogue's contents
    /// and the schema version that names them. A version-11 workbook carries the
    /// older hash and is reported as a mismatch; the remedy is Initialise
    /// (ADR-0029 D6, no migration), which is also what reserves the anchor row.
    /// <para>
    /// <b>Advanced again to 13 by R5.1</b>: the settings catalogue gains
    /// <c>PlotStartDate</c> and <c>PlotFinishDate</c> for the explicit
    /// plot-range modes. Both move the hash, because the hash covers the
    /// catalogue's contents and the schema version that names them. A
    /// version-12 workbook carries the older hash and is reported as a
    /// mismatch; the remedy is Initialise (ADR-0029 D6, no migration).
    /// </para>
    /// <para>
    /// <b>Advanced again to 14 by R5.2</b>: the settings catalogue gains
    /// <c>Margin</c> and <c>MarginCm</c> for the plot page margin. The margin
    /// is subtracted twice from the width budget to determine the usable
    /// plotting area; it never touches the measured text panel. A version-13
    /// workbook carries the older hash and is reported as a mismatch; the
    /// remedy is Initialise (ADR-0029 D6, no migration).
    /// </para>
    /// <para>
    /// <b>Advanced again to 15 by R5.14</b>: the table contract gains a
    /// required <c>DateLabelPosition</c> column (the per-row date-label
    /// selector). The catalogue contents are unchanged -- the allowed
    /// date-label choices are derived from each type's date mode, not a new
    /// catalogue row -- so the hash moves solely through the
    /// <c>schema|{CurrentSchemaVersion}</c> seed. A version-14 workbook
    /// carries the older hash and is reported as a mismatch; the remedy is
    /// Initialise (ADR-0029 D6, no migration).
    /// <b>Advanced to 16 by R5.6a</b>: the type catalogue gains
    /// <c>CustomMilestone</c> (named custom milestone; the row must supply a
    /// <c>StyleKey</c>). The catalogue contents move through the type rows;
    /// the hash moves with them. A version-15 workbook carries the older hash
    /// and is reported as a mismatch; the remedy is Initialise (ADR-0029 D6,
    /// no migration).
    /// <para>
    /// <b>Advanced to 18 by R5.6a</b>: the two style-key types
    /// (<c>CustomActivity</c>, <c>CustomMilestone</c>) carry a code-owned
    /// default style key and a matching built-in preset, so a row whose
    /// user-created style was deleted resolves to a renderable style instead
    /// of refusing the scene. Their allowed label positions become the span
    /// and milestone sets, and the built-in presets' default label position
    /// becomes <c>Auto</c>. The catalogue contents move through both the type
    /// rows and the style rows; the hash moves with them. A version-17
    /// workbook carries the older hash and is reported as a mismatch; the
    /// remedy is Initialise (ADR-0029 D6, no migration).
    /// <para>
    /// <b>Advanced to 19 by R5.6a</b>: the style catalogue gains the
    /// <c>StrokeDash</c> column (the style's line dash pattern). The column
    /// is appended at the end of the row, so every existing column index is
    /// unchanged, and the built-in presets all carry <c>Solid</c>. The
    /// catalogue contents move through the style rows; the hash moves with
    /// them. A version-18 workbook carries the older hash and is reported as
    /// a mismatch; the remedy is Initialise (ADR-0029 D6, no migration).
    /// </para>
    /// <para>
    /// <b>Advanced to 22 by ADR-0055</b>: <c>tblGanttSettings</c> gains the
    /// <c>ProtectGanttSheet</c> key and the schema seed line moves from 21 to
    /// 22, so both halves of the hashed text change. A version-21 workbook
    /// carries the older hash and is reported as a mismatch; the remedy is
    /// Initialise (ADR-0029 D6, no migration).
    /// </para>
    /// <para>
    /// <b>Advanced to 25 by R5.20</b>: <c>tblGanttSettings</c> gains the
    /// <c>AutoRefreshEnabled</c> key (<c>TRUE</c> by default, so every workbook
    /// keeps the behaviour it had) and the schema seed line moves from 24 to 25,
    /// so both halves of the hashed text change. The config table's anchor moves
    /// from A99 to A100 to keep the required blank row between the two tables,
    /// which the anchor invariant test enforces but the hash does not cover. A
    /// version-24 workbook reports <c>CatalogueHashMismatch</c>; the remedy is
    /// Initialise (ADR-0029 D6, no migration).
    /// </para>
    /// <para>
    /// <b>Advanced to 24 by R5.18h</b>: <c>tblGanttSettings</c> gains the
    /// <c>HiddenColumns</c> key (blank by default, meaning nothing is hidden)
    /// and the schema seed line moves from 23 to 24, so both halves of the
    /// hashed text change again. The config table's anchor also moves from
    /// A98 to A99 to keep the required blank row, which the anchor invariant
    /// test enforces but the hash does not cover. A version-23 workbook
    /// carries the older hash and is reported as a mismatch; the remedy is
    /// Initialise (ADR-0029 D6, no migration).
    /// </para>
    /// <para>
    /// <b>Advanced to 26 by R5.21 (ADR-0064)</b>: <c>tblGanttData</c> gains the
    /// required, user-authored <c>Activity ID</c> column directly after
    /// <c>Type</c>, and the schema seed line moves from 25 to 26. No catalogue
    /// row, style, or setting changes, so the settings table's extent and the
    /// config anchor do not move; the hash moves through the seed alone. A
    /// version-25 workbook carries the older hash and is reported as a mismatch;
    /// the remedy is Initialise (ADR-0029 D6, no migration).
    /// </para>
    /// <para>
    /// <b>Moved at schema 24 by the header-type ruling (ADR-0060)</b>: the
    /// <c>HeaderFontSizePt</c> typography value becomes <c>9</c>, so the live
    /// table's header row and the chart's period band are one heading (owner
    /// ruling 2026-11-14). No column, row, or setting contract changes, so
    /// <c>CurrentSchemaVersion</c> does NOT move — only the typography line of
    /// the hashed text does. That makes this the first pin advance driven by a
    /// catalogue VALUE rather than a schema shape, and it is recorded here
    /// because the guard exists to make exactly this kind of change visible. A
    /// workbook written before it reports <c>CatalogueHashMismatch</c>, which
    /// the Repair command auto-classifies. A one-step settings-only bump repairs
    /// in place (ADR-0073); structural damage still needs the confirmation-required
    /// catalogue rewrite.
    /// </para>
    /// <para>
    /// <b>Advanced to the R5.25 hash</b>: schema version 33 appends
    /// <c>DurationMode</c>, <c>WorkingDays</c> and <c>WorkingHolidays</c> to
    /// <c>tblGanttSettings</c> (ADR-0079). The seed line and the settings body both move,
    /// so the hash moves. A version-32 workbook carries an exact prefix and upgrades in
    /// place through <c>AdditiveSchemaUpgrade</c> (ADR-0073); a version-31 or older
    /// workbook still reports the confirmation-required mismatch.
    /// </para>
    /// <para>
    /// <b>Advanced to the R11.2 hash</b>: schema version 30 retires
    /// <c>ShowMinorGrid</c>, <c>ShowMajorGrid</c> and <c>MinorGridColour</c> from
    /// <c>tblGanttSettings</c> and <c>GridLinePt</c> from <c>tblGanttMetrics</c>
    /// (owner ruling 2026-11-27). Both the seed line and two catalogue bodies move,
    /// so the hash moves. A version-29 workbook carries the older hash and the older
    /// key lists; <c>AdditiveSchemaUpgrade</c> refuses the longer settings list as
    /// <c>ExtraKey</c>, so the finding is the confirmation-required
    /// <c>SchemaVersionOlder</c> and Repair is the remedy (ADR-0029 D6).
    /// </para>
    /// <para>
    /// <b>Advanced to the delineator preset-style hash</b>: schema version 34 sets the
    /// Delineator's <c>RequiresStyleKey</c> to <c>FALSE</c> (owner ruling 2026-12-05), so
    /// its <c>tblGanttTypes</c> row moves and the catalogue hash moves with it. A
    /// version-33 workbook reports the mismatch; Repair rewrites the catalogue (ADR-0029 D6).
    /// </para>
    /// </remarks>
    private const string PinnedFirstReleaseHash =
        "a1e7fd1c116d50e2761267ecd3793bd182d8d2102b921618f7afa0c9a42d7b87";

    /// <remarks>
    /// Asserted with the full hash in the failure message rather than through
    /// <c>Assert.Equal</c>, whose string-diff output truncates at 48 characters
    /// and leaves the reader unable to copy the new value. The comparison is
    /// still ordinal and exact.
    /// </remarks>
    [Fact]
    public void The_first_release_catalogue_hash_is_pinned()
    {
        string actual = GanttCatalogues.ComputeCatalogueHash();
        Assert.True(
            string.Equals(actual, PinnedFirstReleaseHash, StringComparison.Ordinal),
            "The catalogue hash is now " + actual + " — update PinnedFirstReleaseHash only with the "
                + "schema ADR that moved it.");
    }
}
