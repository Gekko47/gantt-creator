using GanttCreator.Core.Paste;

namespace GanttCreator.Core.Tests;

/// <summary>
/// The parser's date reasons, option switches and row-shape edges: the description cap, an
/// out-of-range serial, a lone finish date, the ambiguity/time/serial warnings, a start-only
/// actual marker, the header scan cap, the WBS activity type and its Spacer warning, the
/// ignore/skip option paths, and the leading blank lines a positional payload tolerates.
/// </summary>
public sealed class PasteActivityParserDateAndOptionTests
{
    [Fact]
    public void A_description_over_the_cap_is_invalid_and_opens_the_preview()
    {
        string longDescription = new('x', PasteLimits.MaxDescriptionLength + 1);
        string text = "Description\tStart\n" + longDescription + "\t2024-01-01";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Equal(1, result.Summary.InvalidRows);
        Assert.Empty(result.IncludedRows);
        Assert.Contains(
            result.Rows,
            static row => row.Reason is not null
                && row.Reason.Contains("exceeds", StringComparison.Ordinal));
    }

    [Fact]
    public void An_out_of_range_serial_is_malformed_with_its_own_reason()
    {
        string text = "Description\tStart\nDesign\t2958466";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Equal(1, result.Summary.MalformedRows);
        Assert.Contains(
            result.Rows,
            static row => row.Reason == "A date is outside Excel's supported range.");
    }

    [Fact]
    public void A_lone_finish_date_moves_to_start_with_a_warning()
    {
        string text = "Description\tStart\tFinish\nDesign\t\t2024-01-05";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        PasteDraftRow row = Assert.Single(result.IncludedRows);
        Assert.Equal(new DateOnly(2024, 1, 5), row.Start);
        Assert.Null(row.Finish);
        Assert.Contains(row.Warnings, static warning => warning.Contains("moved to Start", StringComparison.Ordinal));
    }

    [Fact]
    public void An_implicit_numeric_date_adds_the_ambiguity_warning()
    {
        PasteParseOptions options = PasteParseOptions.QuickDefault with
        {
            DateGroupingIsExplicit = false,
        };

        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\nDesign\t1/2/2024", options);

        PasteDraftRow row = Assert.Single(result.IncludedRows);
        Assert.Contains(row.Warnings, static warning => warning.Contains("Ambiguous", StringComparison.Ordinal));
        Assert.False(result.IsHighConfidence);
    }

    [Fact]
    public void An_excel_serial_adds_its_warning()
    {
        PasteParseResult result = ActivityPasteParser.Parse("Description\tStart\nDesign\t46051");

        PasteDraftRow row = Assert.Single(result.IncludedRows);
        Assert.Contains(row.Warnings, static warning => warning.Contains("serial", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void A_trailing_time_adds_its_warning()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\nDesign\t2024-01-01 09:00");

        PasteDraftRow row = Assert.Single(result.IncludedRows);
        Assert.Contains(row.Warnings, static warning => warning.Contains("time", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void An_actual_marker_on_start_only_adds_its_warning()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\tFinish\nDesign\t2024-01-01 A\t2024-01-05");

        PasteDraftRow row = Assert.Single(result.IncludedRows);
        Assert.Contains(row.Warnings, static warning => warning.Contains("Start only", StringComparison.Ordinal));
    }

    [Fact]
    public void A_header_beyond_the_scan_cap_is_not_found()
    {
        List<string> lines = [];
        for (int i = 0; i < PasteLimits.MaxHeaderScanRows; i++)
        {
            lines.Add("Design\t2024-01-01");
        }

        lines.Add("Description\tStart");
        lines.Add("Build\t2024-01-02");

        PasteParseResult result = ActivityPasteParser.Parse(string.Join('\n', lines));

        Assert.Equal(0, result.Summary.HeaderLines);
    }

    [Fact]
    public void A_p6_wbs_activity_type_is_a_wbs_row_with_the_spacer_warning()
    {
        const string text =
            "Activity ID\tActivity Type\tDescription\tStart\tFinish\n"
            + "1\tWBS Summary\tSummary\t2024-01-01\t2024-01-05";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Equal(1, result.Summary.WbsRows);
        PasteDraftRow row = Assert.Single(result.IncludedRows);
        Assert.Equal(GanttEntityType.Spacer, row.Type);
        Assert.Contains(row.Warnings, static warning => warning.Contains("Spacer", StringComparison.Ordinal));
    }

    [Fact]
    public void The_wbs_ignore_option_marks_the_row_ignored()
    {
        PasteParseOptions options = PasteParseOptions.QuickDefault with
        {
            WbsRows = PasteWbsRowHandling.Ignore,
        };

        PasteParseResult result = ActivityPasteParser.Parse(
            "Activity ID\tDescription\tStart\tFinish\n1.2\tSummary\t\t", options);

        PasteDraftRow row = Assert.Single(
            result.Rows, static candidate => candidate.Kind == PasteRowKind.Wbs);
        Assert.False(row.IsIncluded);
        Assert.Equal("WBS row ignored.", row.Reason);
    }

    [Fact]
    public void The_blank_ignore_option_marks_the_blank_row_ignored()
    {
        PasteParseOptions options = PasteParseOptions.QuickDefault with
        {
            BlankRows = PasteBlankRowHandling.Ignore,
        };

        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\nDesign\t2024-01-01\n\nBuild\t2024-01-06", options);

        PasteDraftRow row = Assert.Single(
            result.Rows, static candidate => candidate.Kind == PasteRowKind.Blank);
        Assert.False(row.IsIncluded);
        Assert.Equal("Line ignored.", row.Reason);
    }

    [Fact]
    public void A_trailing_footer_row_builds_a_spacer_with_no_description()
    {
        PasteParseOptions options = PasteParseOptions.QuickDefault with
        {
            FooterRows = PasteFooterRowHandling.Spacer,
        };

        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\nDesign\t2024-01-01\nBuild", options);

        PasteDraftRow footer = Assert.Single(
            result.IncludedRows, static row => row.Kind == PasteRowKind.Footer);
        Assert.Equal(GanttEntityType.Spacer, footer.Type);
        Assert.Null(footer.Dto!.Description);
    }

    [Fact]
    public void A_positional_payload_tolerates_leading_blank_lines()
    {
        PasteParseResult result = ActivityPasteParser.Parse("\n\nDesign\t2024-01-01");

        Assert.Null(result.Refusal);
        Assert.Contains(result.IncludedRows, static row => row.Description == "Design");
    }
}
