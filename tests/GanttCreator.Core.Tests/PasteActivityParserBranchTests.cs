using GanttCreator.Core.Paste;

namespace GanttCreator.Core.Tests;

/// <summary>
/// The parser's decision branches: candidate selection, profile detection, header scanning,
/// role resolution, the data-row guards, WBS classification, the structural rows and the summary
/// counts. The facts are payloads whose expected result changes if a branch is inverted.
/// </summary>
public sealed class PasteActivityParserBranchTests
{
    [Fact]
    public void A_five_column_table_does_not_stop_the_search_for_a_four_column_table()
    {
        const string text = "A,B,C\tD\tE\tF\tG\nDesign\t2024-01-01";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Equal(PasteDelimiter.Comma, result.Delimiter);
    }

    [Fact]
    public void An_activity_id_description_and_date_header_selects_the_p6_profile()
    {
        const string text = "Activity ID\tDescription\tStart\nA-1\tDesign\t2024-01-01";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Equal(PasteProfile.P6, result.Profile);
    }

    [Fact]
    public void A_generic_header_selects_the_generic_profile()
    {
        const string text = "Description\tStart\nDesign\t2024-01-01";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Equal(PasteProfile.Generic, result.Profile);
    }

    [Fact]
    public void An_actual_marker_without_p6_headers_selects_p6_and_keeps_the_quick_path()
    {
        const string text = "Description\tStart\nDesign\t2024-01-01 A";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Equal(PasteProfile.P6, result.Profile);
        Assert.True(result.IsHighConfidence, string.Join("|", result.PreviewReasons));
    }

    [Fact]
    public void An_explicit_profile_override_wins_over_the_detected_profile()
    {
        PasteParseOptions options = PasteParseOptions.QuickDefault with
        {
            ProfileOverride = PasteProfile.P6,
        };

        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\nDesign\t2024-01-01", options);

        Assert.Equal(PasteProfile.P6, result.Profile);
    }

    [Fact]
    public void Two_header_candidates_open_the_preview()
    {
        const string text = "Description\tStart\n\nDescription\tStart\nDesign\t2024-01-01";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.False(result.IsHighConfidence);
        Assert.Equal(1, result.Summary.HeaderLines);
    }

    [Fact]
    public void A_leading_blank_line_keeps_the_header_line_number()
    {
        const string text = "\nDescription\tStart\nDesign\t2024-01-01";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        PasteDraftRow header = Assert.Single(
            result.Rows, static row => row.Kind == PasteRowKind.Header);
        Assert.Equal(2, header.InputLineNumber);
    }

    [Fact]
    public void A_shuffled_header_maps_each_column_by_name()
    {
        const string text = "Finish\tDescription\tStart\n2024-01-05\tDesign\t2024-01-01";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        PasteDraftRow row = Assert.Single(result.IncludedRows);
        Assert.Equal(new DateOnly(2024, 1, 1), row.Start);
        Assert.Equal(new DateOnly(2024, 1, 5), row.Finish);
    }

    [Fact]
    public void A_duplicate_description_header_is_refused()
    {
        const string text = "Description\tDescription\tStart\nDesign\tBuild\t2024-01-01";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Equal(PasteRefusalKind.UnsupportedFormat, result.Refusal);
    }

    [Fact]
    public void A_duplicate_activity_id_header_is_refused()
    {
        const string text =
            "Activity ID\tActivity ID\tDescription\tStart\nA-1\tA-2\tDesign\t2024-01-01";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Equal(PasteRefusalKind.UnsupportedFormat, result.Refusal);
    }

    [Fact]
    public void A_header_with_no_description_pastes_its_dates()
    {
        // Owner ruling 2026-12-04: a description column is optional when a date pair is mapped, so
        // a Start/Finish export is a complete payload and runs the quick path.
        const string text = "Start\tFinish\n2024-01-01\t2024-01-05";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Null(result.Refusal);
        Assert.True(result.IsHighConfidence, string.Join("|", result.PreviewReasons));
        Assert.Equal(1, result.Summary.RowsToWrite);
    }

    [Fact]
    public void A_header_with_no_date_is_refused()
    {
        const string text = "Description\tActivity ID\nDesign\tA-1";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Equal(PasteRefusalKind.UnsupportedFormat, result.Refusal);
    }

    [Fact]
    public void A_planned_and_actual_header_prefers_planned_and_opens_the_preview()
    {
        const string text =
            "Description\tPlanned Start\tActual Start\nDesign\t2024-01-01\t2024-01-03";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.False(result.IsHighConfidence);
        Assert.Equal(new DateOnly(2024, 1, 1), Assert.Single(result.IncludedRows).Start);
    }

    [Fact]
    public void The_actual_date_role_reads_the_actual_column()
    {
        PasteParseOptions options = PasteParseOptions.QuickDefault with
        {
            DateRole = PasteDateRole.Actual,
        };

        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tPlanned Start\tActual Start\nDesign\t2024-01-01\t2024-01-03", options);

        Assert.Equal(new DateOnly(2024, 1, 3), Assert.Single(result.IncludedRows).Start);
    }

    [Fact]
    public void The_activity_id_column_is_omitted_when_the_option_is_off()
    {
        PasteParseOptions options = PasteParseOptions.QuickDefault with
        {
            IncludeActivityId = false,
        };

        PasteParseResult result = ActivityPasteParser.Parse(
            "Activity ID\tDescription\tStart\nA-1\tDesign\t2024-01-01", options);

        Assert.Null(Assert.Single(result.IncludedRows).ActivityId);
    }

    [Fact]
    public void A_five_column_header_with_recognised_labels_stays_on_the_quick_path()
    {
        const string text =
            "Description\tStart\tFinish\tActivity ID\tWBS\n"
            + "Design\t2024-01-01\t2024-01-05\tA-1\t1.2";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.True(result.IsHighConfidence);
        Assert.Equal("Design", Assert.Single(result.IncludedRows).Description);
    }

    [Fact]
    public void A_four_column_header_without_an_activity_id_opens_the_preview()
    {
        const string text =
            "Description\tStart\tFinish\tNotes\nDesign\t2024-01-01\t2024-01-05\tnone";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.False(result.IsHighConfidence);
    }

    [Fact]
    public void A_trailing_short_row_becomes_a_footer()
    {
        const string text = "Description\tStart\nDesign\t2024-01-01\nBuild";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Equal(1, result.Summary.FooterRows);
        Assert.Equal(1, result.Summary.RowsToWrite);
    }

    [Fact]
    public void A_short_row_before_data_is_malformed()
    {
        const string text = "Description\tStart\nBuild\nDesign\t2024-01-01";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Equal(1, result.Summary.MalformedRows);
        Assert.Contains(result.Rows, static row => row.Reason == "The row is not a data row.");
    }

    [Fact]
    public void A_p6_row_with_a_dotted_id_and_no_dates_is_a_wbs_row()
    {
        const string text = "Activity ID\tDescription\tStart\tFinish\n1.2\tSummary\t\t";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Equal(1, result.Summary.WbsRows);
        Assert.Contains(result.Rows, static row => row.Kind == PasteRowKind.Wbs);
    }

    [Fact]
    public void A_p6_row_with_a_dotted_id_and_dates_is_not_a_wbs_row()
    {
        const string text =
            "Activity ID\tDescription\tStart\tFinish\n1.2\tDesign\t2024-01-01\t2024-01-05";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Equal(0, result.Summary.WbsRows);
        Assert.Equal("Design", Assert.Single(result.IncludedRows).Description);
    }

    [Fact]
    public void A_blank_line_inside_the_data_is_a_spacer_row()
    {
        const string text = "Description\tStart\nDesign\t2024-01-01\n\nBuild\t2024-01-06";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Equal(1, result.Summary.BlankRows);
        Assert.Contains(result.IncludedRows, static row => row.Type == GanttEntityType.Spacer);
    }

    [Fact]
    public void An_invalid_row_is_counted_and_not_written()
    {
        const string text = "Description\tStart\tFinish\nDesign\t2024-01-05\t2024-01-01";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Equal(1, result.Summary.InvalidRows);
        Assert.Empty(result.IncludedRows);
        Assert.Equal(PasteRefusalKind.NoDataRows, result.Refusal);
    }

    [Fact]
    public void Total_lines_counts_every_scanned_line()
    {
        const string text = "Description\tStart\nDesign\t2024-01-01\n\nBuild\t2024-01-06";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Equal(4, result.Summary.TotalLines);
    }
}
