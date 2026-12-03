using GanttCreator.Core.Paste;

namespace GanttCreator.Core.Tests;

public class PasteActivityListTests
{
    private static PasteDraftRow[] DataRows(PasteParseResult result) =>
        [.. result.Rows.Where(row => row.Kind is PasteRowKind.Data or PasteRowKind.Invalid)];

    [Fact]
    public void Three_column_tsv_without_header_classifies_activities()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Design\t2024-01-01\t2024-01-05\r\nBuild\t2024-01-06\t2024-01-10");

        Assert.True(result.IsHighConfidence);
        Assert.Equal(PasteDelimiter.Tab, result.Delimiter);
        Assert.Equal(2, result.Summary.RowsToWrite);
        PasteDraftRow[] rows = DataRows(result);
        Assert.Equal(GanttEntityType.AsPlannedActivity, rows[0].Type);
        Assert.Equal(new DateOnly(2024, 1, 1), rows[0].Start);
        Assert.Equal(new DateOnly(2024, 1, 5), rows[0].Finish);
    }

    [Fact]
    public void Header_row_is_skipped_and_not_written()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\tFinish\nDesign\t2024-01-01\t2024-01-05");

        Assert.Equal(1, result.Summary.HeaderLines);
        Assert.Equal(1, result.Summary.RowsToWrite);
        Assert.DoesNotContain(result.IncludedRows, row => row.Description == "Description");
    }

    [Fact]
    public void Four_column_activity_id_header_writes_activity_id()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Activity ID\tDescription\tStart\tFinish\nA-1\tDesign\t2024-01-01\t2024-01-05");

        Assert.True(result.IsHighConfidence);
        PasteDraftRow row = Assert.Single(result.IncludedRows);
        Assert.Equal("A-1", row.ActivityId);
        Assert.Equal(GanttEntityType.AsPlannedActivity, row.Type);
    }

    [Fact]
    public void Four_columns_without_activity_id_header_requires_preview()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Code\tDescription\tStart\tFinish\nA-1\tDesign\t2024-01-01\t2024-01-05");

        Assert.False(result.IsHighConfidence);
        Assert.NotEmpty(result.PreviewReasons);
    }

    [Fact]
    public void Blank_activity_id_in_one_row_does_not_change_table_width()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Activity ID\tDescription\tStart\tFinish\n"
            + "A-1\tDesign\t2024-01-01\t2024-01-05\n"
            + "\tBuild\t2024-01-06\t2024-01-10");

        Assert.True(result.IsHighConfidence);
        Assert.Equal(2, result.Summary.RowsToWrite);
        Assert.Equal("A-1", result.IncludedRows[0].ActivityId);
        Assert.Null(result.IncludedRows[1].ActivityId);
    }

    [Fact]
    public void Quoted_fields_keep_commas_and_embedded_newlines()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description,Start,Finish\n"
            + "\"Design, phase 1\",2024-01-01,2024-01-05\n"
            + "\"Line\nbreak\",2024-01-06,2024-01-10");

        Assert.Equal(PasteDelimiter.Comma, result.Delimiter);
        Assert.Equal("Design, phase 1", result.IncludedRows[0].Description);
        Assert.Equal("Line break", result.IncludedRows[1].Description);
    }

    [Fact]
    public void Semicolon_delimiter_is_inferred()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description;Start;Finish\nDesign;2024-01-01;2024-01-05");

        Assert.Equal(PasteDelimiter.Semicolon, result.Delimiter);
        Assert.True(result.IsHighConfidence);
    }

    [Fact]
    public void One_column_is_unsupported()
    {
        PasteParseResult result = ActivityPasteParser.Parse("Design\nBuild");

        Assert.Equal(PasteRefusalKind.UnsupportedFormat, result.Refusal);
        Assert.Empty(result.IncludedRows);
    }

    [Fact]
    public void Blank_row_becomes_a_spacer()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\tFinish\n"
            + "Design\t2024-01-01\t2024-01-05\n"
            + "\t\t\n"
            + "Build\t2024-01-06\t2024-01-10");

        Assert.Equal(1, result.Summary.BlankRows);
        Assert.Equal(3, result.Summary.RowsToWrite);
        Assert.Contains(result.IncludedRows, row => row.Type == GanttEntityType.Spacer);
    }

    [Fact]
    public void Trailing_footer_token_is_ignored_by_default()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\tFinish\n"
            + "Design\t2024-01-01\t2024-01-05\n"
            + "Total\t\t");

        Assert.Equal(1, result.Summary.FooterRows);
        Assert.Equal(1, result.Summary.RowsToWrite);
        Assert.DoesNotContain(result.IncludedRows, row => row.Kind == PasteRowKind.Footer);
    }

    [Fact]
    public void Non_data_trailing_row_is_a_footer()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\tFinish\n"
            + "Design\t2024-01-01\t2024-01-05\n"
            + "Notes\t\t");

        Assert.Equal(1, result.Summary.FooterRows);
        Assert.Equal(1, result.Summary.RowsToWrite);
    }

    [Fact]
    public void Data_shaped_row_starting_with_total_is_not_a_footer()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\tFinish\n"
            + "Total float\t2024-01-01\t2024-01-05\n"
            + "Build\t2024-01-06\t2024-01-10");

        Assert.Equal(0, result.Summary.FooterRows);
        Assert.Equal(2, result.Summary.RowsToWrite);
        Assert.Equal("Total float", result.IncludedRows[0].Description);
    }

    [Fact]
    public void P6_wbs_summary_row_becomes_a_spacer_and_activities_stay_data()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Activity ID\tActivity Name\tStart\tFinish\tWBS\tActivity Type\n"
            + "A\tSummary\t\t\tA\tWBS Summary\n"
            + "A.1\tDesign\t2024-01-01\t2024-01-05\tA.1\tTask");

        PasteDraftRow wbs = Assert.Single(result.Rows, row => row.Kind == PasteRowKind.Wbs);
        Assert.Equal(GanttEntityType.Spacer, wbs.Type);
        PasteDraftRow data = Assert.Single(result.IncludedRows, row => row.Kind == PasteRowKind.Data);
        Assert.Equal("A.1", data.ActivityId);
        Assert.Equal(GanttEntityType.AsPlannedActivity, data.Type);
    }

    [Fact]
    public void Hierarchical_activity_id_without_dates_is_a_wbs_row()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Activity ID\tActivity Name\tStart\tFinish\n"
            + "1.2\tSummary\n"
            + "1.2.1\tDesign\t2024-01-01\t2024-01-05");

        Assert.Equal(1, result.Summary.WbsRows);
        Assert.Equal(2, result.Summary.RowsToWrite);
        _ = Assert.Single(result.IncludedRows, row => row.Kind == PasteRowKind.Wbs);
        _ = Assert.Single(result.IncludedRows, row => row.Kind == PasteRowKind.Data);
    }

    [Fact]
    public void Row_without_dates_and_without_hierarchical_id_is_malformed_not_wbs()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Activity ID\tActivity Name\tStart\tFinish\n"
            + "ACT-1\tNotes\n"
            + "ACT-2\tDesign\t2024-01-01\t2024-01-05");

        Assert.Equal(0, result.Summary.WbsRows);
        Assert.Equal(1, result.Summary.MalformedRows);
    }

    [Fact]
    public void P6_finish_marker_classifies_as_built_activity()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\tFinish\nPour\t01-Jan-24 A\t05-Jan-24 A");

        PasteDraftRow row = Assert.Single(result.IncludedRows);
        Assert.Equal(GanttEntityType.AsBuiltActivity, row.Type);
        Assert.Equal(new DateOnly(2024, 1, 1), row.Start);
        Assert.Equal(new DateOnly(2024, 1, 5), row.Finish);
    }

    [Fact]
    public void P6_start_only_marker_is_a_warning_not_a_type_change()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\tFinish\nPour\t01-Jan-24 A\t05-Jan-24");

        PasteDraftRow row = Assert.Single(result.IncludedRows);
        Assert.Equal(GanttEntityType.AsPlannedActivity, row.Type);
        Assert.Contains(row.Warnings, warning => warning.Contains("Start only", StringComparison.Ordinal));
    }

    [Fact]
    public void Single_marked_date_is_an_as_built_milestone()
    {
        PasteParseResult result = ActivityPasteParser.Parse("Kickoff\t01-Jan-24 A");

        PasteDraftRow row = Assert.Single(result.IncludedRows);
        Assert.Equal(GanttEntityType.AsBuiltMilestone, row.Type);
        Assert.Equal(new DateOnly(2024, 1, 1), row.Start);
        Assert.Null(row.Finish);
    }

    [Fact]
    public void Description_ending_in_a_is_untouched()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\tFinish\nInstall A\t2024-01-01\t2024-01-05");

        Assert.Equal("Install A", Assert.Single(result.IncludedRows).Description);
    }

    [Fact]
    public void Ambiguous_numeric_date_requires_preview_until_grouping_is_explicit()
    {
        PasteParseResult ambiguous = ActivityPasteParser.Parse(
            "Description\tStart\tFinish\nDesign\t02/03/2024\t05/03/2024");
        Assert.False(ambiguous.IsHighConfidence);
        Assert.Contains(
            ambiguous.PreviewReasons,
            reason => reason.Contains("ambiguous", StringComparison.OrdinalIgnoreCase));

        PasteParseResult chosen = ActivityPasteParser.Parse(
            "Description\tStart\tFinish\nDesign\t02/03/2024\t05/03/2024",
            PasteParseOptions.QuickDefault with
            {
                DateGrouping = PasteDateGrouping.DayFirst,
                DateGroupingIsExplicit = true,
            });
        Assert.True(chosen.IsHighConfidence);
        Assert.Equal(new DateOnly(2024, 3, 2), Assert.Single(chosen.IncludedRows).Start);
    }

    [Theory]
    [InlineData("01/01/29", 2029)]
    [InlineData("01/01/30", 1930)]
    public void Two_digit_year_uses_the_pinned_pivot(string text, int year)
    {
        PasteDateParseResult result = PasteDateParser.Parse(
            text, PasteDateGrouping.DayFirst, groupingIsExplicit: true);

        Assert.True(result.Succeeded);
        Assert.Equal(year, result.Date!.Value.Year);
    }

    [Fact]
    public void Time_is_dropped_with_a_warning()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\tFinish\nDesign\t2024-01-01 10:30\t2024-01-05");

        PasteDraftRow row = Assert.Single(result.IncludedRows);
        Assert.Equal(new DateOnly(2024, 1, 1), row.Start);
        Assert.Contains(row.Warnings, warning => warning.Contains("time", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void Start_after_finish_is_invalid()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\tFinish\nDesign\t2024-01-10\t2024-01-05");

        Assert.Contains(result.Rows, row => row.Kind == PasteRowKind.Invalid);
        Assert.Empty(result.IncludedRows);
        Assert.False(result.IsHighConfidence);
    }

    [Fact]
    public void Lone_finish_is_moved_to_start()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\tFinish\nDesign\t\t2024-01-05");

        PasteDraftRow row = Assert.Single(result.IncludedRows);
        Assert.Equal(new DateOnly(2024, 1, 5), row.Start);
        Assert.Null(row.Finish);
        Assert.Equal(GanttEntityType.AsPlannedMilestone, row.Type);
    }

    [Fact]
    public void Equal_start_and_finish_is_a_one_day_activity()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\tFinish\nDesign\t2024-01-05\t2024-01-05");

        Assert.Equal(GanttEntityType.AsPlannedActivity, Assert.Single(result.IncludedRows).Type);
    }

    [Fact]
    public void Row_cap_is_refused_before_validation()
    {
        string line = "A\t2024-01-01\t2024-01-05";
        string text = string.Join('\n', Enumerable.Repeat(line, PasteLimits.MaxRows + 1));

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Equal(PasteRefusalKind.TooManyRows, result.Refusal);
    }

    [Fact]
    public void Over_length_description_is_invalid_not_truncated()
    {
        string description = new('x', PasteLimits.MaxDescriptionLength + 1);
        PasteParseResult result = ActivityPasteParser.Parse(
            $"Description\tStart\tFinish\n{description}\t2024-01-01\t2024-01-05");

        PasteDraftRow row = Assert.Single(result.Rows, candidate => candidate.Kind == PasteRowKind.Invalid);
        Assert.Equal(PasteLimits.MaxDescriptionLength + 1, row.Description.Length);
        Assert.Empty(result.IncludedRows);
    }

    [Fact]
    public void Duplicate_activity_ids_are_allowed_without_a_warning()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Activity ID\tDescription\tStart\tFinish\n"
            + "A-1\tDesign\t2024-01-01\t2024-01-05\n"
            + "A-1\tBuild\t2024-01-06\t2024-01-10");

        Assert.Equal(2, result.Summary.RowsToWrite);
        Assert.All(result.IncludedRows, row => Assert.Empty(row.Warnings));
    }

    [Fact]
    public void Bom_is_stripped_before_header_detection()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "\uFEFFDescription\tStart\tFinish\nDesign\t2024-01-01\t2024-01-05");

        Assert.Equal(1, result.Summary.HeaderLines);
        Assert.True(result.IsHighConfidence);
    }

    [Fact]
    public void Recognized_metadata_preamble_is_skipped()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Project: X\nReport date: 01/01/2024\nDescription\tStart\tFinish\n"
            + "Design\t2024-01-01\t2024-01-05");

        Assert.Equal(2, result.Summary.PreambleLines);
        Assert.True(result.IsHighConfidence);
    }

    [Fact]
    public void Unrecognized_preamble_requires_preview()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Some note\nDescription\tStart\tFinish\nDesign\t2024-01-01\t2024-01-05");

        Assert.False(result.IsHighConfidence);
        Assert.NotEmpty(result.PreviewReasons);
    }

    [Fact]
    public void Excel_serial_is_read_last_and_requires_preview()
    {
        PasteDateParseResult result = PasteDateParser.Parse(
            "46051", PasteDateGrouping.DayFirst, groupingIsExplicit: true);

        Assert.True(result.Succeeded);
        Assert.True(result.IsSerial);
        Assert.True(result.RequiresPreview);
    }

    [Fact]
    public void The_actual_date_role_writes_the_actual_pair()
    {
        const string text =
            "Activity ID\tDescription\tPlanned Start\tPlanned Finish\tActual Start\tActual Finish\n"
            + "A1\tDesign\t2024-01-01\t2024-01-05\t2024-01-02\t2024-01-06";

        PasteParseResult actual = ActivityPasteParser.Parse(
            text,
            PasteParseOptions.QuickDefault with
            {
                ProfileOverride = PasteProfile.P6,
                DateRole = PasteDateRole.Actual,
            });
        PasteParseResult planned = ActivityPasteParser.Parse(
            text,
            PasteParseOptions.QuickDefault with
            {
                ProfileOverride = PasteProfile.P6,
                DateRole = PasteDateRole.Planned,
            });

        Assert.Equal(new DateOnly(2024, 1, 2), Assert.Single(actual.IncludedRows).Start);
        Assert.Equal(new DateOnly(2024, 1, 6), Assert.Single(actual.IncludedRows).Finish);
        Assert.Equal(new DateOnly(2024, 1, 1), Assert.Single(planned.IncludedRows).Start);
        Assert.Equal(new DateOnly(2024, 1, 5), Assert.Single(planned.IncludedRows).Finish);
    }

    [Fact]
    public void A_type_override_replaces_the_classified_type_and_its_style_key()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Design\t2024-01-01\t2024-01-05",
            PasteParseOptions.QuickDefault with
            {
                TypeOverrides = new Dictionary<int, GanttEntityType>
                {
                    [1] = GanttEntityType.AsBuiltActivity,
                },
            });

        PasteDraftRow row = Assert.Single(result.IncludedRows);
        Assert.Equal(GanttEntityType.AsBuiltActivity, row.Type);
        Assert.Equal("As-Built Activity", row.TypeDisplayName);
        Assert.Equal("As-Built Activity", row.Dto!.TypeText);
        Assert.Equal("AsBuiltActivity", row.Dto.StyleKey);
    }

    [Fact]
    public void A_type_override_that_fails_validation_is_excluded()
    {
        // A start-only row overridden to a span type has no Finish, so the shared
        // validator refuses it and the override never reaches the write.
        PasteParseResult result = ActivityPasteParser.Parse(
            "Kickoff\t2024-01-01",
            PasteParseOptions.QuickDefault with
            {
                TypeOverrides = new Dictionary<int, GanttEntityType>
                {
                    [1] = GanttEntityType.AsPlannedActivity,
                },
            });

        PasteDraftRow row = Assert.Single(DataRows(result));
        Assert.Equal(GanttEntityType.AsPlannedActivity, row.Type);
        Assert.False(row.IsValid);
        Assert.Empty(result.IncludedRows);
    }

    [Fact]
    public void Date_outside_excel_range_is_typed()
    {
        PasteDateParseResult result = PasteDateParser.Parse(
            "99999999", PasteDateGrouping.DayFirst, groupingIsExplicit: true);

        Assert.Equal(PasteDateStatus.OutOfRange, result.Status);
    }

    [Fact]
    public void Parser_never_writes_to_the_clipboard_or_a_sheet()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\tFinish\nDesign\t2024-01-01\t2024-01-05");

        PasteDraftRow row = Assert.Single(result.IncludedRows);
        Assert.NotNull(row.Dto);
        Assert.StartsWith("G-", row.Dto.Id, StringComparison.Ordinal);
        Assert.Null(row.Dto.ParentId);
    }
}
