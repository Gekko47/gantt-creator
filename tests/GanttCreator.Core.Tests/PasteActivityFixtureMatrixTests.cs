using GanttCreator.Core.Paste;

namespace GanttCreator.Core.Tests;

/// <summary>
/// The R2.11h export-variant matrix: the shapes a real P6 or spreadsheet export produces
/// that the focused parser tests do not each pin on their own.
/// </summary>
public class PasteActivityFixtureMatrixTests
{
    private static PasteDraftRow[] DataRows(PasteParseResult result) =>
        [.. result.Rows.Where(row => row.Kind is PasteRowKind.Data or PasteRowKind.Invalid)];

    [Fact]
    public void P6_header_aliases_classify_planned_and_actual_rows_in_one_payload()
    {
        const string text =
            "Activity ID\tActivity Name\tStart\tFinish\n"
            + "A100\tDesign\t2024-01-01\t2024-01-05\n"
            + "A110\tSurvey\t2024-01-06 a\t2024-01-08 a\n"
            + "A120\tInspect\t2024-01-09 a\t2024-01-09 a";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.True(result.IsHighConfidence);
        Assert.Equal(PasteProfile.P6, result.Profile);
        Assert.Equal(3, result.Summary.RowsToWrite);
        PasteDraftRow[] rows = DataRows(result);
        Assert.Equal(GanttEntityType.AsPlannedActivity, rows[0].Type);
        Assert.Equal(GanttEntityType.AsBuiltActivity, rows[1].Type);
        Assert.Equal(GanttEntityType.AsBuiltActivity, rows[2].Type);
        Assert.Equal("A100", rows[0].ActivityId);
        Assert.Equal(new DateOnly(2024, 1, 9), rows[2].Start);
        Assert.Equal(new DateOnly(2024, 1, 9), rows[2].Finish);
    }

    [Fact]
    public void A_lowercase_terminal_marker_with_a_time_still_marks_the_row_actual()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Pour\t2024-01-01 08:30 a\t2024-01-05 17:00 a");

        PasteDraftRow row = Assert.Single(result.IncludedRows);
        Assert.Equal(GanttEntityType.AsBuiltActivity, row.Type);
        Assert.Equal(new DateOnly(2024, 1, 1), row.Start);
        Assert.Equal(new DateOnly(2024, 1, 5), row.Finish);
        Assert.Contains(
            row.Warnings,
            warning => warning.Contains("time", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void A_wide_P6_export_keeps_its_mapping_and_runs_the_quick_path()
    {
        const string text =
            "Activity ID\tActivity Name\tActivity Type\tStart\tFinish\tWBS\n"
            + "A100\tDesign\tTask Dependent\t2024-01-01\t2024-01-05\t1.1\n"
            + "A200\tPhase\tWBS Summary\t\t\t1\n"
            + "A210\tBuild\tTask Dependent\t2024-01-06\t2024-01-10\t1.2";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        // Every column is named, so the width is not a guess: the quick path runs.
        Assert.True(result.IsHighConfidence, string.Join("|", result.PreviewReasons));
        Assert.DoesNotContain(
            result.PreviewReasons,
            reason => reason.Contains("Five or more columns", StringComparison.Ordinal));
        Assert.Equal(
            PasteRowKind.Wbs,
            Assert.Single(result.Rows, row => row.InputLineNumber == 3).Kind);
        // Two activities plus the WBS row's Spacer.
        Assert.Equal(3, result.Summary.RowsToWrite);
        Assert.Equal(1, result.Summary.WbsRows);
    }

    [Fact]
    public void A_comma_payload_keeps_quoted_commas_and_doubled_quotes()
    {
        const string text =
            "\"Design, phase 1\",2024-01-01,2024-01-05\n"
            + "\"Build \"\"top\"\" tier\",2024-01-06,2024-01-10";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Equal(PasteDelimiter.Comma, result.Delimiter);
        Assert.True(result.IsHighConfidence);
        PasteDraftRow[] rows = DataRows(result);
        Assert.Equal("Design, phase 1", rows[0].Description);
        Assert.Equal("Build \"top\" tier", rows[1].Description);
    }

    [Fact]
    public void A_trailing_empty_column_is_trimmed_across_the_whole_block()
    {
        const string text =
            "Description\tStart\tFinish\t\n"
            + "Design\t2024-01-01\t2024-01-05\t\n"
            + "Build\t2024-01-06\t2024-01-10\t";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.True(result.IsHighConfidence);
        Assert.Equal(PasteDelimiter.Tab, result.Delimiter);
        Assert.Equal(1, result.Summary.HeaderLines);
        Assert.Equal(2, result.Summary.RowsToWrite);
        PasteDraftRow[] rows = DataRows(result);
        Assert.Equal("Design", rows[0].Description);
        Assert.Equal("Build", rows[1].Description);
    }

    [Fact]
    public void A_localised_month_never_becomes_a_date_and_writes_nothing()
    {
        PasteParseResult result = ActivityPasteParser.Parse("Tarea;31-ene-2024;05-feb-2024");

        Assert.False(result.IsHighConfidence);
        Assert.Equal(PasteRefusalKind.NoDataRows, result.Refusal);
        Assert.Empty(result.IncludedRows);
        Assert.Equal(1, result.Summary.MalformedRows);
    }

    [Fact]
    public void A_two_column_list_classifies_a_start_only_row_as_a_milestone()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\nKickoff\t2024-01-01");

        Assert.True(result.IsHighConfidence);
        PasteDraftRow row = Assert.Single(result.IncludedRows);
        Assert.Equal(GanttEntityType.AsPlannedMilestone, row.Type);
        Assert.Equal(new DateOnly(2024, 1, 1), row.Start);
        Assert.Null(row.Finish);
    }

    [Fact]
    public void Both_planned_and_actual_date_sets_open_the_preview_and_never_guess()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Activity ID\tDescription\tPlanned Start\tActual Start\n"
            + "A1\tDesign\t2024-01-01\t2024-01-02");

        Assert.False(result.IsHighConfidence);
        Assert.Contains(
            result.PreviewReasons,
            reason => reason.Contains("planned and actual", StringComparison.OrdinalIgnoreCase));
        PasteDraftRow row = Assert.Single(result.IncludedRows);
        Assert.Equal(new DateOnly(2024, 1, 1), row.Start);
        Assert.Null(row.Finish);
    }
}
