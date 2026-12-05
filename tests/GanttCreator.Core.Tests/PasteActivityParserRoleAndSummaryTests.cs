using GanttCreator.Core.Paste;

namespace GanttCreator.Core.Tests;

public sealed class PasteActivityParserRoleAndSummaryTests
{
    private static readonly string[] PlannedAndActualHeader =
        ["Id", "Description", "Planned Start", "Planned Finish", "Actual Start", "Actual Finish"];

    private static string Text(params string[][] rows) =>
        string.Join('\n', rows.Select(row => string.Join('\t', row)));

    private static PasteDraftRow Row(PasteParseResult result, int index) => result.Rows[index];

    [Fact]
    public void Parse_auto_date_role_reads_the_planned_set_and_flags_both_sets()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                PlannedAndActualHeader,
                ["A1", "Design", "2024-01-01", "2024-01-05", "2024-01-02", "2024-01-06"]));

        Assert.Equal(PasteProfile.P6, result.Profile);
        Assert.Equal(new DateOnly(2024, 1, 1), Row(result, 1).Start);
        Assert.Equal(new DateOnly(2024, 1, 5), Row(result, 1).Finish);
        Assert.Contains("Both planned and actual date sets are mapped.", result.PreviewReasons);
    }

    [Fact]
    public void Parse_actual_date_role_reads_the_actual_set()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                PlannedAndActualHeader,
                ["A1", "Design", "2024-01-01", "2024-01-05", "2024-01-02", "2024-01-06"]),
            new PasteParseOptions { DateRole = PasteDateRole.Actual });

        Assert.Equal(new DateOnly(2024, 1, 2), Row(result, 1).Start);
        Assert.Equal(new DateOnly(2024, 1, 6), Row(result, 1).Finish);
    }

    [Fact]
    public void Parse_actual_date_role_falls_back_to_the_planned_columns()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Id", "Description", "Planned Start", "Planned Finish"],
                ["A1", "Design", "2024-01-01", "2024-01-05"]),
            new PasteParseOptions { DateRole = PasteDateRole.Actual });

        Assert.Equal(new DateOnly(2024, 1, 1), Row(result, 1).Start);
        Assert.Equal(new DateOnly(2024, 1, 5), Row(result, 1).Finish);
        Assert.Contains("The actual date columns are not mapped.", result.PreviewReasons);
    }

    [Fact]
    public void Parse_planned_date_role_accepts_a_generic_start_column()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Id", "Description", "Start"],
                ["A1", "Design", "2024-01-01"]),
            new PasteParseOptions { DateRole = PasteDateRole.Planned });

        Assert.DoesNotContain("The planned date columns are not mapped.", result.PreviewReasons);
    }

    [Fact]
    public void Parse_planned_date_role_accepts_a_planned_finish_column_alone()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Id", "Description", "Planned Finish"],
                ["A1", "Design", "2024-01-05"]),
            new PasteParseOptions { DateRole = PasteDateRole.Planned });

        Assert.DoesNotContain("The planned date columns are not mapped.", result.PreviewReasons);
        Assert.Equal(new DateOnly(2024, 1, 5), Row(result, 1).Start);
        Assert.Null(Row(result, 1).Finish);
    }

    [Fact]
    public void Parse_keeps_the_generic_profile_when_the_header_has_no_activity_id()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Description", "Start", "Finish"],
                ["Design", "2024-01-01", "2024-01-05"]));

        Assert.Equal(PasteProfile.Generic, result.Profile);
    }

    [Fact]
    public void Parse_pastes_a_generic_header_with_no_description()
    {
        // Owner ruling 2026-12-04: only a date is required, so a description-less header is a
        // complete payload rather than a refusal.
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Id", "Start"],
                ["A1", "2024-01-01"]));

        Assert.Equal(PasteProfile.Generic, result.Profile);
        Assert.Null(result.RefusalMessage);
        Assert.Equal(1, result.Summary.RowsToWrite);
    }

    [Theory]
    [InlineData("WBS")]
    [InlineData("Activity Type")]
    [InlineData("Planned Start")]
    [InlineData("Actual Finish")]
    public void Parse_treats_any_p6_only_column_as_the_p6_signal(string p6Column)
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Id", p6Column, "Start"],
                ["A1", "2024-01-01", "2024-01-01"]));

        Assert.Equal(PasteProfile.P6, result.Profile);
        Assert.Null(result.RefusalMessage);
        Assert.True(result.Summary.RowsToWrite > 0, string.Join("|", result.PreviewReasons));
    }

    [Fact]
    public void Parse_drops_an_empty_description_column_and_pastes_the_rest()
    {
        // Owner ruling 2026-12-05: a header column whose values are all empty is discarded and the
        // remaining columns paste. A description is optional when dates are mapped, so this is a
        // complete payload and the drop is silent.
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Description", "Start", "Finish"],
                ["", "2025-01-10", "2025-01-20"],
                ["", "2025-02-10", "2025-02-20"]));

        Assert.Null(result.Refusal);
        Assert.Empty(result.PreviewReasons);
        Assert.True(result.IsHighConfidence, string.Join("|", result.PreviewReasons));
        Assert.Equal(2, result.Summary.RowsToWrite);
        Assert.All(result.IncludedRows, static row => Assert.Null(row.Dto?.Description));
        Assert.Equal(new DateOnly(2025, 1, 10), Row(result, 1).Start);
    }

    [Fact]
    public void Parse_drops_an_empty_activity_id_column_and_pastes_the_dates()
    {
        // The discard rule is not description-specific: a mapped column with no value anywhere is
        // dropped for every role, so a half-filled export still pastes its dated rows.
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Activity ID", "Start", "Finish"],
                ["", "2025-01-10", "2025-01-20"]));

        Assert.Null(result.Refusal);
        Assert.Empty(result.PreviewReasons);
        Assert.Null(Assert.Single(result.IncludedRows).ActivityId);
        Assert.Equal(new DateOnly(2025, 1, 10), Row(result, 1).Start);
    }

    [Fact]
    public void Parse_drops_a_date_column_whose_values_are_not_dates()
    {
        // The complement: a column labelled Start whose every value is text is not a start column,
        // so it is dropped rather than turning every row into a malformed one.
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Description", "Start", "Finish"],
                ["Design", "late", "2025-01-20"],
                ["Build", "unknown", "2025-02-20"]));

        Assert.Null(result.Refusal);
        Assert.Equal(2, result.Summary.RowsToWrite);
        Assert.Equal(new DateOnly(2025, 1, 20), Row(result, 1).Start);
    }

    [Fact]
    public void Parse_pastes_a_start_and_finish_pair_with_blank_descriptions()
    {
        // The owner's second clip: two columns, no description at all. Every row must be written
        // with its dates and a blank description, and the quick path must be taken.
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Start", "Finish"],
                ["10-Jan-25", "10-Aug-25"],
                ["10-May-25", ""],
                ["", "10-Jun-25"]));

        Assert.Null(result.Refusal);
        Assert.Empty(result.PreviewReasons);
        Assert.True(result.IsHighConfidence, string.Join("|", result.PreviewReasons));
        Assert.Equal(3, result.Summary.RowsToWrite);
        Assert.All(result.IncludedRows, static row => Assert.Null(row.Dto?.Description));
        Assert.Equal(new DateOnly(2025, 1, 10), Row(result, 1).Start);
        Assert.Equal(new DateOnly(2025, 8, 10), Row(result, 1).Finish);
    }

    [Fact]
    public void Parse_runs_the_quick_path_for_a_generic_header_with_p6_markers()
    {
        // The owner's P6 export: three generic columns and terminal actual markers. The marker is
        // the P6 signal, so this is a full match and must not open the preview.
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Activity Name", "Start", "Finish"],
                ["fff1", "10-Jan-25", "10-Aug-25"],
                ["fff2", "10-May-25", ""],
                ["fff3", "", "10-Jun-25"],
                ["fff4", "10-Jan-25 A", "10-Sep-25"],
                ["fff5", "10-Jan-25 A", "10-Sep-25 A"],
                ["fff6", "10 apr 25 A", ""],
                ["fff7", "", "10 aug 25 A"]));

        Assert.Equal(PasteProfile.P6, result.Profile);
        Assert.Empty(result.PreviewReasons);
        Assert.True(result.IsHighConfidence, string.Join("|", result.PreviewReasons));
        Assert.Equal(7, result.Summary.RowsToWrite);
        Assert.Equal(new DateOnly(2025, 1, 10), Row(result, 1).Start);
        Assert.Equal(new DateOnly(2025, 8, 10), Row(result, 1).Finish);
    }

    [Fact]
    public void Parse_selects_the_p6_profile_for_an_actual_marker_without_p6_headers()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Description", "Start"],
                ["Design", "2024-01-01 A"]));

        Assert.Equal(PasteProfile.P6, result.Profile);
        Assert.DoesNotContain("A P6 actual marker appears without P6 headers.", result.PreviewReasons);
    }

    [Fact]
    public void Parse_skips_a_metadata_line_after_the_header_only_as_a_metadata_line()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Description", "Start", "Finish"],
                ["Report: Weekly", "A", "B"],
                ["Design", "2024-01-01", "2024-01-05"]));

        Assert.Equal(PasteRowKind.Malformed, Row(result, 1).Kind);
        Assert.Equal(1, result.Summary.MalformedRows);
    }

    [Fact]
    public void Parse_does_not_skip_a_blank_line_before_a_headerless_table()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                [""],
                ["Report: Weekly", "A", "B"],
                ["Design", "2024-01-01", "2024-01-05"]));

        Assert.Equal(PasteRowKind.Blank, Row(result, 0).Kind);
        Assert.Equal(PasteRowKind.Malformed, Row(result, 1).Kind);
        Assert.Equal(1, result.Summary.BlankRows);
        Assert.Equal(1, result.Summary.MalformedRows);
    }

    [Fact]
    public void Parse_does_not_flag_a_blank_line_before_the_header()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                [""],
                ["Description", "Start", "Finish"],
                ["Design", "2024-01-01", "2024-01-05"]));

        Assert.DoesNotContain("An unrecognized line appears before the header.", result.PreviewReasons);
    }

    [Fact]
    public void Parse_counts_the_preamble_header_and_data_lines()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Report: Weekly"],
                ["Description", "Start", "Finish"],
                ["Design", "2024-01-01", "2024-01-05"],
                ["Build", "2024-01-06", "2024-01-10"]));

        Assert.Equal(4, result.Summary.TotalLines);
        Assert.Equal(1, result.Summary.PreambleLines);
        Assert.Equal(1, result.Summary.HeaderLines);
        Assert.Equal(2, result.Summary.DataRows);
        Assert.Equal(2, result.Summary.RowsToWrite);
        Assert.Null(result.Refusal);
    }

    [Fact]
    public void Parse_refuses_and_leaves_no_dto_when_the_only_data_row_fails_validation()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Description", "Start"],
                ["Design", "2024-01-01"]),
            new PasteParseOptions
            {
                TypeOverrides = new Dictionary<int, GanttEntityType>
                {
                    [2] = GanttEntityType.AsPlannedActivity,
                },
            });

        Assert.Equal(PasteRefusalKind.NoDataRows, result.Refusal);
        Assert.Equal("No row can be written.", result.RefusalMessage);
        Assert.Equal(0, result.Summary.RowsToWrite);
        Assert.Equal(1, result.Summary.InvalidRows);
        Assert.Null(Row(result, 1).Dto);
        Assert.False(Row(result, 1).IsValid);
        Assert.NotNull(Row(result, 1).Reason);
    }

    [Fact]
    public void Parse_builds_the_dto_with_the_activity_id_and_the_normalized_description()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Id", "Description", "Start", "Finish"],
                ["A1", "  Design   review ", "2024-01-01", "2024-01-05"]));

        PasteDraftRow row = Assert.Single(result.IncludedRows);
        Assert.NotNull(row.Dto);
        Assert.Equal("A1", row.Dto.ActivityId);
        Assert.Equal("Design review", row.Dto.Description);
    }

    [Fact]
    public void Parse_does_not_warn_about_a_start_only_marker_on_a_milestone()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Description", "Start"],
                ["Design", "2024-01-01 A"]));

        PasteDraftRow row = Assert.Single(result.IncludedRows);
        Assert.DoesNotContain("An actual marker appears on Start only.", row.Warnings);
    }

    [Theory]
    [InlineData("Early Start")]
    [InlineData("Late Start")]
    [InlineData("Early Finish")]
    [InlineData("Late Finish")]
    public void Parse_maps_every_early_and_late_column_and_opens_the_preview(string column)
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Description", "Start", "Finish", column],
                ["Design", "2024-01-01", "2024-01-05", "2024-01-01"]));

        Assert.Contains("Early or late date columns open the preview.", result.PreviewReasons);
    }
}
