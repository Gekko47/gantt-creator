using GanttCreator.Core.Paste;

namespace GanttCreator.Core.Tests;

public sealed class PasteTableShapeWbsAndTrimTests
{
    private static string Text(params string[][] rows) =>
        string.Join('\n', rows.Select(row => string.Join('\t', row)));

    [Theory]
    [InlineData("1.2")]
    [InlineData("A.1")]
    [InlineData("1.2.3")]
    public void Parse_reads_a_hierarchical_id_as_a_wbs_row(string activityId)
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Id", "Description", "Start"],
                [activityId, "Design", ""]));

        Assert.Equal(PasteRowKind.Wbs, result.Rows[1].Kind);
        Assert.Equal(1, result.Summary.WbsRows);
    }

    [Theory]
    [InlineData(".2")]
    [InlineData("1..2")]
    [InlineData("1.2-3")]
    [InlineData("1.2.")]
    [InlineData("2")]
    public void Parse_does_not_read_a_malformed_hierarchical_id_as_a_wbs_row(string activityId)
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Id", "Description", "Start"],
                [activityId, "Design", ""]));

        Assert.NotEqual(PasteRowKind.Wbs, result.Rows[1].Kind);
        Assert.Equal(0, result.Summary.WbsRows);
    }

    [Theory]
    [InlineData("Summary")]
    [InlineData("WBS")]
    [InlineData("Hammock")]
    public void Parse_reads_every_wbs_activity_type_as_a_wbs_row(string activityType)
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Id", "Description", "Start", "Activity Type"],
                ["A1", "Design", "", activityType]));

        Assert.Equal(PasteRowKind.Wbs, result.Rows[1].Kind);
    }

    [Fact]
    public void Parse_does_not_read_an_ordinary_activity_type_as_a_wbs_row()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Id", "Description", "Start", "Activity Type"],
                ["A1", "Design", "", "Task"]));

        Assert.NotEqual(PasteRowKind.Wbs, result.Rows[1].Kind);
    }

    [Fact]
    public void Parse_trims_a_leading_empty_column_before_it_counts_the_width()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["", "Description", "Start", "Finish"],
                ["", "Design", "2024-01-01", "2024-01-05"]));

        Assert.Null(result.Refusal);
        Assert.DoesNotContain("A four-column payload needs an Activity ID header.", result.PreviewReasons);
        Assert.Equal(1, result.Summary.DataRows);
    }

    [Fact]
    public void Parse_trims_a_trailing_empty_column_before_it_counts_the_width()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Description", "Start", "Finish", "WBS", ""],
                ["Design", "2024-01-01", "2024-01-05", "A", ""]));

        Assert.DoesNotContain("Five or more columns open the preview.", result.PreviewReasons);
    }

    [Fact]
    public void Parse_does_not_treat_a_description_that_starts_with_a_metadata_word_as_metadata()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Dated review", "2024-01-01", "2024-01-05"]));

        Assert.Null(result.Refusal);
        Assert.Equal(1, result.Summary.DataRows);
        Assert.Equal("Dated review", result.Rows[0].Description);
    }

    [Fact]
    public void Parse_does_not_treat_a_description_that_starts_with_reported_as_metadata()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Reported issue", "2024-01-01", "2024-01-05"]));

        Assert.Null(result.Refusal);
        Assert.Equal(1, result.Summary.DataRows);
    }
}
