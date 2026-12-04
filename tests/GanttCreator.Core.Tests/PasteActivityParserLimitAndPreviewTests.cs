using GanttCreator.Core.Paste;

namespace GanttCreator.Core.Tests;

public sealed class PasteActivityParserLimitAndPreviewTests
{
    [Fact]
    public void Parse_rejects_a_description_over_the_quick_path_cap()
    {
        string description = new('x', PasteLimits.MaxDescriptionLength + 1);

        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\n" + description + "\t2024-01-01");

        PasteDraftRow row = result.Rows[1];
        Assert.Equal(PasteRowKind.Invalid, row.Kind);
        Assert.False(row.IsIncluded);
        Assert.Equal("The description exceeds 1024 characters.", row.Reason);
        Assert.Contains("A description exceeds the quick-path cap.", result.PreviewReasons);
    }

    [Fact]
    public void Parse_flags_a_malformed_line_among_good_rows()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\tFinish\nDesign\t2024-01-01\t2024-01-05\nBroken\tnot-a-date\t2024-01-09");

        Assert.Equal(1, result.Summary.MalformedRows);
        Assert.Equal(1, result.Summary.RowsToWrite);
        Assert.Contains("A line cannot be read as a data row.", result.PreviewReasons);
    }

    [Fact]
    public void Parse_treats_a_recognised_five_column_table_as_high_confidence()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Activity ID\tDescription\tStart\tFinish\tWBS\nA1\tDesign\t2024-01-01\t2024-01-05\tA");

        Assert.Empty(result.PreviewReasons);
        Assert.True(result.IsHighConfidence, string.Join("|", result.PreviewReasons));
    }

    [Fact]
    public void Parse_previews_a_header_mapped_table_with_an_unrecognised_column()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Activity ID\tDescription\tStart\tFinish\tActivity Status\nA1\tDesign\t2024-01-01\t2024-01-05\tActive");

        Assert.Contains("A column label is not recognised and is skipped.", result.PreviewReasons);
        Assert.False(result.IsHighConfidence);
    }

    [Fact]
    public void Parse_previews_a_headerless_five_column_table()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "A1\tDesign\t2024-01-01\t2024-01-05\tExtra");

        Assert.Contains("Four or more columns without a header open the preview.", result.PreviewReasons);
        Assert.False(result.IsHighConfidence);
    }

    [Fact]
    public void Parse_keeps_the_quick_path_when_rows_only_carry_informational_warnings()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Activity ID\tDescription\tStart\tFinish\nA1\tDesign\t\t2024-01-05\nA2\tBuild\t2024-01-06\t2024-01-10");

        Assert.True(result.IsHighConfidence, string.Join("|", result.PreviewReasons));
        Assert.Contains(result.IncludedRows, row => row.Warnings.Count > 0);
    }

    [Fact]
    public void Parse_keeps_a_clean_four_column_table_high_confidence()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Activity ID\tDescription\tStart\tFinish\nA1\tDesign\t2024-01-01\t2024-01-05");

        Assert.Empty(result.PreviewReasons);
        Assert.True(result.IsHighConfidence);
    }
}
