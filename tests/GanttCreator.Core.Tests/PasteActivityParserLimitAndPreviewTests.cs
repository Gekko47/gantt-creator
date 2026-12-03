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
    public void Parse_keeps_a_five_column_table_out_of_the_high_confidence_path()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Id\tDescription\tStart\tFinish\tWBS\nA1\tDesign\t2024-01-01\t2024-01-05\tA");

        Assert.False(result.IsHighConfidence);
        Assert.Contains("Five or more columns open the preview.", result.PreviewReasons);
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
