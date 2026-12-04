using GanttCreator.Core.Paste;

namespace GanttCreator.Core.Tests;

public sealed class PasteHeaderIdentificationTests
{
    private const string _dataRow = "111\tfff1\t2025-01-10\t2025-08-10";

    [Fact]
    public void Parse_treats_a_decorated_header_row_as_the_header()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Activity ID *\tActivity Name *\tStart *\tFinish *\n" + _dataRow);

        Assert.Equal(PasteRowKind.Header, result.Rows[0].Kind);
        PasteDraftRow row = result.Rows[1];
        Assert.Equal(PasteRowKind.Data, row.Kind);
        Assert.Equal("111", row.ActivityId);
        Assert.Equal("fff1", row.Description);
        Assert.Equal(new DateOnly(2025, 1, 10), row.Start);
        Assert.Equal(new DateOnly(2025, 8, 10), row.Finish);
        Assert.Equal(0, result.Summary.MalformedRows);
    }

    [Fact]
    public void Parse_ignores_an_unknown_header_column_instead_of_consuming_the_header()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Activity ID\tActivity Name\tStart\tFinish\tActivity Status\n" + _dataRow + "\tActive");

        Assert.Equal(PasteRowKind.Header, result.Rows[0].Kind);
        Assert.Equal(PasteRowKind.Data, result.Rows[1].Kind);
        Assert.Equal("111", result.Rows[1].ActivityId);
        Assert.Equal(0, result.Summary.MalformedRows);
    }

    [Theory]
    [InlineData("Start (required)", "Finish (required)")]
    [InlineData("Start [h]", "Finish [h]")]
    [InlineData("Start:", "Finish:")]
    public void Parse_accepts_a_parenthesised_bracketed_or_colon_label(string startLabel, string finishLabel)
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Activity ID\tActivity Name\t" + startLabel + "\t" + finishLabel + "\n" + _dataRow);

        Assert.Equal(PasteRowKind.Header, result.Rows[0].Kind);
        Assert.Equal(new DateOnly(2025, 1, 10), result.Rows[1].Start);
        Assert.Equal(0, result.Summary.MalformedRows);
    }

    [Fact]
    public void Parse_does_not_treat_a_single_label_row_as_a_header()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Activity Name\t\t\t\n" + _dataRow);

        Assert.NotEqual(PasteRowKind.Header, result.Rows[0].Kind);
    }

    [Fact]
    public void Parse_does_not_treat_a_row_holding_a_date_as_a_header()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\t2024-01-01\nDesign\t2024-01-05");

        Assert.NotEqual(PasteRowKind.Header, result.Rows[0].Kind);
        Assert.Equal(PasteRowKind.Data, result.Rows[0].Kind);
        Assert.Equal(new DateOnly(2024, 1, 1), result.Rows[0].Start);
    }

    [Fact]
    public void Parse_keeps_a_plain_header_recognised()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Activity ID\tActivity Name\tStart\tFinish\n" + _dataRow);

        Assert.Equal(PasteRowKind.Header, result.Rows[0].Kind);
        PasteDraftRow row = Assert.Single(result.IncludedRows);
        Assert.Equal("111", row.ActivityId);
    }
}
