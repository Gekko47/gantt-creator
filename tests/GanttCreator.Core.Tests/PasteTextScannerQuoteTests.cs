using GanttCreator.Core.Paste;

namespace GanttCreator.Core.Tests;

public sealed class PasteTextScannerQuoteTests
{
    [Fact]
    public void Parse_accepts_a_fully_quoted_payload_that_ends_with_a_quote()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "\"Description\"\t\"Start\"\n\"Design\"\t\"2024-01-01\"");

        PasteDraftRow row = Assert.Single(result.IncludedRows);
        Assert.Equal("Design", row.Description);
        Assert.Equal(new DateOnly(2024, 1, 1), row.Start);
    }

    [Fact]
    public void Parse_refuses_text_after_a_closing_quote()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "\"Design\"x\t2024-01-01\t2024-01-05");

        Assert.Equal(PasteRefusalKind.UnsupportedFormat, result.Refusal);
        Assert.Equal("The clipboard text is not a two-to-four-column table.", result.RefusalMessage);
    }

    [Fact]
    public void Parse_refuses_a_quote_inside_an_unquoted_field()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Des\"ign\t2024-01-01\t2024-01-05");

        Assert.Equal(PasteRefusalKind.UnsupportedFormat, result.Refusal);
    }

    [Fact]
    public void Parse_numbers_the_line_after_a_quoted_multi_line_field()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\n\"Multi\nline\"\t2024-01-01\nSecond\t2024-01-06");

        Assert.Equal(3, result.Rows.Count);
        Assert.Equal("Multi line", result.Rows[1].Description);
        Assert.Equal(4, result.Rows[2].InputLineNumber);
        Assert.Equal(new DateOnly(2024, 1, 6), result.Rows[2].Start);
    }

    [Fact]
    public void Parse_treats_crlf_as_one_line_break()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\r\nDesign\t2024-01-01\r\n");

        Assert.Equal(0, result.Summary.BlankRows);
        Assert.Equal(1, result.Summary.DataRows);
        Assert.Equal(2, result.Summary.TotalLines);
    }

    [Fact]
    public void Parse_accepts_a_payload_that_ends_with_a_bare_carriage_return()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\r\nDesign\t2024-01-01\r");

        Assert.Equal(1, result.Summary.DataRows);
        Assert.Equal(0, result.Summary.BlankRows);
    }
}
