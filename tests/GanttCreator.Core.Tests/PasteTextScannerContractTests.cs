using GanttCreator.Core.Paste;

namespace GanttCreator.Core.Tests;

/// <summary>
/// The scanner's contract as the parser sees it: a quoted field may hold the delimiter, a
/// doubled quote is a literal quote, a quoted field may span physical lines, a bare or
/// unterminated quote refuses the candidate, the trailing newline adds no row, and the
/// one-based input line number survives the scan. The scanner itself is internal, so every fact
/// is asserted through <see cref="ActivityPasteParser.Parse"/>.
/// </summary>
public sealed class PasteTextScannerContractTests
{
    private const string _header = "Description\tStart\tFinish";

    [Fact]
    public void Input_line_numbers_are_one_based_and_count_every_physical_line()
    {
        string text = _header + "\nDesign\t2024-01-01\t2024-01-05\nBuild\t2024-01-06\t2024-01-09";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Null(result.Refusal);
        Assert.Equal([1, 2, 3], result.Rows.Select(row => row.InputLineNumber));
    }

    [Fact]
    public void A_trailing_newline_adds_no_row()
    {
        string text = _header + "\nDesign\t2024-01-01\t2024-01-05\n";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Equal(2, result.Summary.TotalLines);
        Assert.Equal(1, result.Summary.DataRows);
    }

    [Fact]
    public void A_quoted_field_may_contain_the_delimiter()
    {
        string text = "Description\tStart\n\"Design, build\"\t2024-01-01";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Null(result.Refusal);
        Assert.Equal("Design, build", Assert.Single(result.IncludedRows).Description);
    }

    [Fact]
    public void A_doubled_quote_is_one_literal_quote()
    {
        string text = "Description\tStart\n\"Say \"\"hi\"\"\"\t2024-01-01";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Null(result.Refusal);
        Assert.Equal("Say \"hi\"", Assert.Single(result.IncludedRows).Description);
    }

    [Fact]
    public void A_quoted_field_may_span_physical_lines()
    {
        string text = "Description\tStart\n\"Design\nbuild\"\t2024-01-01";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Null(result.Refusal);
        Assert.Equal("Design build", Assert.Single(result.IncludedRows).Description);
        Assert.Equal(2, result.Summary.TotalLines);
    }

    [Fact]
    public void A_bare_quote_refuses_the_candidate()
    {
        string text = "Description\tStart\nDe\"sign\t2024-01-01";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Equal(PasteRefusalKind.UnsupportedFormat, result.Refusal);
    }

    [Fact]
    public void An_unterminated_quote_refuses_the_candidate()
    {
        string text = "Description\tStart\n\"Design\t2024-01-01";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Equal(PasteRefusalKind.UnsupportedFormat, result.Refusal);
    }
}
