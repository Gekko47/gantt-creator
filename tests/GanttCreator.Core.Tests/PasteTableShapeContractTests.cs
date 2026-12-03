using GanttCreator.Core.Paste;

namespace GanttCreator.Core.Tests;

/// <summary>
/// The table-shape rules as the parser applies them: all-empty leading and trailing columns are
/// trimmed before the header is read, a bare <c>Id</c> header maps only through the preview, and
/// every named metadata token is skipped without opening the preview. The shape helpers are
/// internal, so each fact is asserted through <see cref="ActivityPasteParser.Parse"/>.
/// </summary>
public sealed class PasteTableShapeContractTests
{
    [Fact]
    public void Leading_and_trailing_empty_columns_are_trimmed()
    {
        const string text = "\tDescription\tStart\t\n\tDesign\t2024-01-01\t";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Null(result.Refusal);
        Assert.Equal("Design", Assert.Single(result.IncludedRows).Description);
    }

    [Fact]
    public void A_bare_Id_header_maps_only_through_the_preview()
    {
        const string text = "Id\tDescription\tStart\nA-1\tDesign\t2024-01-01";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Null(result.Refusal);
        Assert.False(result.IsHighConfidence);
        Assert.Equal("A-1", Assert.Single(result.IncludedRows).ActivityId);
    }

    [Theory]
    [InlineData("PROJECT: Alpha")]
    [InlineData("REPORT: Weekly")]
    [InlineData("DATE: 1 February 2024")]
    [InlineData("PAGE: 1 of 2")]
    [InlineData("FILTER: all")]
    [InlineData("GENERATED: today")]
    [InlineData("PRINTED: noon")]
    [InlineData("USER: rj")]
    public void A_named_metadata_line_is_skipped_without_opening_the_preview(string metadata)
    {
        string text = metadata + "\nDescription\tStart\nDesign\t2024-01-01";

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Null(result.Refusal);
        Assert.Equal(1, result.Summary.PreambleLines);
        Assert.True(
            result.IsHighConfidence,
            string.Join(" | ", result.Rows.Select(static row => row.Reason ?? string.Empty)));
    }
}
