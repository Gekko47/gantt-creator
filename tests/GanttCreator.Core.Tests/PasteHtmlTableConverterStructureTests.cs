using GanttCreator.Core.Paste;

namespace GanttCreator.Core.Tests;

/// <summary>
/// The structural rules <see cref="PasteHtmlTableConverter"/> documents but the first fixtures
/// did not pin: a table with no closing tag, a tag name that only looks like a table, rows and
/// cells that end without their own closing tag, the header/data ordering, and every entity the
/// decoder names.
/// </summary>
public sealed class PasteHtmlTableConverterStructureTests
{
    [Fact]
    public void A_table_without_a_closing_tag_reads_to_the_end()
    {
        Assert.True(PasteHtmlTableConverter.TryConvert("<table><tr><td>A</td></tr>", out string text));
        Assert.Equal("A", text);
    }

    [Fact]
    public void A_row_after_the_table_is_ignored()
    {
        const string html = "<table><tr><td>A</td></tr></table><tr><td>B</td></tr>";

        Assert.True(PasteHtmlTableConverter.TryConvert(html, out string text));
        Assert.Equal("A", text);
    }

    [Fact]
    public void A_row_without_a_closing_tag_reads_to_the_table_end()
    {
        const string html = "<table><tr><td>A</td></table>";

        Assert.True(PasteHtmlTableConverter.TryConvert(html, out string text));
        Assert.Equal("A", text);
    }

    [Fact]
    public void A_header_cell_before_a_data_cell_keeps_its_position()
    {
        const string html = "<table><tr><th>H</th><td>D</td></tr></table>";

        Assert.True(PasteHtmlTableConverter.TryConvert(html, out string text));
        Assert.Equal("H\tD", text);
    }

    [Fact]
    public void A_header_only_row_is_read()
    {
        const string html = "<table><tr><th>H</th></tr></table>";

        Assert.True(PasteHtmlTableConverter.TryConvert(html, out string text));
        Assert.Equal("H", text);
    }

    [Fact]
    public void A_row_without_cells_is_skipped_and_the_next_row_is_read()
    {
        const string html = "<table><tr></tr><tr><td>A</td></tr></table>";

        Assert.True(PasteHtmlTableConverter.TryConvert(html, out string text));
        Assert.Equal("A", text);
    }

    [Fact]
    public void A_tag_that_only_starts_with_the_table_name_is_not_a_table()
    {
        const string html = "<tablex><tr><td>A</td></tr></table><table><tr><td>B</td></tr></table>";

        Assert.True(PasteHtmlTableConverter.TryConvert(html, out string text));
        Assert.Equal("B", text);
    }

    [Theory]
    [InlineData("<table >")]
    [InlineData("<table\t>")]
    [InlineData("<table\n>")]
    [InlineData("<table\r\n>")]
    [InlineData("<table/>")]
    public void A_table_tag_accepts_an_attribute_break_before_the_close(string openTag)
    {
        string html = openTag + "<tr><td>A</td></tr></table>";

        Assert.True(PasteHtmlTableConverter.TryConvert(html, out string text));
        Assert.Equal("A", text);
    }

    [Fact]
    public void Every_named_entity_is_decoded()
    {
        string ampersand = "&";
        string html = "<table><tr><td>a" + ampersand + "lt;b" + ampersand + "gt;c"
            + ampersand + "quot;d" + ampersand + "#39;e" + ampersand + "apos;f</td></tr></table>";

        Assert.True(PasteHtmlTableConverter.TryConvert(html, out string text));
        Assert.Equal("a<b>c\"d'e'f", text);
    }

    [Fact]
    public void A_second_cell_starts_at_its_own_cell_tag()
    {
        const string html = "<table><tr><td>A</td><td>B</td></tr></table>";

        Assert.True(PasteHtmlTableConverter.TryConvert(html, out string text));
        Assert.Equal("A\tB", text);
    }
}
