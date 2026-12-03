using GanttCreator.Core.Paste;

namespace GanttCreator.Core.Tests;

public sealed class PasteHtmlTableConverterEdgeTests
{
    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("\t\r\n")]
    public void TryConvert_returns_false_for_blank_html(string? html)
    {
        Assert.False(PasteHtmlTableConverter.TryConvert(html, out string tableText));
        Assert.Equal(string.Empty, tableText);
    }

    [Theory]
    [InlineData("<table></table>")]
    [InlineData("<table>\n</table>")]
    [InlineData("<table><tr></tr></table>")]
    public void TryConvert_returns_false_for_a_table_without_cells(string html)
    {
        Assert.False(PasteHtmlTableConverter.TryConvert(html, out string tableText));
        Assert.Equal(string.Empty, tableText);
    }

    [Fact]
    public void TryConvert_returns_false_when_the_cell_tag_closes_after_the_row_ends() =>
        Assert.False(PasteHtmlTableConverter.TryConvert("<table><tr><td x</tr></table>", out _));

    [Fact]
    public void TryConvert_keeps_an_empty_cell_when_the_cell_tag_is_unclosed()
    {
        Assert.True(PasteHtmlTableConverter.TryConvert("<table><tr><td", out string tableText));
        Assert.Equal(string.Empty, tableText);
    }

    [Fact]
    public void TryConvert_keeps_an_empty_cell_that_ends_at_the_row_end()
    {
        Assert.True(PasteHtmlTableConverter.TryConvert("<table><tr><td></tr></table>", out string tableText));
        Assert.Equal(string.Empty, tableText);
    }

    [Fact]
    public void TryConvert_ignores_a_cell_that_starts_after_the_row_end()
    {
        Assert.False(PasteHtmlTableConverter.TryConvert(
            "<table><tr>plain text</tr><td>x</td></table>", out _));
    }

    [Fact]
    public void TryConvert_reads_header_cells()
    {
        Assert.True(PasteHtmlTableConverter.TryConvert(
            "<table><tr><th>Name</th><th>Start</th></tr></table>", out string tableText));
        Assert.Equal("Name\tStart", tableText);
    }

    [Fact]
    public void TryConvert_rejects_a_tag_name_that_only_starts_with_the_element_name()
    {
        Assert.False(PasteHtmlTableConverter.TryConvert(
            "<tablerow><tr><td>x</td></tr></table>", out _));
    }
}
