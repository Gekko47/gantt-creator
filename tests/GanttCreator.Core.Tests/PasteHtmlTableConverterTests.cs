using GanttCreator.Core.Paste;

namespace GanttCreator.Core.Tests;

public class PasteHtmlTableConverterTests
{
    [Fact]
    public void First_table_becomes_tab_separated_text()
    {
        string html =
            "<table><tr><th>Description</th><th>Start</th><th>Finish</th></tr>"
            + "<tr><td>Design</td><td>2024-01-01</td><td>2024-01-05</td></tr></table>";

        Assert.True(PasteHtmlTableConverter.TryConvert(html, out string text));
        Assert.Equal(
            "Description\tStart\tFinish\nDesign\t2024-01-01\t2024-01-05",
            text);
    }

    [Fact]
    public void Cell_markup_and_entities_are_cleaned()
    {
        string ampersand = string.Concat("&", "amp;");
        string nonBreaking = string.Concat("&", "nbsp;");
        string html = $"<table><tr><td><b>Design</b>{nonBreaking}{ampersand} build</td></tr></table>";

        Assert.True(PasteHtmlTableConverter.TryConvert(html, out string text));
        Assert.Equal("Design & build", text);
    }

    [Fact]
    public void Text_without_a_table_is_refused()
    {
        Assert.False(PasteHtmlTableConverter.TryConvert("<p>No table</p>", out string text));
        Assert.Empty(text);
    }

    [Fact]
    public void Converted_table_parses_as_a_paste()
    {
        string html =
            "<table><tr><td>Design</td><td>2024-01-01</td><td>2024-01-05</td></tr></table>";

        Assert.True(PasteHtmlTableConverter.TryConvert(html, out string text));
        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Equal(1, result.Summary.RowsToWrite);
        Assert.Equal(GanttEntityType.AsPlannedActivity, Assert.Single(result.IncludedRows).Type);
    }
}
