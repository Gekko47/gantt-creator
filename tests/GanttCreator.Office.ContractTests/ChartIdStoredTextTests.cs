using GanttCreator.Core;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// ADR-0078 D2: reading a chart identity out of the <c>="…"</c> form the host reports.
/// </summary>
/// <remarks>
/// The extraction is the half of the locator that can be proved without Excel. A name that refers to
/// a cell, or an empty string, must not be mistaken for an identity: the caller then treats the sheet
/// as the default chart and the integrity checker owns the damage.
/// </remarks>
public class ChartIdStoredTextTests
{
    [Fact]
    public void A_quoted_identity_is_extracted()
    {
        string stored = "=\"" + GanttChartId.New().Value + "\"";

        Assert.True(ExcelGanttChartLocator.TryReadStoredText(stored, out string text));
        Assert.True(GanttChartId.TryParse(text, out _));
    }

    [Fact]
    public void The_leading_equals_sign_is_optional()
    {
        Assert.True(ExcelGanttChartLocator.TryReadStoredText("\"default\"", out string text));
        Assert.Equal(GanttChartId.DefaultValue, text);
    }

    [Fact]
    public void Surrounding_whitespace_is_ignored()
    {
        Assert.True(ExcelGanttChartLocator.TryReadStoredText("  =\"default\"  ", out string text));
        Assert.Equal(GanttChartId.DefaultValue, text);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("=\"\"")]
    [InlineData("=")]
    public void An_empty_reference_yields_nothing(string? refersTo) =>
        Assert.False(ExcelGanttChartLocator.TryReadStoredText(refersTo, out _));

    [Fact]
    public void A_cell_reference_is_returned_verbatim_so_the_identity_parser_can_refuse_it()
    {
        Assert.True(ExcelGanttChartLocator.TryReadStoredText("=Sheet1!$A$1", out string text));
        Assert.False(GanttChartId.TryParse(text, out _));
    }
}
