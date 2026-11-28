namespace GanttCreator.Core.Tests;

/// <summary>
/// ADR-0078 D2: the sheet-scoped defined name that carries a chart's identity.
/// </summary>
/// <remarks>
/// The host reports a sheet-scoped name either as its local text or with a sheet
/// qualifier, so both forms are exercised, and the predicate must not confuse the
/// chart identity with the plot anchor or the configuration sheet.
/// </remarks>
public class GanttWorkbookChartIdNameTests
{
    [Fact]
    public void The_local_form_is_the_chart_identity() =>
        Assert.True(GanttWorkbookContract.IsChartIdName(GanttWorkbookContract.ChartIdDefinedName));

    [Fact]
    public void A_sheet_qualified_form_is_the_chart_identity()
    {
        string qualified = "'Gantt Data (2)'!" + GanttWorkbookContract.ChartIdDefinedName;

        Assert.True(GanttWorkbookContract.IsChartIdName(qualified));
    }

    [Fact]
    public void The_name_is_case_insensitive()
    {
        Assert.True(GanttWorkbookContract.IsChartIdName(
            GanttWorkbookContract.ChartIdDefinedName.ToUpperInvariant()));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("GanttCreator.ChartId_old")]
    [InlineData("GanttCreator.PlotAnchor")]
    [InlineData("GanttCreator.TypeOptions")]
    public void Anything_else_is_not_the_chart_identity(string? nameText) =>
        Assert.False(GanttWorkbookContract.IsChartIdName(nameText));

    [Fact]
    public void The_chart_identity_name_is_not_a_sheet_name()
    {
        // A copy-paste that pointed the sheet predicates at the defined name would make
        // a worksheet unrecognisable and the locator's identity rule unreachable.
        Assert.False(GanttWorkbookContract.IsConfigSheetName(GanttWorkbookContract.ChartIdDefinedName));
        Assert.False(GanttWorkbookContract.IsGanttSheetLabel(GanttWorkbookContract.ChartIdDefinedName));
    }

    [Fact]
    public void The_chart_identity_and_the_plot_anchor_are_different_names()
    {
        Assert.False(GanttWorkbookContract.IsChartIdName(GanttWorkbookContract.PlotAnchorDefinedName));
        Assert.False(GanttWorkbookContract.IsPlotAnchorName(GanttWorkbookContract.ChartIdDefinedName));
    }
}
