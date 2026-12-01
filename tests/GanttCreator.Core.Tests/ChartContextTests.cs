using GanttCreator.Core;

namespace GanttCreator.Core.Tests;

/// <summary>
/// ADR-0078 and plan §15.4: one value crosses every layer of an operation, and it cannot be built
/// without the chart that operation acts on.
/// </summary>
/// <remarks>
/// The null guard is the point of the type. A bare <see cref="GanttChartRef"/> parameter can be
/// replaced by <see langword="null"/> at a call site and still compile, and a null chart has always
/// meant "the workbook's first chart" — the silent wrong target ADR-0078 D4 refuses.
/// </remarks>
public sealed class ChartContextTests
{
    private static readonly GanttChartRef _chart =
        new(GanttChartId.New(), "Gantt Data (2)", "tblGanttData_2");

    [Fact]
    public void Create_carries_the_chart_the_operation_acts_on()
    {
        ChartContext context = ChartContext.Create(_chart);

        Assert.Equal(_chart, context.Chart);
        Assert.Same(_chart, context.Chart);
    }

    /// <summary>
    /// Positive test for the null guard: a caller with no chart gets an exception naming the
    /// parameter, not a context that silently addresses the first chart.
    /// </summary>
    [Fact]
    public void Create_refuses_a_null_chart()
    {
        ArgumentNullException exception =
            Assert.Throws<ArgumentNullException>(() => ChartContext.Create(chart: null));

        Assert.Equal("chart", exception.ParamName);
    }

    /// <summary>
    /// The default chart is a real chart, not the absence of one, so its ref passes the guard.
    /// </summary>
    [Fact]
    public void Create_admits_the_default_chart_its_ref_names()
    {
        GanttChartRef defaultChart = new(
            GanttChartId.Default,
            GanttWorkbookContract.GanttSheetLabel,
            GanttTableSchema.TableName);

        ChartContext context = ChartContext.Create(defaultChart);

        Assert.Equal(GanttChartId.Default, context.Chart.Id);
    }
}
