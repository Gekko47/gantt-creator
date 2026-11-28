namespace GanttCreator.Core.Tests;

/// <summary>
/// ADR-0078 D1/D4: one resolved chart carries its identity, its sheet, and its table.
/// </summary>
public class GanttChartRefTests
{
    [Fact]
    public void A_resolved_chart_keeps_its_parts()
    {
        GanttChartId id = GanttChartId.New();
        GanttChartRef chart = new(id, "Gantt Data (2)", GanttChartContract.TableNameForOrdinal(2));

        Assert.Equal(id, chart.Id);
        Assert.Equal("Gantt Data (2)", chart.SheetName);
        Assert.Equal(GanttChartContract.TableNameForOrdinal(2), chart.DataTableName);
        Assert.False(chart.IsDefault);
    }

    [Fact]
    public void The_default_chart_is_recognised()
    {
        GanttChartRef chart = new(
            GanttChartId.Default,
            GanttWorkbookContract.GanttSheetLabel,
            GanttChartContract.TableNameForOrdinal(1));

        Assert.True(chart.IsDefault);
    }

    [Fact]
    public void A_null_identity_is_refused()
    {
        Assert.Throws<ArgumentNullException>(() =>
            _ = new GanttChartRef(null!, "Sheet", GanttTableSchema.TableName));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    public void A_blank_sheet_name_is_refused(string? sheetName)
    {
        Assert.ThrowsAny<ArgumentException>(() =>
            _ = new GanttChartRef(GanttChartId.Default, sheetName!, GanttTableSchema.TableName));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    public void A_blank_table_name_is_refused(string? tableName)
    {
        Assert.ThrowsAny<ArgumentException>(() =>
            _ = new GanttChartRef(GanttChartId.Default, "Sheet", tableName!));
    }

    [Fact]
    public void Two_charts_with_the_same_parts_are_equal()
    {
        GanttChartId id = GanttChartId.New();

        Assert.Equal(
            new GanttChartRef(id, "Sheet", GanttTableSchema.TableName),
            new GanttChartRef(id, "Sheet", GanttTableSchema.TableName));
    }
}
