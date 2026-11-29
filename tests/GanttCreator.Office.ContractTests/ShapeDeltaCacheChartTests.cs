using GanttCreator.Core;
using GanttCreator.Core.Scene;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// R11.3d: the delta cache keeps one bucket per chart, so a pass on one chart never treats
/// another chart's identically-named shapes as already current (ADR-0078 D7).
/// </summary>
public sealed class ShapeDeltaCacheChartTests
{
    private static GanttChartRef Chart(string sheet, string table) =>
        new(GanttChartId.New(), sheet, table);

    private static OfficeShapeRequest Bar(string id, double left) => new(
        id,
        OfficeShapeKind.Rectangle,
        new OfficeShapeGeometry(Bounds: new RectD(left, 10, 50, 20)),
        ZLayer.ActivityBody);

    [Fact]
    public void A_snapshot_for_one_chart_is_not_returned_for_another()
    {
        GanttChartRef first = Chart("Gantt Data", "tblGanttData");
        GanttChartRef second = Chart("Gantt Data (2)", "tblGanttData_2");
        ShapeDeltaCache cache = new();

        cache.CommitFor(first, [Bar("row-1:bar", 10)]);

        Assert.NotNull(cache.SnapshotFor(first));
        Assert.Null(cache.SnapshotFor(second));
    }

    [Fact]
    public void A_commit_for_one_chart_does_not_replace_another()
    {
        GanttChartRef first = Chart("Gantt Data", "tblGanttData");
        GanttChartRef second = Chart("Gantt Data (2)", "tblGanttData_2");
        ShapeDeltaCache cache = new();
        cache.CommitFor(first, [Bar("row-1:bar", 10)]);
        cache.CommitFor(second, [Bar("row-1:bar", 90)]);

        ShapeDeltaSnapshot firstSnapshot = cache.SnapshotFor(first)!;
        ShapeDeltaSnapshot secondSnapshot = cache.SnapshotFor(second)!;

        Assert.Equal(["row-1:bar"], firstSnapshot.BackToFront);
        Assert.Equal(["row-1:bar"], secondSnapshot.BackToFront);
        Assert.NotEqual(
            firstSnapshot.Signatures["row-1:bar"],
            secondSnapshot.Signatures["row-1:bar"]);
    }

    [Fact]
    public void InvalidateFor_leaves_another_chart_intact()
    {
        GanttChartRef first = Chart("Gantt Data", "tblGanttData");
        GanttChartRef second = Chart("Gantt Data (2)", "tblGanttData_2");
        ShapeDeltaCache cache = new();
        cache.CommitFor(first, [Bar("row-1:bar", 10)]);
        cache.CommitFor(second, [Bar("row-1:bar", 90)]);

        cache.InvalidateFor(first);

        Assert.Null(cache.SnapshotFor(first));
        Assert.NotNull(cache.SnapshotFor(second));
    }

    [Fact]
    public void Invalidate_clears_every_chart()
    {
        GanttChartRef first = Chart("Gantt Data", "tblGanttData");
        GanttChartRef second = Chart("Gantt Data (2)", "tblGanttData_2");
        ShapeDeltaCache cache = new();
        cache.CommitFor(first, [Bar("row-1:bar", 10)]);
        cache.CommitFor(second, [Bar("row-1:bar", 90)]);

        cache.Invalidate();

        Assert.Null(cache.SnapshotFor(first));
        Assert.Null(cache.SnapshotFor(second));
    }

    [Fact]
    public void The_legacy_snapshot_addresses_the_default_bucket()
    {
        ShapeDeltaCache cache = new();
        cache.Commit([Bar("row-1:bar", 10)]);

        Assert.NotNull(cache.Snapshot);
        Assert.Equal(cache.Snapshot, cache.SnapshotFor(chart: null));
        Assert.Null(cache.SnapshotFor(Chart("Gantt Data (2)", "tblGanttData_2")));
    }
}
