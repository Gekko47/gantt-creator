using GanttCreator.Core;

namespace GanttCreator.Core.Tests;

/// <summary>
/// The one resolution rule behind the per-chart settings override (ADR-0078 D7).
/// </summary>
public sealed class GanttChartSettingsOverlayTests
{
    private static Dictionary<string, string> Globals() => new(StringComparer.Ordinal)
    {
        ["ChartTitle"] = "Workbook title",
        ["TimeScale"] = "Week",
        ["Margin"] = "4pt",
    };

    [Fact]
    public void An_absent_chart_returns_the_global_map()
    {
        IReadOnlyDictionary<string, string> global = Globals();

        IReadOnlyDictionary<string, string> resolved =
            GanttChartSettingsOverlay.Resolve(global, new Dictionary<GanttChartId, IReadOnlyDictionary<string, string>>(), chartId: null);

        Assert.Same(global, resolved);
    }

    [Fact]
    public void The_default_chart_returns_the_global_map_whatever_the_overrides_hold()
    {
        IReadOnlyDictionary<string, string> global = Globals();
        Dictionary<GanttChartId, IReadOnlyDictionary<string, string>> overrides = new()
        {
            [GanttChartId.Default] = new Dictionary<string, string>(StringComparer.Ordinal)
            {
                ["ChartTitle"] = "Never used",
            },
        };

        IReadOnlyDictionary<string, string> resolved =
            GanttChartSettingsOverlay.Resolve(global, overrides, GanttChartId.Default);

        Assert.Same(global, resolved);
    }

    [Fact]
    public void A_chart_override_wins_and_an_absent_key_falls_back()
    {
        GanttChartId chart = GanttChartId.New();
        Dictionary<GanttChartId, IReadOnlyDictionary<string, string>> overrides = new()
        {
            [chart] = new Dictionary<string, string>(StringComparer.Ordinal)
            {
                ["ChartTitle"] = "Chart B title",
            },
        };

        IReadOnlyDictionary<string, string> resolved =
            GanttChartSettingsOverlay.Resolve(Globals(), overrides, chart);

        Assert.Equal("Chart B title", resolved["ChartTitle"]);
        Assert.Equal("Week", resolved["TimeScale"]);
        Assert.Equal("4pt", resolved["Margin"]);
    }

    [Fact]
    public void A_chart_with_no_rows_returns_the_global_map()
    {
        GanttChartId chart = GanttChartId.New();
        IReadOnlyDictionary<string, string> global = Globals();
        Dictionary<GanttChartId, IReadOnlyDictionary<string, string>> overrides = new()
        {
            [chart] = new Dictionary<string, string>(StringComparer.Ordinal),
        };

        Assert.Same(global, GanttChartSettingsOverlay.Resolve(global, overrides, chart));
    }

    [Fact]
    public void A_null_global_map_throws()
    {
        Assert.Throws<ArgumentNullException>(() => GanttChartSettingsOverlay.Resolve(
            null!,
            new Dictionary<GanttChartId, IReadOnlyDictionary<string, string>>(),
            chartId: null));
    }

    [Fact]
    public void A_null_override_map_throws()
    {
        Assert.Throws<ArgumentNullException>(() => GanttChartSettingsOverlay.Resolve(
            Globals(),
            null!,
            chartId: null));
    }
}
