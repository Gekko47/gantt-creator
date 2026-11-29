using GanttCreator.Core;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// ADR-0078 D7: arming is a fact about one chart's sheet, so one chart's arming must never answer
/// for another.
/// </summary>
/// <remarks>
/// The defect this pins is silent: a single session flag made a pass on the second chart skip its
/// own arming, and the guard then refused the protected sheet the add-in had never armed. Each fact
/// below is one half of that isolation.
/// </remarks>
public sealed class ProtectionArmingStateTests
{
    private static readonly GanttChartRef _chartA = new(GanttChartId.New(), "Gantt A", "tblGanttData_2");

    private static readonly GanttChartRef _chartB = new(GanttChartId.New(), "Gantt B", "tblGanttData_3");

    [Fact]
    public void Arming_one_chart_does_not_arm_another()
    {
        ProtectionArmingState state = new();

        state.MarkArmedFor(_chartA);

        Assert.True(state.IsArmedFor(_chartA));
        Assert.False(state.IsArmedFor(_chartB));
        Assert.False(state.IsArmedFor(chart: null));
    }

    [Fact]
    public void The_parameterless_members_address_the_default_chart()
    {
        ProtectionArmingState state = new();
        GanttChartRef defaultChart = new(GanttChartId.Default, "Gantt", GanttTableSchema.TableName);

        state.MarkArmed();

        Assert.True(state.IsArmed);
        Assert.True(state.IsArmedFor(chart: null));
        Assert.True(state.IsArmedFor(defaultChart));

        state.Invalidate();

        Assert.False(state.IsArmed);
        Assert.False(state.IsArmedFor(defaultChart));
    }

    [Fact]
    public void Invalidating_one_chart_leaves_another_armed()
    {
        ProtectionArmingState state = new();
        state.MarkArmedFor(_chartA);
        state.MarkArmedFor(_chartB);

        state.InvalidateFor(_chartA);

        Assert.False(state.IsArmedFor(_chartA));
        Assert.True(state.IsArmedFor(_chartB));
    }

    [Fact]
    public void Invalidating_everything_clears_every_chart_and_the_default()
    {
        ProtectionArmingState state = new();
        state.MarkArmed();
        state.MarkArmedFor(_chartA);
        state.MarkArmedFor(_chartB);

        state.InvalidateAll();

        Assert.False(state.IsArmed);
        Assert.False(state.IsArmedFor(_chartA));
        Assert.False(state.IsArmedFor(_chartB));
    }
}
