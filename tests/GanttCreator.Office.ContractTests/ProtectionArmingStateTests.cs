using GanttCreator.Core;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// ADR-0078 D7: arming is a fact about one chart's sheet, so one chart's arming must never answer
/// for another.
/// </summary>
/// <remarks>
/// The defect this pins is silent: a single session flag made a pass on the second chart skip its
/// own arming, and the guard then refused the protected sheet the add-in had never armed. Each fact
/// below is one half of that isolation. Plan §16.11: the members are keyed by
/// <see cref="GanttChartId"/>, the arming bucket, so a caller states which bucket it means rather
/// than inheriting the default from a nullable argument.
/// </remarks>
public sealed class ProtectionArmingStateTests
{
    private static readonly GanttChartId _chartA = GanttChartId.New();

    private static readonly GanttChartId _chartB = GanttChartId.New();

    [Fact]
    public void Arming_one_chart_does_not_arm_another()
    {
        ProtectionArmingState state = new();

        state.MarkArmedFor(_chartA);

        Assert.True(state.IsArmedFor(_chartA));
        Assert.False(state.IsArmedFor(_chartB));
        Assert.False(state.IsArmedFor(GanttChartId.Default));
    }

    [Fact]
    public void The_parameterless_members_address_the_default_chart()
    {
        ProtectionArmingState state = new();

        state.MarkArmed();

        Assert.True(state.IsArmed);
        Assert.True(state.IsArmedFor(GanttChartId.Default));

        state.Invalidate();

        Assert.False(state.IsArmed);
        Assert.False(state.IsArmedFor(GanttChartId.Default));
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

    /// <summary>
    /// Plan §16.11: the null-to-default rule is one named function, so a caller states which bucket
    /// it means. A window over the configuration worksheet has no chart and arms the default.
    /// </summary>
    [Fact]
    public void The_arming_key_is_the_chart_id_and_a_chartless_window_arms_the_default()
    {
        GanttChartRef chartA = new(_chartA, "Gantt A", "tblGanttData_2");

        Assert.Equal(GanttChartId.Default, ProtectionArmingState.ArmingKeyFor(chart: null));
        Assert.Equal(_chartA, ProtectionArmingState.ArmingKeyFor(chartA));
    }

    /// <summary>
    /// The key function must address exactly the bucket the chart used to name, or the release
    /// window and the arming pass would keep two memories that happen to hold the same ids.
    /// </summary>
    [Fact]
    public void The_arming_key_addresses_the_same_bucket_the_chart_named()
    {
        ProtectionArmingState state = new();
        GanttChartRef chartA = new(_chartA, "Gantt A", "tblGanttData_2");

        state.MarkArmedFor(ProtectionArmingState.ArmingKeyFor(chartA));

        Assert.True(state.IsArmedFor(_chartA));
        Assert.False(state.IsArmedFor(ProtectionArmingState.ArmingKeyFor(chart: null)));

        state.InvalidateFor(ProtectionArmingState.ArmingKeyFor(chartA));

        Assert.False(state.IsArmedFor(_chartA));
    }
}
