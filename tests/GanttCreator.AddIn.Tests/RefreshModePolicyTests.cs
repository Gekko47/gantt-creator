namespace GanttCreator.AddIn.Tests;

/// <summary>
/// The four values the manual and automatic refresh differ by, in one place (plan §12.3).
/// </summary>
/// <remarks>
/// The two entry points used to be two near-identical bodies differing only by these literals. One
/// owner means a future difference cannot be added to one body only, and it can be asserted without
/// an Excel host.
/// </remarks>
public sealed class RefreshModePolicyTests
{
    [Fact]
    public void Manual_repairs_both_optional_repairs_and_measures()
    {
        RefreshSheetCommand.RefreshPolicy policy = RefreshSheetCommand.PolicyFor(RefreshSheetCommand.RefreshMode.Manual);

        Assert.True(policy.RepairCells);
        Assert.True(policy.RepairColumnClassification);
        Assert.False(policy.UseDeltaCache);
        Assert.False(policy.Automatic);
    }

    [Fact]
    public void Automatic_declines_both_repairs_and_keeps_the_delta_cache()
    {
        RefreshSheetCommand.RefreshPolicy policy =
            RefreshSheetCommand.PolicyFor(RefreshSheetCommand.RefreshMode.Automatic);

        Assert.False(policy.RepairCells);
        Assert.False(policy.RepairColumnClassification);
        Assert.True(policy.UseDeltaCache);
        Assert.True(policy.Automatic);
    }
}
