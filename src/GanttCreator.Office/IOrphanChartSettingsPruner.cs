namespace GanttCreator.Office;

/// <summary>Why an orphan chart-settings prune could not run (ADR-0078 D11).</summary>
public enum OrphanChartSettingsPruneRefusal
{
    /// <summary>Excel has no active workbook.</summary>
    NoActiveWorkbook = 0,

    /// <summary>The target is protected in a way this add-in cannot release.</summary>
    TargetProtected = 1,

    /// <summary>The configuration catalogue could not be read.</summary>
    CatalogueUnreadable = 2,

    /// <summary>A settings row could not be removed.</summary>
    WriteFailed = 3,

    /// <summary>A persisted highlight name could not be removed.</summary>
    NameDeleteFailed = 4,
}

/// <summary>The typed result of one orphan prune pass.</summary>
/// <param name="PrunedCount">How many chart ids had their settings rows and highlight name removed.</param>
/// <param name="Refusal">Why the pass stopped early, or <see langword="null"/> on success.</param>
public sealed record OrphanChartSettingsPruneOutcome(
    int PrunedCount,
    OrphanChartSettingsPruneRefusal? Refusal)
{
    /// <summary>Whether the pass ran to completion.</summary>
    public bool Succeeded => Refusal is null;

    /// <summary>Creates a success outcome.</summary>
    /// <param name="prunedCount">How many chart ids were pruned.</param>
    /// <returns>The outcome.</returns>
    public static OrphanChartSettingsPruneOutcome Ok(int prunedCount) => new(prunedCount, null);

    /// <summary>Creates a refusal outcome.</summary>
    /// <param name="refusal">Why the pass stopped.</param>
    /// <returns>The outcome.</returns>
    public static OrphanChartSettingsPruneOutcome Refused(OrphanChartSettingsPruneRefusal refusal) =>
        new(0, refusal);
}

/// <summary>
/// Removes the settings rows and persisted highlight name of every chart no sheet carries
/// (ADR-0078 D11).
/// </summary>
/// <remarks>
/// Runs only after the user confirms the plan, because it deletes their overrides. The two halves are
/// pruned together — an orphan's overrides and its highlight name describe one chart, and leaving one
/// behind would be state that can never load again.
/// </remarks>
public interface IOrphanChartSettingsPruner
{
    /// <summary>Prunes every orphaned chart's settings rows and highlight name.</summary>
    /// <returns>The typed outcome.</returns>
    OrphanChartSettingsPruneOutcome Prune();
}
