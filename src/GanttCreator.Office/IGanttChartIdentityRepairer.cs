namespace GanttCreator.Office;

/// <summary>Why a chart-identity repair could not run (ADR-0078 D9).</summary>
public enum GanttChartIdentityRepairRefusal
{
    /// <summary>Excel has no active workbook.</summary>
    NoActiveWorkbook = 0,

    /// <summary>A sheet the enumerator named is no longer in the workbook.</summary>
    SheetMissing = 1,

    /// <summary>The copy carries no table, so it cannot be proved a chart.</summary>
    NotAChart = 2,

    /// <summary>A table rename or identity write was refused by the host.</summary>
    WriteFailed = 3,
}

/// <summary>The typed result of one identity repair pass.</summary>
/// <param name="RepairedCount">How many copied sheets were given a fresh identity.</param>
/// <param name="Refusal">Why the pass stopped early, or <see langword="null"/> on success.</param>
public sealed record GanttChartIdentityRepairOutcome(
    int RepairedCount,
    GanttChartIdentityRepairRefusal? Refusal)
{
    /// <summary>Whether the pass ran to completion.</summary>
    public bool Succeeded => Refusal is null;

    /// <summary>Creates a success outcome.</summary>
    /// <param name="repairedCount">How many sheets were repaired.</param>
    /// <returns>The outcome.</returns>
    public static GanttChartIdentityRepairOutcome Ok(int repairedCount) => new(repairedCount, null);

    /// <summary>Creates a refusal outcome.</summary>
    /// <param name="refusal">Why the pass stopped.</param>
    /// <returns>The outcome.</returns>
    public static GanttChartIdentityRepairOutcome Refused(GanttChartIdentityRepairRefusal refusal) =>
        new(0, refusal);
}

/// <summary>
/// Gives every native-copied chart sheet a fresh identity and a contract table name (ADR-0078 D9).
/// </summary>
/// <remarks>
/// The repair is what makes a hand-made "Move or Copy" a chart the add-in can resolve: a copied sheet
/// keeps the source's <c>GanttCreator.ChartId</c> and Excel forces its table to a name outside the
/// contract scheme, so both halves are needed. Every row is preserved; only the table's name and the
/// sheet-scoped identity change.
/// </remarks>
public interface IGanttChartIdentityRepairer
{
    /// <summary>Repairs every ambiguous chart identity in the active workbook.</summary>
    /// <returns>The typed outcome.</returns>
    GanttChartIdentityRepairOutcome Repair();
}
