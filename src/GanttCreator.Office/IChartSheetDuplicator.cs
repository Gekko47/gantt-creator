using GanttCreator.Core;

namespace GanttCreator.Office;

/// <summary>Why a chart-sheet duplicate could not be completed.</summary>
public enum ChartDuplicateRefusal
{
    /// <summary>The command was run with no active chart to duplicate.</summary>
    NoActiveChart = 0,

    /// <summary>The Excel application object or the active workbook is absent.</summary>
    NoActiveWorkbook = 1,

    /// <summary>The source chart's worksheet or its data table could not be located.</summary>
    SourceMissing = 2,

    /// <summary>The host refused to copy the worksheet.</summary>
    CopyFailed = 3,

    /// <summary>The copy carries no data table, or its table could not be renamed to the scheme.</summary>
    TableRenameFailed = 4,

    /// <summary>The new chart identity could not be written to the copy.</summary>
    IdentityWriteFailed = 5,

    /// <summary>The target workbook or worksheet is protected (ADR-0008 D4).</summary>
    TargetProtected = 6,
}

/// <summary>The typed result of one chart-sheet duplicate.</summary>
/// <param name="Chart">The new chart when the copy succeeded, otherwise <see langword="null"/>.</param>
/// <param name="Refusal">Why the duplicate was refused, or <see langword="null"/> on success.</param>
public sealed record ChartDuplicateOutcome(GanttChartRef? Chart, ChartDuplicateRefusal? Refusal)
{
    /// <summary>Gets whether the copy was completed.</summary>
    public bool Succeeded => Refusal is null;

    /// <summary>Creates a successful outcome.</summary>
    /// <param name="chart">The new chart.</param>
    /// <returns>The successful outcome.</returns>
    public static ChartDuplicateOutcome Ok(GanttChartRef chart) => new(chart, null);

    /// <summary>Creates a refusal.</summary>
    /// <param name="refusal">The reason.</param>
    /// <returns>The refusal outcome.</returns>
    public static ChartDuplicateOutcome Refused(ChartDuplicateRefusal refusal) => new(null, refusal);
}

/// <summary>
/// Copies one chart's worksheet into a new chart: a new <c>tblGanttData_N</c> table name and a new
/// sheet-scoped <c>GanttCreator.ChartId</c> (ADR-0078 D3, D5).
/// </summary>
/// <remarks>
/// <para>
/// <b>Why a port.</b> The command is a sequence of host operations with one failure policy (roll back
/// the copy), so the policy is contract-tested over a fake and only the COM calls live in the adapter.
/// The measured copy mechanics are R11.3a's: a protected sheet copies, Excel renames the copied table
/// to a bare-digit name that is foreign to the scheme, the sheet-scoped <c>PlotAnchor</c> travels, and
/// no <c>ChartId</c> exists on the copy.
/// </para>
/// <para>
/// <b>No release window.</b> The probe measured that a protected sheet copies and that the copy comes
/// back unprotected, so the command does not release protection around the copy; the scheduled
/// refresh's arming pass protects the copy afterwards.
/// </para>
/// </remarks>
public interface IChartSheetDuplicator
{
    /// <summary>Duplicates the worksheet of <paramref name="source"/> as a new chart.</summary>
    /// <param name="source">The chart to copy.</param>
    /// <returns>The new chart, or the typed refusal.</returns>
    ChartDuplicateOutcome Duplicate(GanttChartRef source);
}
