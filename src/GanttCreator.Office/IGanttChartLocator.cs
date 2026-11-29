using GanttCreator.Core;

namespace GanttCreator.Office;

/// <summary>
/// Resolves which chart sheet a workbook has and which one a command may act on (ADR-0078 D4).
/// </summary>
/// <remarks>
/// <para>
/// This is the single answer to "which table is the Gantt table" once more than one chart exists. The
/// adapter threading in R11.3b replaces every adapter's own table walk with a call here; until that
/// lands, the single implementation is the seam and the readers are unchanged, which is deliberate:
/// a half-threaded locator is exactly the split-brain the ADR forbids.
/// </para>
/// <para>
/// A command with no active chart refuses. <see cref="FindActiveChart"/> returns
/// <see langword="null"/> rather than choosing the first chart, because choosing would write to a
/// sheet the user is not looking at.
/// </para>
/// </remarks>
public interface IGanttChartLocator
{
    /// <summary>
    /// The chart the active sheet names, or the only chart when there is exactly one.
    /// </summary>
    /// <returns>The resolved chart, or <see langword="null"/> when none can be named.</returns>
    GanttChartRef? FindActiveChart();

    /// <summary>
    /// Every chart in the active workbook, ordered by table ordinal and then sheet name.
    /// </summary>
    /// <returns>The resolved charts; empty when the workbook has none.</returns>
    IReadOnlyList<GanttChartRef> FindAllCharts();

    /// <summary>
    /// Worksheets that duplicate another sheet's stored chart identity (ADR-0078 D9).
    /// </summary>
    /// <returns>
    /// One entry per native-copied sheet, ordered by sheet name; empty when no identity is shared.
    /// </returns>
    /// <remarks>
    /// Only the add-in writes <c>GanttCreator.ChartId</c> and the Duplicate command always writes a
    /// fresh one, so a non-default id carried by two sheets is a hand-made "Move or Copy". The sheet
    /// whose table is not contract-named is the copy: the original keeps <c>tblGanttData[_N]</c>, and
    /// Excel forces the copied table to a new name. A shared id with no contract-named sheet is not
    /// reported here — neither sheet is a chart, so there is nothing to prove a copy of.
    /// </remarks>
    IReadOnlyList<GanttChartAmbiguousCopy> FindAmbiguousCopies();

    /// <summary>
    /// The chart a worksheet names.
    /// </summary>
    /// <param name="sheetName">The worksheet name.</param>
    /// <returns>The matching chart, or <see langword="null"/>.</returns>
    GanttChartRef? FindChartForSheet(string sheetName);
}

/// <summary>
/// A worksheet that carries a chart id another sheet also carries (ADR-0078 D9).
/// </summary>
/// <param name="SheetName">The copied worksheet's live name.</param>
/// <param name="TableName">
/// The copied sheet's first table, or <see langword="null"/> when it carries none. The repair renames
/// it to the next free contract name.
/// </param>
/// <param name="SharedId">The identity the copy kept from its source.</param>
public sealed record GanttChartAmbiguousCopy(string SheetName, string? TableName, GanttChartId SharedId);
