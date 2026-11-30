namespace GanttCreator.Core;

/// <summary>
/// One observed chart sheet, as the Office layer enumerates it (ADR-0078 D4).
/// </summary>
/// <param name="SheetName">The live worksheet name.</param>
/// <param name="TableName">The live data-table name, matching the contract scheme.</param>
/// <param name="Id">
/// The sheet's stored identity, or <see cref="GanttChartId.Default"/> when the sheet carries none.
/// </param>
public sealed record GanttChartObservation(string SheetName, string TableName, GanttChartId Id);

/// <summary>
/// The pure resolution rules behind <c>IGanttChartLocator</c>: which chart a workbook has, which one
/// a sheet names, and which one a command may act on.
/// </summary>
/// <remarks>
/// <para>
/// Kept Office-free so the rules are testable without a host. The Office adapter only enumerates
/// observations and calls these three methods; that split is what lets the locator be reviewed and
/// mutated without Excel, and it is the seam the adapter threading consumes next.
/// </para>
/// <para>
/// <b>Ambiguity refuses rather than guesses.</b> With several charts and no active one,
/// <see cref="FindActive"/> returns <see langword="null"/>: ADR-0078 D4 says a command with no active
/// chart refuses, and picking the "first" chart would be a silent wrong-target write.
/// </para>
/// </remarks>
public static class GanttChartResolution
{
    /// <summary>
    /// Turns observations into resolved charts, ordered deterministically.
    /// </summary>
    /// <param name="observations">Every worksheet that carries a contract data table.</param>
    /// <returns>The charts, ordered by table ordinal and then by sheet name.</returns>
    /// <exception cref="ArgumentNullException">Thrown when <paramref name="observations"/> is null.</exception>
    /// <exception cref="ArgumentException">
    /// Thrown when an observation names a table outside the contract scheme, which would mean the
    /// enumerator handed over a foreign table.
    /// </exception>
    /// <remarks>
    /// The order is the table ordinal, so <c>tblGanttData</c> precedes <c>tblGanttData_2</c>; two
    /// observations claiming one ordinal fall back to the sheet name, which keeps the result stable
    /// for a given workbook. The order is presentation, never a resolution rule: nothing may act on
    /// "the first chart" without an active-sheet answer.
    /// </remarks>
    public static IReadOnlyList<GanttChartRef> Resolve(IEnumerable<GanttChartObservation> observations)
    {
        ArgumentNullException.ThrowIfNull(observations);

        List<GanttChartRef> charts = [];
        foreach (GanttChartObservation observation in observations)
        {
            ArgumentNullException.ThrowIfNull(observation);
            if (!GanttChartContract.TryParseTableOrdinal(observation.TableName, out _))
            {
                throw new ArgumentException(
                    $"Table '{observation.TableName}' on sheet '{observation.SheetName}' is not a contract data table.",
                    nameof(observations));
            }

            charts.Add(new GanttChartRef(observation.Id, observation.SheetName, observation.TableName));
        }

        return
        [
            .. charts
                .Select(chart => (Chart: chart, Ordinal: OrdinalOf(chart.DataTableName)))
                .OrderBy(entry => entry.Ordinal)
                .ThenBy(entry => entry.Chart.SheetName, StringComparer.OrdinalIgnoreCase)
                .ThenBy(entry => entry.Chart.SheetName, StringComparer.Ordinal)
                .Select(entry => entry.Chart)
        ];
    }

    /// <summary>
    /// The chart the active sheet names, or <see langword="null"/> when it names none.
    /// </summary>
    /// <param name="charts">The resolved charts.</param>
    /// <param name="activeSheetName">The active worksheet name, or null.</param>
    /// <returns>The matching chart, or <see langword="null"/>.</returns>
    /// <exception cref="ArgumentNullException">Thrown when <paramref name="charts"/> is null.</exception>
    /// <remarks>
    /// <b>No "only chart" fallback.</b> A sheet that names no chart is not a chart sheet, so a
    /// ribbon command must refuse there even when the workbook holds exactly one chart. The old
    /// fallback resolved that one chart from any sheet, which let a command edit a chart the user
    /// was not looking at and (through the post-move selection) switch the active sheet to it.
    /// The automatic refresh keeps its chartless path through its own parameterless overload, so
    /// nothing about a one-chart workbook's rendering depends on this resolver guessing.
    /// </remarks>
    public static GanttChartRef? FindActive(
        IReadOnlyList<GanttChartRef> charts,
        string? activeSheetName)
    {
        ArgumentNullException.ThrowIfNull(charts);

        return FindForSheet(charts, activeSheetName);
    }

    /// <summary>
    /// The ordinal a contract table name encodes, or the maximum when it does not match.
    /// </summary>
    /// <param name="tableName">The table name carried by a resolved chart.</param>
    /// <returns>The one-based ordinal, or <see cref="int.MaxValue"/>.</returns>
    /// <remarks>
    /// <see cref="Resolve"/> has already refused a non-contract name, so the fallback is unreachable
    /// there; it exists so ordering cannot throw if this helper is reused.
    /// </remarks>
    private static int OrdinalOf(string tableName) =>
        GanttChartContract.TryParseTableOrdinal(tableName, out int ordinal) ? ordinal : int.MaxValue;

    /// <summary>
    /// Whether a live sheet and table are the requested chart's.
    /// </summary>
    /// <param name="chart">The requested chart, or <see langword="null"/>.</param>
    /// <param name="sheetName">The candidate worksheet name.</param>
    /// <param name="tableName">The candidate data-table name.</param>
    /// <returns>
    /// <see langword="true"/> when no chart was requested, or when the candidate is that chart's.
    /// </returns>
    /// <remarks>
    /// <para>
    /// <b>The table name is the identity; the sheet name is a hint.</b> A contract data-table name encodes the
    /// chart's ordinal and is unique in a workbook, so it alone says which chart a located table is. The sheet
    /// name is cosmetic — a user can rename a worksheet at any time — so requiring both names meant a chart
    /// captured before a rename stopped resolving at the very first filter, and the pass refused with
    /// "table missing" even though the table was right there under a new sheet name (owner report 2026-11-30).
    /// </para>
    /// <para>
    /// A different chart's table is still refused: its name does not match. The sheet fallback exists only for
    /// a chart reference that carries no table name.
    /// </para>
    /// </remarks>
    public static bool Matches(GanttChartRef? chart, string sheetName, string tableName) =>
        chart is null
        || (!string.IsNullOrEmpty(tableName)
            && string.Equals(chart.DataTableName, tableName, StringComparison.OrdinalIgnoreCase))
        || (chart.DataTableName.Length == 0
            && string.Equals(chart.SheetName, sheetName, StringComparison.OrdinalIgnoreCase));

    /// <summary>
    /// The chart a sheet names.
    /// </summary>
    /// <param name="charts">The resolved charts.</param>
    /// <param name="sheetName">The worksheet name, or null.</param>
    /// <returns>The matching chart, or <see langword="null"/>.</returns>
    /// <exception cref="ArgumentNullException">Thrown when <paramref name="charts"/> is null.</exception>
    /// <remarks>
    /// Matching is case-insensitive because Excel preserves whatever case a sheet was created or
    /// renamed with, and a sheet name is the cosmetic member of the triple. A null or blank name names
    /// nothing.
    /// </remarks>
    public static GanttChartRef? FindForSheet(IReadOnlyList<GanttChartRef> charts, string? sheetName)
    {
        ArgumentNullException.ThrowIfNull(charts);

        if (string.IsNullOrWhiteSpace(sheetName))
        {
            return null;
        }

        foreach (GanttChartRef chart in charts)
        {
            if (string.Equals(chart.SheetName, sheetName, StringComparison.OrdinalIgnoreCase))
            {
                return chart;
            }
        }

        return null;
    }
}
