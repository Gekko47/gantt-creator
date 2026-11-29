using GanttCreator.Core;
using Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

/// <summary>
/// The COM seams one workbook traversal uses.
/// </summary>
/// <remarks>
/// <para>
/// The indexers exist for tests: an expression tree cannot contain a COM indexed
/// property, and the adapter contract tests substitute the whole graph through these
/// members. <see cref="ReleaseAcquired"/> is the adapter's own release policy, so a
/// derived adapter can record what was released instead of freeing a test mock.
/// </para>
/// <para>
/// Implemented explicitly where the members are internal, so a public adapter does not
/// grow five public methods it never meant to offer.
/// </para>
/// </remarks>
internal interface ITableWalkSeams
{
    /// <summary>Reads the sheet count. Test seam over <c>Sheets.Count</c>.</summary>
    /// <param name="sheets">The workbook's sheets.</param>
    /// <returns>The number of entries.</returns>
    int GetSheetCount(Sheets sheets);

    /// <summary>Reads a sheet by one-based index. Test seam over <c>Sheets.Item</c>.</summary>
    /// <param name="sheets">The workbook's sheets.</param>
    /// <param name="index">The one-based index.</param>
    /// <returns>The entry, or <see langword="null"/>.</returns>
    object? GetSheetAt(Sheets sheets, int index);

    /// <summary>Reads the table count. Test seam over <c>ListObjects.Count</c>.</summary>
    /// <param name="objects">The sheet's table collection.</param>
    /// <returns>The number of tables.</returns>
    int GetListObjectCount(ListObjects objects);

    /// <summary>Reads a table by one-based index. Test seam over <c>ListObjects.Item</c>.</summary>
    /// <param name="objects">The sheet's table collection.</param>
    /// <param name="index">The one-based index.</param>
    /// <returns>The table, or <see langword="null"/>.</returns>
    ListObject? GetTableAt(ListObjects objects, int index);

    /// <summary>Releases one proxy the traversal acquired and does not return.</summary>
    /// <param name="proxy">The proxy, or <see langword="null"/>.</param>
    void ReleaseAcquired(object? proxy);
}

/// <summary>
/// The single workbook traversal that answers "which worksheet and table are this chart's".
/// </summary>
/// <remarks>
/// <para>
/// <b>One walk, many adapters (ADR-0078 D4).</b> Each Office adapter that resolves a chart
/// table itself supplies its COM seams and its contract-name predicate here, so the filter,
/// the ordering and the release policy cannot diverge again. The chart filter is
/// <see cref="GanttChartResolution.Matches"/>: with a chart, only that chart's sheet and
/// table are accepted; with <see langword="null"/> the walk is the historical first-match,
/// which is what keeps a one-chart workbook byte-identical.
/// </para>
/// <para>
/// <b>The caller owns the chart.</b> This type cannot see which sheet the user is looking at,
/// so ADR-0078 D4's "several charts and no active chart refuses" is decided where the chart is
/// resolved, not here.
/// </para>
/// <para>
/// <b>COM ownership (D1, approved 2026-11-24).</b> Every proxy acquired and not returned is
/// released through the adapter's <see cref="ITableWalkSeams.ReleaseAcquired"/>: a skipped
/// table, a skipped collection, a non-owning worksheet, and a non-worksheet sheet entry.
/// The returned table and worksheet are never released.
/// </para>
/// </remarks>
internal static class GanttChartTableWalk
{
    /// <summary>
    /// Finds the requested chart's worksheet and table.
    /// </summary>
    /// <param name="sheets">The workbook's sheets.</param>
    /// <param name="chart">
    /// The chart the caller resolved, or <see langword="null"/> for the first-match walk.
    /// </param>
    /// <param name="seams">The caller's COM indexer and release seams.</param>
    /// <param name="isContractTable">
    /// The caller's contract-name predicate, at the strength its own contract documents.
    /// </param>
    /// <param name="worksheet">The resolved worksheet, or <see langword="null"/>.</param>
    /// <param name="table">The resolved table, or <see langword="null"/>.</param>
    /// <returns><see langword="true"/> when the requested table was found.</returns>
    internal static bool TryLocate(
        Sheets sheets,
        GanttChartRef? chart,
        ITableWalkSeams seams,
        Func<string?, bool> isContractTable,
        out Worksheet? worksheet,
        out ListObject? table) =>
        TryLocate(sheets, chart, seams, isContractTable, static located => located.Name, out worksheet, out table);

    /// <summary>
    /// Finds the requested chart's worksheet and table, reading each candidate's name through the
    /// caller's own seam.
    /// </summary>
    /// <param name="sheets">The workbook's sheets.</param>
    /// <param name="chart">
    /// The chart the caller resolved, or <see langword="null"/> for the first-match walk.
    /// </param>
    /// <param name="seams">The caller's COM indexer and release seams.</param>
    /// <param name="isContractTable">
    /// The caller's contract-name predicate, at the strength its own contract documents.
    /// </param>
    /// <param name="readTableName">
    /// The caller's table-name reader. An adapter whose tests set table names through its own
    /// seam passes that seam here rather than letting the walk read <c>ListObject.Name</c>.
    /// </param>
    /// <param name="worksheet">The resolved worksheet, or <see langword="null"/>.</param>
    /// <param name="table">The resolved table, or <see langword="null"/>.</param>
    /// <returns><see langword="true"/> when the requested table was found.</returns>
    internal static bool TryLocate(
        Sheets sheets,
        GanttChartRef? chart,
        ITableWalkSeams seams,
        Func<string?, bool> isContractTable,
        Func<ListObject, string?> readTableName,
        out Worksheet? worksheet,
        out ListObject? table)
    {
        ArgumentNullException.ThrowIfNull(sheets);
        ArgumentNullException.ThrowIfNull(seams);
        ArgumentNullException.ThrowIfNull(isContractTable);
        ArgumentNullException.ThrowIfNull(readTableName);

        worksheet = null;
        table = null;
        int sheetCount = seams.GetSheetCount(sheets);
        for (int sheetIndex = 1; sheetIndex <= sheetCount; sheetIndex++)
        {
            object? sheet = seams.GetSheetAt(sheets, sheetIndex);
            if (sheet is not Worksheet candidate)
            {
                // A chart sheet carries no list objects. The proxy was acquired
                // here and is not returned, so it is released here (D1).
                seams.ReleaseAcquired(sheet);
                continue;
            }

            bool found = false;
            ListObjects listObjects = candidate.ListObjects;
            try
            {
                int tableCount = seams.GetListObjectCount(listObjects);
                for (int tableIndex = 1; tableIndex <= tableCount; tableIndex++)
                {
                    ListObject? located = seams.GetTableAt(listObjects, tableIndex);
                    if (located is null)
                    {
                        continue;
                    }

                    string locatedName = readTableName(located) ?? string.Empty;
                    if (!isContractTable(locatedName)
                        || !GanttChartResolution.Matches(chart, candidate.Name, locatedName))
                    {
                        // Skipped: this adapter acquired it and does not return it, or it is
                        // another chart's table, which the caller never asked for.
                        seams.ReleaseAcquired(located);
                        continue;
                    }

                    worksheet = candidate;
                    table = located;
                    found = true;
                    break;
                }
            }
            finally
            {
                seams.ReleaseAcquired(listObjects);
                if (!found)
                {
                    // Not the owning sheet, and the caller never sees it.
                    seams.ReleaseAcquired(candidate);
                }
            }

            if (found)
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// Finds a contract table on one already-resolved worksheet's table collection.
    /// </summary>
    /// <param name="objects">The worksheet's table collection.</param>
    /// <param name="seams">The caller's COM indexer and release seams.</param>
    /// <param name="isContractTable">
    /// The caller's contract-name predicate, at the strength its own contract documents.
    /// </param>
    /// <param name="table">The resolved table, or <see langword="null"/>.</param>
    /// <returns><see langword="true"/> when a contract table was found.</returns>
    /// <remarks>
    /// For an adapter that already holds a worksheet and only asks "does this sheet carry the
    /// table". The collection belongs to the caller and is never released here; every table
    /// acquired and skipped is. The caller releases the returned table once it has read what
    /// it needs.
    /// </remarks>
    internal static bool TryLocate(
        ListObjects objects,
        ITableWalkSeams seams,
        Func<string?, bool> isContractTable,
        out ListObject? table)
    {
        ArgumentNullException.ThrowIfNull(objects);
        ArgumentNullException.ThrowIfNull(seams);
        ArgumentNullException.ThrowIfNull(isContractTable);

        table = null;
        int tableCount = seams.GetListObjectCount(objects);
        for (int tableIndex = 1; tableIndex <= tableCount; tableIndex++)
        {
            ListObject? located = seams.GetTableAt(objects, tableIndex);
            if (located is null)
            {
                continue;
            }

            if (!isContractTable(located.Name))
            {
                seams.ReleaseAcquired(located);
                continue;
            }

            table = located;
            return true;
        }

        return false;
    }
}
