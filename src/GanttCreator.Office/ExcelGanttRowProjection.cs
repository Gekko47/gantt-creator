using System.Globalization;
using GanttCreator.Core;

namespace GanttCreator.Office;

/// <summary>
/// Projects a raw Gantt table body into the neutral <see cref="GanttEvent"/>
/// list the Core hierarchy and outline planners consume. Shared by the
/// parent/child mutator (R5.4 D12 <c>Finish</c>) and the group-aware row
/// inserter (R5.13), so both project the table through one authority rather
/// than two drifting copies.
/// </summary>
/// <remarks>
/// <para>
/// The projection is pure: it reads the raw cell matrix the Office adapters
/// already bulk-read and populates only the fields the hierarchy and outline
/// planners read (<c>RowNumber</c>, <c>Id</c>, <c>Type</c>, <c>ParentId</c>);
/// the rest stay at their defaults.
/// </para>
/// <para>
/// A row whose <c>Id</c> cannot be parsed makes the table unusable. The
/// mutator maps that to a typed refusal (<c>SelectionUnknown</c> for the
/// selected row, <c>TableInvalid</c> for any other); the inserter degrades
/// to the pre-D12 behaviour -- the insert stands and the next Refresh
/// rebuilds the outline -- rather than failing work that already landed.
/// </para>
/// </remarks>
internal static class ExcelGanttRowProjection
{
    /// <summary>
    /// Projects the raw body into the neutral events the Core planner
    /// consumes. Only the fields the hierarchy and outline planners read
    /// are populated; the rest stay at their defaults.
    /// </summary>
    /// <param name="body">The raw body rows, in body order.</param>
    /// <param name="columnMap">The schema-column to table-column index map.</param>
    /// <param name="failedIndex">
    /// The zero-based index of the first row whose <c>Id</c> could not be
    /// parsed, when the projection returns <see langword="null"/>.
    /// </param>
    /// <param name="unparseableTypeIndex">
    /// The zero-based index of the first row whose <c>Type</c> cell could not be
    /// parsed, or <see langword="null"/> when every row's type was readable.
    /// </param>
    /// <returns>The projected events, or <see langword="null"/> when a row's <c>Id</c> is unparseable.</returns>
    /// <remarks>
    /// <b>An unreadable <c>Type</c> is reported, not swallowed.</b> The projection
    /// still succeeds — only an unparseable <c>Id</c> makes the table unusable — but
    /// the row that carried it is named, because the projected <see cref="GanttEvent"/>
    /// can only carry the enum's default. A caller that acts on a specific row's type
    /// (the add-child mutator acts on the SELECTED row's) must therefore check this
    /// index rather than trust the default, which would otherwise be indistinguishable
    /// from a row whose type genuinely cannot own children.
    /// </remarks>
    internal static List<GanttEvent>? ProjectRows(
        List<object?[]> body,
        int[] columnMap,
        out int? failedIndex,
        out int? unparseableTypeIndex)
    {
        failedIndex = null;
        unparseableTypeIndex = null;
        List<GanttEvent> events = new List<GanttEvent>(body.Count);
        for (int index = 0; index < body.Count; index++)
        {
            object?[] row = body[index];
            if (!GanttRowId.TryParse(CellText(row, columnMap, "Id"), out GanttRowId? id) || id is null)
            {
                failedIndex = index;
                return null;
            }

            if (!EntityTypeCatalog.TryParse(
                    CellText(row, columnMap, "Type"),
                    out GanttEntityType type))
            {
                unparseableTypeIndex ??= index;
            }
            string parentText = CellText(row, columnMap, "ParentId");
            GanttRowId? parentId =
                GanttRowId.TryParse(parentText, out GanttRowId? parsedParent) && parsedParent is not null
                    ? parsedParent
                    : null;

            events.Add(new GanttEvent(
                index + 1,
                id,
                null,
                null,
                type,
                null,
                null,
                null,
                parentId,
                null,
                null,
                null,
                null,
                true,
                null));
        }

        return events;
    }

    /// <summary>
    /// Reads one text cell from a raw body row by schema column name.
    /// </summary>
    /// <remarks>
    /// <para>
    /// <b>This is the only text projection in the Office layer.</b> Callers compare its output, so
    /// it must mirror the value-to-text rule for every payload Excel can store in a cell; a caller
    /// that reads raw <c>Value2</c> instead must only ever answer "is anything there".
    /// </para>
    /// <para>
    /// A numeric cell reads as its invariant text. `as string` returned <see langword="null"/> for
    /// a cell Excel stored as a number, so a numeric Activity ID read as empty to every comparison
    /// while the cell visibly held it (live 2026-12-04 23:42:36: expected '111', read ''; the
    /// pre-repair probe and the repair pass both read the number and reported present).
    /// </para>
    /// </remarks>
    /// <param name="row">The raw row, one value per table column.</param>
    /// <param name="columnMap">The schema-column to table-column index map.</param>
    /// <param name="columnName">The schema column name.</param>
    /// <returns>The cell's text, or <see cref="string.Empty"/> when blank, null or unreadable.</returns>
    internal static string CellText(
        object?[] row,
        int[] columnMap,
        string columnName)
    {
        int schemaIndex = SchemaIndexOf(columnName);
        int tableIndex = columnMap[schemaIndex];
        return tableIndex < 1 || tableIndex > row.Length
            ? string.Empty
            : row[tableIndex - 1] switch
            {
                string text => text,
                bool flag => flag ? "TRUE" : "FALSE",
                double number when double.IsFinite(number) => number.ToString(CultureInfo.InvariantCulture),
                _ => string.Empty,
            };
    }

    /// <summary>
    /// Locates a schema column's index by name.
    /// </summary>
    /// <param name="columnName">The schema column name.</param>
    /// <returns>The zero-based schema index.</returns>
    /// <exception cref="InvalidOperationException">
    /// Thrown for a name that is not a Gantt schema column. A new column
    /// name is a schema change, not a value this method may guess.
    /// </exception>
    internal static int SchemaIndexOf(string columnName)
    {
        for (int index = 0; index < GanttTableSchema.Default.Columns.Count; index++)
        {
            if (GanttTableSchema.Default.Columns[index].Name == columnName)
            {
                return index;
            }
        }

        throw new InvalidOperationException($"'{columnName}' is not a Gantt schema column.");
    }
}
