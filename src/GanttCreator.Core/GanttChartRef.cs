namespace GanttCreator.Core;

/// <summary>
/// One resolved chart: its identity, its worksheet, and its data table (ADR-0078 D1, D4).
/// </summary>
/// <remarks>
/// <para>
/// This record is what the locator returns and what every adapter consumes in place
/// of re-deriving "the Gantt sheet" by walking the workbook. The three members are
/// deliberately separate: the sheet name is cosmetic and user-renamable, the table
/// name is the contract scheme and workbook-unique, and the identifier is the only
/// one that survives a sheet rename and a copied sheet.
/// </para>
/// <para>
/// Constructing one validates the inputs so a blank sheet or table name cannot
/// reach the COM layer, where it would become a confusing host refusal instead of
/// a programming error.
/// </para>
/// </remarks>
public sealed record GanttChartRef
{
    /// <summary>
    /// Initialises a resolved chart.
    /// </summary>
    /// <param name="id">The chart identity; see <see cref="GanttChartId"/>.</param>
    /// <param name="sheetName">The live worksheet name.</param>
    /// <param name="dataTableName">The live data-table name, matching the contract scheme.</param>
    /// <exception cref="ArgumentNullException">Thrown when <paramref name="id"/> is null.</exception>
    /// <exception cref="ArgumentException">
    /// Thrown when <paramref name="sheetName"/> or <paramref name="dataTableName"/> is null, empty, or whitespace.
    /// </exception>
    public GanttChartRef(GanttChartId id, string sheetName, string dataTableName)
    {
        ArgumentNullException.ThrowIfNull(id);
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        ArgumentException.ThrowIfNullOrWhiteSpace(dataTableName);

        Id = id;
        SheetName = sheetName;
        DataTableName = dataTableName;
    }

    /// <summary>Gets the chart identity.</summary>
    public GanttChartId Id { get; }

    /// <summary>Gets the live worksheet name.</summary>
    public string SheetName { get; }

    /// <summary>Gets the live data-table name.</summary>
    public string DataTableName { get; }

    /// <summary>Gets whether this is the workbook's default chart.</summary>
    public bool IsDefault => Id.IsDefault;
}
