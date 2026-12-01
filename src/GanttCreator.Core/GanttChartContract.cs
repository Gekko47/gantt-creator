using System.Globalization;

namespace GanttCreator.Core;

/// <summary>
/// The single authority for "is this the Gantt data table?" in the product.
/// </summary>
/// <remarks>
/// <para>
/// Every Office adapter that walks a workbook looking for the Gantt table
/// compares a table name against <see cref="GanttTableSchema.TableName"/>. That
/// comparison was written out inline in twenty-odd adapters, and the copies had
/// drifted: most were case-insensitive, four were ordinal. A single predicate
/// makes the rule reviewable in one place.
/// </para>
/// <para>
/// <b>Two strengths, deliberately.</b> Excel preserves whatever case a table was
/// created with, so the lookup rule documented by
/// <c>ExcelRowHeightNormaliser</c> and <c>ExcelOutlineGroupWriter</c> is
/// case-insensitive, and that is <see cref="IsDataTableName(string?)"/>.
/// The protection-arming and shape-ownership paths
/// (<c>ExcelWorksheetProtectionPort</c>, <c>ExcelShapeWriter</c>,
/// <c>ExcelPanelGridMeasurement</c>, <c>ExcelColumnPresentationRestorer</c>) use
/// the ordinal rule today; <see cref="IsDataTableNameExact(string?)"/> preserves
/// that behaviour exactly so this change is a refactor, not a silent weakening
/// or tightening of a safety path. Unifying the two strengths is a product
/// decision, not a refactor: it decides whether a case-renamed table is treated
/// as ours (chart rendered onto it, protection armed on it) or as foreign. Until
/// that decision is recorded, both strengths stay named here rather than being
/// re-inlined at the call sites.
/// </para>
/// <para>
/// This type is the seam the single-chart locator (R5.17e) grows from: a future
/// per-chart contract supplies the name this predicate compares against.
/// </para>
/// </remarks>
public static class GanttChartContract
{
    /// <summary>
    /// The character between the base table name and a chart's ordinal, so the
    /// scheme is <c>tblGanttData</c>, <c>tblGanttData_2</c>, <c>tblGanttData_3</c>.
    /// </summary>
    /// <remarks>
    /// A separator is required rather than a bare digit: Excel's own copied-table
    /// name appends a digit directly (<c>tblGanttData2</c>), and that form must stay
    /// foreign so a copy Excel named is never mistaken for a chart this add-in
    /// named (ADR-0078 D3).
    /// </remarks>
    public const char OrdinalSeparator = '_';

    /// <summary>
    /// The default chart's reference: the workbook's first chart, whose id is
    /// <see cref="GanttChartId.Default"/>.
    /// </summary>
    /// <remarks>
    /// The first chart carries no <c>GanttCreator.ChartId</c> defined name, so it is identified by its
    /// base table name and by being first; the locator pins that as this ref (R11.3 C0). It is named
    /// here so a caller that must build a chart-bound reader or a release window with no active sheet
    /// — the ribbon before a locator is wired, or a test with no host — uses the same chart rather
    /// than inventing a second spelling of "the default".
    /// </remarks>
    public static GanttChartRef DefaultChart { get; } = new(
        GanttChartId.Default,
        GanttWorkbookContract.GanttSheetLabel,
        GanttTableSchema.TableName);

    /// <summary>
    /// The data-table name a chart at <paramref name="ordinal"/> carries.
    /// </summary>
    /// <param name="ordinal">The chart's position in the workbook, one-based; 1 is the base name.</param>
    /// <returns>The contract table name for that ordinal.</returns>
    /// <exception cref="ArgumentOutOfRangeException">
    /// Thrown when <paramref name="ordinal"/> is less than one.
    /// </exception>
    public static string TableNameForOrdinal(int ordinal)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(ordinal, 1);

        return ordinal == 1
            ? GanttTableSchema.TableName
            : GanttTableSchema.TableName + OrdinalSeparator + ordinal.ToString(CultureInfo.InvariantCulture);
    }

    /// <summary>
    /// Reads the chart ordinal a table name encodes, under the case-insensitive rule.
    /// </summary>
    /// <param name="tableName">The table name read from a workbook, or null.</param>
    /// <param name="ordinal">The one-based ordinal when the name matches the scheme; otherwise zero.</param>
    /// <returns><see langword="true"/> when the name is a contract data-table name.</returns>
    public static bool TryParseTableOrdinal(string? tableName, out int ordinal) =>
        TryParseTableOrdinal(tableName, StringComparison.OrdinalIgnoreCase, out ordinal);

    /// <summary>
    /// The smallest contract table name no existing table uses, so a duplicate never
    /// collides and never renumbers an existing chart.
    /// </summary>
    /// <param name="existingTableNames">Every table name in the workbook, in any order.</param>
    /// <returns>The lowest free ordinal's name; the base name when nothing is used.</returns>
    /// <exception cref="ArgumentNullException">Thrown when <paramref name="existingTableNames"/> is null.</exception>
    /// <exception cref="InvalidOperationException">
    /// Thrown when every ordinal up to <see cref="int.MaxValue"/> is in use, which no
    /// real workbook can reach and which must refuse rather than wrap.
    /// </exception>
    /// <remarks>
    /// Ordinals outside the scheme are ignored, so a user's own table neither consumes
    /// a name nor blocks the next duplicate. Ordinal 1 is the base name, which keeps a
    /// workbook whose base table was renamed able to reclaim it.
    /// </remarks>
    public static string NextFreeTableName(IEnumerable<string?> existingTableNames)
    {
        ArgumentNullException.ThrowIfNull(existingTableNames);

        HashSet<int> used = [];
        int highest = 0;
        foreach (string? name in existingTableNames)
        {
            if (!TryParseTableOrdinal(name, StringComparison.OrdinalIgnoreCase, out int ordinal))
            {
                continue;
            }

            _ = used.Add(ordinal);
            highest = Math.Max(highest, ordinal);
        }

        for (int candidate = 1; candidate <= highest; candidate++)
        {
            if (!used.Contains(candidate))
            {
                return TableNameForOrdinal(candidate);
            }
        }

        return highest == int.MaxValue
            ? throw new InvalidOperationException("No free Gantt data-table name remains in this workbook.")
            : TableNameForOrdinal(highest + 1);
    }

    /// <summary>
    /// Whether <paramref name="tableName"/> names a Gantt data table, using the
    /// case-insensitive rule Excel itself applies to table names.
    /// </summary>
    /// <param name="tableName">The table name read from a workbook, or null.</param>
    /// <returns>
    /// <see langword="true"/> when the name is the base name or the base name plus
    /// <c>_N</c> for an ordinal of at least two; otherwise <see langword="false"/>.
    /// A null name is never the Gantt data table.
    /// </returns>
    public static bool IsDataTableName(string? tableName) =>
        TryParseTableOrdinal(tableName, StringComparison.OrdinalIgnoreCase, out _);

    /// <summary>
    /// Whether <paramref name="tableName"/> names the Gantt data table under the
    /// ordinal rule used by the protection and shape-ownership paths.
    /// </summary>
    /// <param name="tableName">The table name read from a workbook, or null.</param>
    /// <returns>
    /// <see langword="true"/> when the name matches
    /// <see cref="GanttTableSchema.TableName"/> exactly, including case;
    /// otherwise <see langword="false"/>.
    /// </returns>
    /// <remarks>
    /// Kept as its own member so the existing ordinal sites keep their exact
    /// behaviour. See the type remarks for why the divergence is named rather
    /// than erased by this change.
    /// </remarks>
    public static bool IsDataTableNameExact(string? tableName) =>
        TryParseTableOrdinal(tableName, StringComparison.Ordinal, out _);

    /// <summary>
    /// Whether a table name is the one the contract reserves for the default chart.
    /// </summary>
    /// <param name="tableName">The live table name.</param>
    /// <returns><see langword="true"/> for the base <c>tblGanttData</c> only.</returns>
    /// <remarks>
    /// The table name is the schema identity (ADR-0078 D1/D3): the default chart keeps the base
    /// name and every duplicate takes <c>tblGanttData_N</c>. Callers ask this rather than comparing
    /// the name themselves, so name comparison stays inside the contracts.
    /// </remarks>
    public static bool IsDefaultChartTable(string? tableName) =>
        string.Equals(tableName, GanttTableSchema.TableName, StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// The single ordinal parser behind both comparison strengths.
    /// </summary>
    /// <param name="tableName">The table name read from a workbook, or null.</param>
    /// <param name="comparison">The strength the calling rule uses.</param>
    /// <param name="ordinal">The one-based ordinal when the name matches; otherwise zero.</param>
    /// <returns><see langword="true"/> when the name matches the scheme.</returns>
    /// <remarks>
    /// The suffix must be digits only, must not start with a zero, and must parse to
    /// at least two. Rejecting a leading zero keeps one chart's name from having two
    /// spellings (<c>_02</c> and <c>_2</c>), which would let two tables claim one ordinal.
    /// </remarks>
    private static bool TryParseTableOrdinal(string? tableName, StringComparison comparison, out int ordinal)
    {
        ordinal = 0;
        if (string.IsNullOrWhiteSpace(tableName))
        {
            return false;
        }

        // Not trimmed. Excel table names cannot carry surrounding whitespace, and the
        // historical rule treats such a name as foreign; trimming here would silently
        // widen the predicate for a name no live table can have.
        if (string.Equals(tableName, GanttTableSchema.TableName, comparison))
        {
            ordinal = 1;
            return true;
        }

        string prefix = GanttTableSchema.TableName + OrdinalSeparator;
        if (!tableName.StartsWith(prefix, comparison))
        {
            return false;
        }

        string suffix = tableName[prefix.Length..];
        if (suffix.Length == 0 || suffix[0] == '0')
        {
            return false;
        }

        foreach (char character in suffix)
        {
            if (character is < '0' or > '9')
            {
                return false;
            }
        }

        if (!int.TryParse(suffix, NumberStyles.None, CultureInfo.InvariantCulture, out int parsed)
            || parsed < 2)
        {
            return false;
        }

        ordinal = parsed;
        return true;
    }

    /// <summary>
    /// The primitive identifier of the chart title shape, the one owned shape whose
    /// name is not role-derived.
    /// </summary>
    public const string ChartTitlePrimitiveId = "ChartTitle";

    /// <summary>
    /// Whether a shape name could be one the renderer created, and so needs its
    /// ownership tag compared.
    /// </summary>
    /// <param name="name">The live shape name; must not be blank.</param>
    /// <returns>
    /// <see langword="true"/> for a role-derived name (one containing a colon) or the
    /// chart title; otherwise <see langword="false"/>.
    /// </returns>
    /// <exception cref="ArgumentException">
    /// <paramref name="name"/> is <see langword="null"/>, empty, or whitespace.
    /// </exception>
    /// <remarks>
    /// This is a name test, not an ownership proof: reading a shape's alternative text
    /// is a host round trip, and most shapes on a sheet are a user's drawings that can
    /// never be ours. A scene primitive's identifier is always
    /// <c>"{ownerId}:{role}"</c>; the chart title is the single fixed exception. The tag
    /// comparison still decides ownership for every name this predicate accepts.
    /// </remarks>
    public static bool CouldBeOwnedPrimitiveName(string name)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        return name.Contains(':', StringComparison.Ordinal)
            || string.Equals(name, ChartTitlePrimitiveId, StringComparison.Ordinal);
    }
}
