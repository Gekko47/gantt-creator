using GanttCreator.Core;
using Microsoft.Office.Interop.Excel;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

public partial class ExcelConfigCatalogueWriter
{
    /// <summary>
    /// The preservation data captured before any mutation: existing setting
    /// values, user-authored style rows, and the workbook ID.
    /// </summary>
    private sealed record CataloguePreservation(
        IReadOnlyDictionary<string, string> Settings,
        IReadOnlyList<object?[]> UserStyleRows,
        string? WorkbookId);

    /// <summary>
    /// One catalogue table's state as it was before <see cref="Write"/> ran,
    /// captured read-only so a mid-sequence host failure can be undone.
    /// </summary>
    /// <param name="Anchor">The anchor cell address the table is written at.</param>
    /// <param name="TableName">The contract table name.</param>
    /// <param name="Existed">
    /// Whether the table was present before this call. A table that did not
    /// exist is removed on rollback; one that did is rewritten from
    /// <paramref name="Headers"/> and <paramref name="Body"/>.
    /// </param>
    /// <param name="Headers">The prior header row, empty when absent.</param>
    /// <param name="Body">The prior body rows, empty when absent.</param>
    private sealed record TableSnapshot(
        string Anchor,
        string TableName,
        bool Existed,
        string[] Headers,
        List<object?[]> Body);

    /// <summary>
    /// The five contract table names in write order, used to capture prior
    /// state before the first mutation.
    /// </summary>
    private static readonly string[] _contractTableNames =
    [
        GanttCatalogues.TypesTableName,
        GanttCatalogues.StylesTableName,
        GanttCatalogues.MetricsTableName,
        GanttCatalogues.SettingsTableName,
        GanttCatalogues.ConfigTableName,
    ];

    /// <summary>
    /// Captures every contract table's prior state, read-only, before the
    /// first mutation. A table that is absent is recorded as absent so the
    /// rollback removes it rather than leaving a newly created one behind.
    /// </summary>
    /// <param name="config">The configuration worksheet.</param>
    /// <returns>One snapshot per contract table, in write order.</returns>
    private List<TableSnapshot> CapturePriorState(Worksheet config)
    {
        List<TableSnapshot> snapshots = new List<TableSnapshot>(_contractTableNames.Length);
        foreach (string tableName in _contractTableNames)
        {
            ListObject? table = FindTable(config, tableName);
            snapshots.Add(
                table is null
                    ? new TableSnapshot(AnchorFor(tableName), tableName, false, [], [])
                    : new TableSnapshot(
                        AnchorFor(tableName),
                        tableName,
                        true,
                        [.. ReadHeaders(table)],
                        ReadBodyRows(table)));
        }

        return snapshots;
    }

    /// <summary>
    /// Captures the named tables' prior state, read-only, before the first
    /// mutation. Used by the additive repair, which writes only two tables.
    /// </summary>
    /// <param name="config">The configuration worksheet.</param>
    /// <param name="tableNames">The contract table names to capture, in write order.</param>
    /// <returns>One snapshot per table.</returns>
    private List<TableSnapshot> CaptureTables(Worksheet config, params string[] tableNames)
    {
        List<TableSnapshot> snapshots = new(tableNames.Length);
        foreach (string tableName in tableNames)
        {
            ListObject? table = FindTable(config, tableName);
            snapshots.Add(
                table is null
                    ? new TableSnapshot(AnchorFor(tableName), tableName, false, [], [])
                    : new TableSnapshot(
                        AnchorFor(tableName),
                        tableName,
                        true,
                        [.. ReadHeaders(table)],
                        ReadBodyRows(table)));
        }

        return snapshots;
    }

    /// <summary>
    /// Captures the two themed tables' prior state, read-only, before the
    /// first mutation. Shares <see cref="RollBack"/> with the five-table path.
    /// </summary>
    /// <param name="config">The configuration worksheet.</param>
    /// <returns>One snapshot per themed table, in write order.</returns>
    private List<TableSnapshot> CaptureThemedPriorState(Worksheet config)
    {
        string[] themed =
        [
            GanttCatalogues.StylesTableName,
            GanttCatalogues.MetricsTableName,
            GanttCatalogues.SettingsTableName,
        ];
        List<TableSnapshot> snapshots = new List<TableSnapshot>(themed.Length);
        foreach (string tableName in themed)
        {
            ListObject? table = FindTable(config, tableName);
            snapshots.Add(
                table is null
                    ? new TableSnapshot(AnchorFor(tableName), tableName, false, [], [])
                    : new TableSnapshot(
                        AnchorFor(tableName),
                        tableName,
                        true,
                        [.. ReadHeaders(table)],
                        ReadBodyRows(table)));
        }

        return snapshots;
    }

    /// <summary>
    /// Undoes a partially applied sequence, most-recently-written first. A
    /// table that existed before is rewritten from its snapshot; a table that
    /// did not is deleted and its cell extent cleared.
    /// </summary>
    /// <param name="config">The configuration worksheet.</param>
    /// <param name="snapshots">The pre-write state, in write order.</param>
    /// <param name="written">The extent each table was written over.</param>
    /// <remarks>
    /// A failure during restoration is deliberately not swallowed: the
    /// no-mutation guarantee could not be honoured, so reporting a typed
    /// refusal would falsely promise the workbook was untouched. The host
    /// exception propagates to the command boundary instead.
    /// </remarks>
    private void RollBack(
        Worksheet config,
        List<TableSnapshot> snapshots,
        Dictionary<string, Excel.Range> written)
    {
        for (int index = snapshots.Count - 1; index >= 0; index--)
        {
            TableSnapshot snapshot = snapshots[index];
            if (snapshot.Existed)
            {
                _ = WriteOrReplaceTable(
                    config,
                    snapshot.Anchor,
                    snapshot.TableName,
                    [.. snapshot.Headers],
                    snapshot.Body);
                continue;
            }

            ListObject? created = FindTable(config, snapshot.TableName);
            created?.Delete();

            // Delete leaves the cell values behind, so the extent this call
            // wrote over must be cleared explicitly.
            if (written.TryGetValue(snapshot.TableName, out Excel.Range? extent))
            {
                ClearContents(extent);
            }
        }
    }

    /// <summary>
    /// The anchor address a contract table is written at.
    /// </summary>
    /// <param name="tableName">The contract table name.</param>
    /// <returns>The anchor cell address.</returns>
    private static string AnchorFor(string tableName) => tableName switch
    {
        GanttCatalogues.TypesTableName => GanttCatalogues.TypesAnchor,
        GanttCatalogues.StylesTableName => GanttCatalogues.StylesAnchor,
        GanttCatalogues.MetricsTableName => GanttCatalogues.MetricsAnchor,
        GanttCatalogues.SettingsTableName => GanttCatalogues.SettingsAnchor,
        _ => GanttCatalogues.ConfigAnchor,
    };

    /// <summary>
    /// Reads a table's header row through the list-column seam.
    /// </summary>
    /// <param name="table">The table.</param>
    /// <returns>The header names, in column order.</returns>
    private List<string> ReadHeaders(ListObject table)
    {
        ListColumns columns = table.ListColumns;
        int columnCount = columns.Count;
        List<string> headers = new List<string>(columnCount);
        for (int index = 1; index <= columnCount; index++)
        {
            ListColumn column = GetColumnAt(columns, index);
            headers.Add(column.Name);
        }

        return headers;
    }

    /// <summary>
    /// Finds <c>_GanttCreatorConfig</c> by exact name. Chart sheets carry no
    /// worksheets semantics and are skipped via the worksheet cast.
    /// </summary>
    /// <param name="sheets">The workbook's sheets.</param>
    /// <returns>The configuration worksheet, or <see langword="null"/>.</returns>
    private Worksheet? FindConfigSheet(Sheets sheets)
    {
        int count = sheets.Count;
        for (int index = 1; index <= count; index++)
        {
            object sheet = GetSheetAt(sheets, index);
            if (sheet is Worksheet worksheet
                && GanttWorkbookContract.IsConfigSheetName(worksheet.Name))
            {
                return worksheet;
            }
        }

        return null;
    }

    /// <summary>
    /// Captures the user content the write must preserve (ADR-0007 D4):
    /// present setting values, non-built-in style rows, and the stored
    /// workbook ID. Read-only; runs before any mutation.
    /// </summary>
    /// <param name="config">The configuration worksheet.</param>
    /// <returns>The preservation snapshot; absent tables contribute nothing.</returns>
    private CataloguePreservation? ReadPreservation(Worksheet config)
    {
        if (!TryReadKeyValues(config, GanttCatalogues.SettingsTableName, out Dictionary<string, string> settings)
            || !TryReadKeyValues(config, GanttCatalogues.ConfigTableName, out Dictionary<string, string> configValues))
        {
            return null;
        }

        List<object?[]> userStyles = ReadUserStyleRows(config);
        string? workbookId = configValues.GetValueOrDefault(GanttCatalogues.ConfigWorkbookIdKey);
        return new CataloguePreservation(settings, userStyles, workbookId);
    }

    /// <summary>
    /// Reads an existing key/value table while rejecting blank and duplicate keys.
    /// </summary>
    /// <param name="config">The configuration worksheet.</param>
    /// <param name="tableName">The table to read.</param>
    /// <param name="values">The parsed key/value map when valid.</param>
    /// <returns><see langword="true"/> when the table is absent or valid.</returns>
    private bool TryReadKeyValues(
        Worksheet config,
        string tableName,
        out Dictionary<string, string> values)
    {
        values = new Dictionary<string, string>(StringComparer.Ordinal);
        ListObject? table = FindTable(config, tableName);
        if (table is null)
        {
            return true;
        }

        foreach (object?[] row in ReadBodyRows(table))
        {
            string key = ToText(row.ElementAtOrDefault(0));
            if (key.Length == 0 || !values.TryAdd(key, ToText(row.ElementAtOrDefault(1))))
            {
                values.Clear();
                return false;
            }
        }

        return true;
    }

    /// <summary>
    /// Reads the rows of <c>tblGanttStyles</c> whose <c>StyleKey</c> is not
    /// a built-in preset key. Read-only.
    /// </summary>
    /// <param name="config">The configuration worksheet.</param>
    /// <returns>The user rows in body order.</returns>
    private List<object?[]> ReadUserStyleRows(Worksheet config)
    {
        List<object?[]> userRows = [];
        ListObject? table = FindTable(config, GanttCatalogues.StylesTableName);
        if (table is null)
        {
            return userRows;
        }

        HashSet<string> builtInKeys = GanttCatalogues.StylePresets
            .Select(preset => preset.StyleKey)
            .ToHashSet(StringComparer.Ordinal);
        foreach (object?[] row in ReadBodyRows(table))
        {
            string styleKey = ToText(row.ElementAtOrDefault(0));
            if (styleKey.Length > 0 && !builtInKeys.Contains(styleKey))
            {
                userRows.Add(row);
            }
        }

        return userRows;
    }

    /// <summary>
    /// Bulk-reads a table body through the seams into 0-based row arrays.
    /// </summary>
    /// <param name="table">The table to read.</param>
    /// <returns>The body rows; empty when the table has no body.</returns>
    private List<object?[]> ReadBodyRows(ListObject table)
    {
        List<object?[]> rows = [];
        Excel.Range? body = GetTableBody(table);
        if (body is null)
        {
            return rows;
        }

        object? raw = GetBodyValues(body);
        foreach (object?[] row in ExcelValue2Matrix.ReadRows(raw))
        {
            rows.Add(row);
        }

        return rows;
    }

}
